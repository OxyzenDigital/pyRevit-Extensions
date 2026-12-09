# -*- coding: utf-8 -*-
"""Refrigeration equipment families for the walk-in cooler, built on demand like the Camshelving family.

ODI - Unit Cooler (Mechanical Equipment, work-plane based; hosted on the underside of the box ceiling)
    family X  along the unit (Length), centred on the origin
    family Y  from the back of the unit (origin, against the wall side) toward the air discharge (Depth)
    family Z  away from the host face: on the ceiling underside that is DOWN (Height)
ODI - Air-Cooled Condensing Unit (Mechanical Equipment, work-plane based; hosted on the roof reference plane)
    family X / Y  Width / Depth, centred on the origin; family Z  up from the plane (Height)

Each has one balanced power connector whose Apparent Power, Voltage and Number of Poles follow type parameters,
so every catalog model is a type with its own nameplate-style load (TYP values from walkincooler.catalog).
The unit cooler also has a 3/4" drain outlet with a pipe connector, flush in the middle of its back, and two refrigerant
connections (suction and liquid) 3" either side of it. The condensing unit stands on a roof curb (Curb Height) and has
its two refrigerant connections facing down inside the curb, where the lines come through the roof. A refrigerant
connection is not tied to suction or liquid: the pipe that ends on it gives it its system.
"""

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Category,
    Color,
    ConnectorElement,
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
    XYZ,
)
from Autodesk.Revit.DB.Electrical import ElectricalSystemType
from Autodesk.Revit.DB.Plumbing import PipeSystemType

from walkincooler import camshelving_family as _cf
from walkincooler.catalog import condensing_unit_type_name, unit_cooler_type_name

UNIT_COOLER_FAMILY = "ODI - Unit Cooler"
CONDENSING_UNIT_FAMILY = "ODI - Air-Cooled Condensing Unit"
IN = 1.0 / 12.0


def internal(value, unit):
    return UnitUtils.ConvertToInternalUnits(float(value), unit)


# ---------------------------------------------------------------------------------------------------------------------
# Family-document helpers
# ---------------------------------------------------------------------------------------------------------------------
def face_with_normal(elem, normal):
    """A planar face of elem's solid whose normal matches `normal` (XYZ), with a reference."""
    opt = Options()
    opt.ComputeReferences = True
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and f.Reference is not None and f.FaceNormal.DotProduct(normal) > 0.99:
                    return f
    return None


def add_power_parameters(fm):
    """Type parameters a balanced power connector follows: {'load', 'voltage', 'poles'}."""
    G = GroupTypeId
    return {
        "load": fm.AddParameter("Apparent Load", G.ElectricalLoads, SpecTypeId.ApparentPower, False),
        "voltage": fm.AddParameter("Voltage", G.ElectricalLoads, SpecTypeId.ElectricalPotential, False),
        "poles": fm.AddParameter("Number of Poles", G.ElectricalLoads, SpecTypeId.Int.NumberOfPoles, False),
    }


def set_power(fm, P, va, volts, poles):
    fm.Set(P["load"], internal(va, UnitTypeId.VoltAmperes))
    fm.Set(P["voltage"], internal(volts, UnitTypeId.Volts))
    fm.Set(P["poles"], int(poles))


def add_power_connector(fdoc, fm, face, P):
    """Balanced power connector on `face`, its Apparent Power / Voltage / Poles linked to the type parameters P.
    Returns a list of the connector parameters that could not be linked (empty when all are)."""
    con = ConnectorElement.CreateElectricalConnector(fdoc, ElectricalSystemType.PowerBalanced, face.Reference)
    fdoc.Regenerate()
    missing = []
    for names, key in ((("Apparent Power", "Apparent Load"), "load"), (("Voltage",), "voltage"),
                       (("Number of Poles",), "poles")):
        cp = None
        for n in names:
            cp = con.LookupParameter(n)
            if cp is not None:
                break
        try:
            fm.AssociateElementParameterToFamilyParameter(cp, P[key])
        except Exception:
            missing.append(names[0])
    return missing


def _new_doc(app, category):
    template = _cf.find_template(app)
    if not template:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(template)
    return fdoc


def _material(fdoc, name, rgb):
    for m in FilteredElementCollector(fdoc).OfClass(Material):
        if m.Name == name:
            return m
    m = fdoc.GetElement(Material.Create(fdoc, name))
    m.Color = Color(*rgb)
    return m


def _set_text(fm, bip, value):
    _cf._set_text(fm, bip, value)


def _start(fdoc, name, category):
    t = Transaction(fdoc, name)
    t.Start()
    fam = fdoc.OwnerFamily
    fam.FamilyCategory = Category.GetCategory(fdoc, category)
    for bip, val in ((BuiltInParameter.FAMILY_WORK_PLANE_BASED, 1), (BuiltInParameter.FAMILY_ALWAYS_VERTICAL, 0)):
        try:
            fam.get_Parameter(bip).Set(val)
        except Exception:
            pass
    return t


# ---------------------------------------------------------------------------------------------------------------------
# Unit cooler
# ---------------------------------------------------------------------------------------------------------------------
def unit_cooler_values(e):
    """(va, volts, poles) of one unit cooler (catalog.Evaporator): ECM fans, plus electric defrost on 208 V."""
    va = e.fans * e.fan_w / 0.9 + e.defrost_w
    if e.defrost_w:
        return va, 208.0, 2
    return va, 120.0, 1


def _uc_apply(fm, P, e):
    fm.Set(P["Length"], e.w_in * IN)
    fm.Set(P["Depth"], e.d_in * IN)
    fm.Set(P["Height"], e.h_in * IN)
    fm.Set(P["Fan Count"], int(e.fans))
    fm.Set(P["Air Throw"], e.throw_ft)
    fm.Set(P["Cooling Capacity"], internal(e.btuh_10td, UnitTypeId.BritishThermalUnitsPerHour))
    set_power(fm, P, *unit_cooler_values(e))
    _set_text(fm, BuiltInParameter.ALL_MODEL_MODEL, e.model)
    _set_text(fm, BuiltInParameter.ALL_MODEL_DESCRIPTION, uc_description(e))


def uc_description(e):
    return u"Unit cooler, {0:,.0f} Btu/h at 10 F TD, {1} fan(s), throw {2:.0f} ft{3} (typ. data)".format(
        e.btuh_10td, e.fans, e.throw_ft, u", electric defrost {0:.0f} W".format(e.defrost_w) if e.defrost_w else u"")


def _drain_outlet(fdoc, fm, sp):
    """A small block flush in the middle of the back, its centre DRAIN_OUTLET_IN above the bottom (family Z runs down
    from the ceiling: Height less that), with the pipe connector on its back face."""
    from walkincooler import catalog as C
    h = 0.5 * C.CONDENSATE_NOMINAL_IN * IN
    block = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-h, 0.0, h, 2 * h), sp, 2 * h)
    for name, bip, up in (("Drain Outlet Bottom", BuiltInParameter.EXTRUSION_END_PARAM, -h),
                          ("Drain Outlet Top", BuiltInParameter.EXTRUSION_START_PARAM, h)):
        p = fm.AddParameter(name, GroupTypeId.Geometry, SpecTypeId.Length, False)
        fm.SetFormula(p, "Height - {0:.6f}'".format(C.DRAIN_OUTLET_IN * IN + up))
        fm.AssociateElementParameterToFamilyParameter(block.get_Parameter(bip), p)
    fdoc.Regenerate()
    face = face_with_normal(block, XYZ(0.0, -1.0, 0.0))
    con = ConnectorElement.CreatePipeConnector(fdoc, PipeSystemType.OtherPipe, face.Reference)
    con.get_Parameter(BuiltInParameter.CONNECTOR_RADIUS).Set(h)


PORT_X = 3.0 * IN               # refrigerant connections either side of the centre line
PORT_R = 0.25 * IN              # their radius until a pipe is connected
PORT_DROP = 2.0 * IN            # condensing unit: the connections are this far below the top of the curb
CURB_IN = 14.0                  # roof curb height (8" above the finished roof is the least)
CURB_PARAM = "Curb Height"
VERSION_PARAM = "Line Connection Top"   # a family without it was built before the refrigerant connections


def _port(fdoc, fm, sp, x, y0, y1, z_names, z_formulas, normal):
    """A small block with a pipe connector on its face toward `normal`; its two heights follow the formulas."""
    block = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(x - PORT_R, y0, x + PORT_R, y1), sp, 2 * PORT_R)
    for name, bip, formula in zip(z_names, (BuiltInParameter.EXTRUSION_START_PARAM, BuiltInParameter.EXTRUSION_END_PARAM),
                                  z_formulas):
        p = fm.get_Parameter(name) or fm.AddParameter(name, GroupTypeId.Geometry, SpecTypeId.Length, False)
        fm.SetFormula(p, formula)
        fm.AssociateElementParameterToFamilyParameter(block.get_Parameter(bip), p)
    fdoc.Regenerate()
    con = ConnectorElement.CreatePipeConnector(fdoc, PipeSystemType.OtherPipe, face_with_normal(block, normal).Reference)
    con.get_Parameter(BuiltInParameter.CONNECTOR_RADIUS).Set(PORT_R)
    return con


def build_unit_cooler_document(app, seed=None):
    from walkincooler import catalog as C
    seed = seed or C.EVAPORATORS[0]
    fdoc = _new_doc(app, None)
    t = _start(fdoc, "Build Unit Cooler", BuiltInCategory.OST_MechanicalEquipment)
    try:
        fm = fdoc.FamilyManager
        G = GroupTypeId
        P = {}
        for n in ("Length", "Depth", "Height"):
            P[n] = fm.AddParameter(n, G.Geometry, SpecTypeId.Length, False)
        P["Air Throw"] = fm.AddParameter("Air Throw", G.Mechanical, SpecTypeId.Length, False)
        P["Fan Count"] = fm.AddParameter("Fan Count", G.Mechanical, SpecTypeId.Int.Integer, False)
        P["Cooling Capacity"] = fm.AddParameter("Cooling Capacity", G.Mechanical, SpecTypeId.CoolingLoad, False)
        P.update(add_power_parameters(fm))
        P["Material"] = fm.AddParameter("Cabinet Material", G.Materials, SpecTypeId.Reference.Material, False)
        fm.NewType(unit_cooler_type_name(seed))
        _uc_apply(fm, P, seed)
        fm.Set(P["Material"], _material(fdoc, "Unit Cooler - White Aluminum", (235, 236, 238)).Id)

        view = _cf._plan_view(fdoc)
        cx = _cf._center_plane(fdoc, "x")
        back = _cf._center_plane(fdoc, "y")            # y = 0: the back of the unit
        L, D, H = seed.w_in * IN, seed.d_in * IN, seed.h_in * IN
        left = _cf._new_plane(fdoc, view, "Left", "x", -L / 2)
        right = _cf._new_plane(fdoc, view, "Right", "x", L / 2)
        front = _cf._new_plane(fdoc, view, "Discharge", "y", D)
        fdoc.Regenerate()
        _cf._dim(fdoc, view, [left, right], "x", -1.5, label=P["Length"])
        _cf._dim(fdoc, view, [left, cx, right], "x", -2.0, equal=True)
        _cf._dim(fdoc, view, [back, front], "y", -1.0 - L / 2, label=P["Depth"])
        fdoc.Regenerate()
        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp = SketchPlane.Create(fdoc, level.GetPlaneReference())
        body = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-L / 2, 0.0, L / 2, D), sp, H)
        fdoc.Regenerate()
        _cf._lock_faces(fdoc, view, body, {"x": [(left, -L / 2), (right, L / 2)], "y": [(back, 0.0), (front, D)]})
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P["Height"])
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM),
                                                      P["Material"])
        fdoc.Regenerate()
        face = face_with_normal(body, XYZ(0.0, -1.0, 0.0))     # back face, toward the wall
        missing = add_power_connector(fdoc, fm, face, P) if face is not None else ["connector"]
        if missing:
            raise Exception("Unit cooler connector: could not link " + ", ".join(missing))
        _drain_outlet(fdoc, fm, sp)
        for x in (-PORT_X, PORT_X):                             # 0.4 of the height below the ceiling
            _port(fdoc, fm, sp, x, 0.0, 2 * PORT_R, ("Line Connection Top", "Line Connection Bottom"),
                  ("Height * 0.4 - {0:.6f}'".format(PORT_R), "Height * 0.4 + {0:.6f}'".format(PORT_R)),
                  XYZ(0.0, -1.0, 0.0))
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


# ---------------------------------------------------------------------------------------------------------------------
# Condensing unit
# ---------------------------------------------------------------------------------------------------------------------
def condensing_unit_values(cu, voltage_key):
    """(va, volts, poles, rla, fan_fla, mca, mocp) of a condensing unit at a catalog voltage key."""
    import math
    from walkincooler import catalog as C
    v = C.VOLTAGES[voltage_key]
    rla, fan, mca, mocp = cu.electrical(voltage_key)
    va = (rla + fan) * v.volts * (math.sqrt(3.0) if v.phase == 3 else 1.0)
    return va, v.volts, v.poles, rla, fan, mca, mocp


def cu_description(cu, voltage_key, refrigerant=None):
    va, volts, poles, rla, fan, mca, mocp = condensing_unit_values(cu, voltage_key)
    return (u"Air-cooled condensing unit {0} HP, {1:,.0f} Btu/h at {2:.0f} F SST / 95 F, {3}; RLA {4:.1f} A, "
            u"fans {5:.1f} A, MCA {6:.1f} A, MOCP {7} A{8} (typ. data)").format(
        cu.hp, cu.btuh_rated, cu.sst_rated, voltage_key, rla, fan, mca, mocp,
        u", " + refrigerant if refrigerant else u"")


def _cu_apply(fm, P, cu, voltage_key):
    va, volts, poles, rla, fan, mca, mocp = condensing_unit_values(cu, voltage_key)
    fm.Set(P["Width"], cu.w_in * IN)
    fm.Set(P["Depth"], cu.d_in * IN)
    fm.Set(P["Height"], cu.h_in * IN)
    fm.Set(P["Cooling Capacity"], internal(cu.btuh_rated, UnitTypeId.BritishThermalUnitsPerHour))
    fm.Set(P["MCA"], internal(mca, UnitTypeId.Amperes))
    fm.Set(P["MOCP"], internal(mocp, UnitTypeId.Amperes))
    fm.Set(P["Service Clearance"], cu.clear_service_in * IN)
    set_power(fm, P, va, volts, poles)
    _set_text(fm, BuiltInParameter.ALL_MODEL_MODEL, cu.model)
    _set_text(fm, BuiltInParameter.ALL_MODEL_DESCRIPTION, cu_description(cu, voltage_key))


def build_condensing_unit_document(app, seed=None, voltage_key=None):
    from walkincooler import catalog as C
    seed = seed or C.CONDENSING_UNITS[0]
    voltage_key = voltage_key or C.DEFAULT_VOLTAGE
    fdoc = _new_doc(app, None)
    t = _start(fdoc, "Build Condensing Unit", BuiltInCategory.OST_MechanicalEquipment)
    try:
        fm = fdoc.FamilyManager
        G = GroupTypeId
        P = {}
        for n in ("Width", "Depth", "Height"):
            P[n] = fm.AddParameter(n, G.Geometry, SpecTypeId.Length, False)
        P["Cooling Capacity"] = fm.AddParameter("Cooling Capacity", G.Mechanical, SpecTypeId.CoolingLoad, False)
        P["MCA"] = fm.AddParameter("MCA", G.ElectricalLoads, SpecTypeId.Current, False)
        P["MOCP"] = fm.AddParameter("MOCP", G.ElectricalLoads, SpecTypeId.Current, False)
        P["Service Clearance"] = fm.AddParameter("Service Clearance", G.Mechanical, SpecTypeId.Length, False)
        P.update(add_power_parameters(fm))
        P["Material"] = fm.AddParameter("Cabinet Material", G.Materials, SpecTypeId.Reference.Material, False)
        P["Curb"] = fm.AddParameter(CURB_PARAM, G.Geometry, SpecTypeId.Length, False)
        P["Top"] = fm.AddParameter("Top Above Roof", G.Geometry, SpecTypeId.Length, False)
        fm.NewType(condensing_unit_type_name(seed, voltage_key))
        _cu_apply(fm, P, seed, voltage_key)
        fm.Set(P["Curb"], CURB_IN * IN)
        fm.SetFormula(P["Top"], "Curb Height + Height")
        fm.Set(P["Material"], _material(fdoc, "Condensing Unit - Gray Steel", (165, 170, 176)).Id)

        view = _cf._plan_view(fdoc)
        cx = _cf._center_plane(fdoc, "x")
        cy = _cf._center_plane(fdoc, "y")
        W, D, H = seed.w_in * IN, seed.d_in * IN, seed.h_in * IN
        left = _cf._new_plane(fdoc, view, "Left", "x", -W / 2)
        right = _cf._new_plane(fdoc, view, "Right", "x", W / 2)
        front = _cf._new_plane(fdoc, view, "Front", "y", -D / 2)
        rear = _cf._new_plane(fdoc, view, "Rear", "y", D / 2)
        fdoc.Regenerate()
        _cf._dim(fdoc, view, [left, right], "x", -2.0, label=P["Width"])
        _cf._dim(fdoc, view, [left, cx, right], "x", -2.5, equal=True)
        _cf._dim(fdoc, view, [front, rear], "y", -3.0, label=P["Depth"])
        _cf._dim(fdoc, view, [front, cy, rear], "y", -3.5, equal=True)
        fdoc.Regenerate()
        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp = SketchPlane.Create(fdoc, level.GetPlaneReference())
        body = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-W / 2, -D / 2, W / 2, D / 2), sp, H)
        fdoc.Regenerate()
        _cf._lock_faces(fdoc, view, body, {"x": [(left, -W / 2), (right, W / 2)],
                                           "y": [(front, -D / 2), (rear, D / 2)]})
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM),
                                                      P["Curb"])
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P["Top"])
        fm.AssociateElementParameterToFamilyParameter(body.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM),
                                                      P["Material"])
        # the roof curb under it (the lines come up inside it)
        curb = fdoc.FamilyCreate.NewExtrusion(True, _cf._rect_profile(-W / 2, -D / 2, W / 2, D / 2), sp, CURB_IN * IN)
        fdoc.Regenerate()
        _cf._lock_faces(fdoc, view, curb, {"x": [(left, -W / 2), (right, W / 2)],
                                           "y": [(front, -D / 2), (rear, D / 2)]})
        fm.AssociateElementParameterToFamilyParameter(curb.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P["Curb"])
        curb.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(
            _material(fdoc, "Roof Curb - Galvanized Steel", (150, 154, 158)).Id)
        for x in (-PORT_X, PORT_X):                             # down, inside the curb
            _port(fdoc, fm, sp, x, -PORT_R, PORT_R, ("Line Connection Bottom", "Line Connection Top"),
                  ("Curb Height - {0:.6f}'".format(PORT_DROP), "Curb Height"), XYZ(0.0, 0.0, -1.0))
        fdoc.Regenerate()
        face = face_with_normal(body, XYZ(0.0, 0.0, -1.0))     # underside, on the curb
        missing = add_power_connector(fdoc, fm, face, P) if face is not None else ["connector"]
        if missing:
            raise Exception("Condensing unit connector: could not link " + ", ".join(missing))
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


# ---------------------------------------------------------------------------------------------------------------------
# In the project
# ---------------------------------------------------------------------------------------------------------------------
def ensure_families(doc, app, resources_dir):
    """Load / build both families (outside any transaction). Returns {family name: how}."""
    from walkincooler import prepare as PR
    PR.use(resources_dir)                               # your prepared families, where you have them
    out = {}
    for name, fn in ((UNIT_COOLER_FAMILY, build_unit_cooler_document),
                     (CONDENSING_UNIT_FAMILY, build_condensing_unit_document)):
        fam, how = _cf.ensure_built_family(doc, app, resources_dir, name, fn)
        if fam is not None and not _current(doc, fam):
            how = _rebuild(doc, app, resources_dir, name, fn)
        out[name] = how
    return out


def _current(doc, fam):
    """The family has the curb and the refrigerant connections (built by this version)."""
    for sid in fam.GetFamilySymbolIds():
        return doc.GetElement(sid).LookupParameter(VERSION_PARAM) is not None
    return True


def _rebuild(doc, app, resources_dir, name, fn):
    """Build the family again and load it over the old one: the types and the placed units stay."""
    import os
    from Autodesk.Revit.DB import SaveAsOptions
    fdoc = fn(app)
    how = "rebuilt (curb and pipe connections added)"
    try:
        if resources_dir:
            try:
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(os.path.join(resources_dir, name + ".rfa"), opts)
            except Exception:
                how += ", not saved"
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, _cf._OverwriteLoadOptions())
    finally:
        fdoc.Close(False)
    new = _cf.find_family_named(doc, title) if title != name else None
    if new is not None:
        # it could not be saved under its name, so it came in beside the old one: take the old one's place when
        # nothing of the old one is placed yet
        from Autodesk.Revit.DB import FamilyInstance
        old = _cf.find_family_named(doc, name)
        used = old is not None and any(i.Symbol.Family.Id == old.Id
                                       for i in FilteredElementCollector(doc).OfClass(FamilyInstance))
        t = Transaction(doc, "Replace " + name)
        t.Start()
        if used:
            doc.Delete(new.Id)
            how = "kept as it is (the new version could not be saved; units of the old one are placed)"
        else:
            if old is not None:
                doc.Delete(old.Id)
            new.Name = name
        t.Commit()
    return how


def _type(doc, family_name, type_name):
    """(the type of that name, None) or (None, the type to make it from). A family made with Prepare Family stands
    in for the ODI one."""
    from walkincooler import prepare as PR
    fam = PR.family(doc, family_name) or _cf.find_family_named(doc, family_name)
    if fam is None:
        return None, None
    rec = next((PR.record(k) for k, n in PR.ODI.items() if n == family_name), None) or {}
    base = None
    for sid in fam.GetFamilySymbolIds():
        sym = doc.GetElement(sid)
        if sym is None:
            continue
        if _cf._type_name(sym) == type_name:
            return sym, None
        if base is None or _cf._type_name(sym) == rec.get("type"):
            base = sym
    return None, base


def _size(sym, w, d, h, names):
    """The model's size: the ODI family's own parameters, or the ODI controls of a prepared one."""
    for n, v in zip(names, (w, d, h)):
        _set(sym, n, v * IN)
    for n, v in (("ODI Width", w), ("ODI Depth", d), ("ODI Height", h)):
        _set(sym, n, v * IN)


def _set(sym, name, value):
    p = sym.LookupParameter(name)
    if p is not None and not p.IsReadOnly:
        p.Set(value)


def _set_power(sym, va, volts, poles):
    _set(sym, "Apparent Load", internal(va, UnitTypeId.VoltAmperes))
    _set(sym, "Voltage", internal(volts, UnitTypeId.Volts))
    _set(sym, "Number of Poles", int(poles))


def unit_cooler_type(doc, e):
    """FamilySymbol of the unit cooler model e (catalog.Evaporator), made when missing. Inside a transaction."""
    name = unit_cooler_type_name(e)
    sym, base = _type(doc, UNIT_COOLER_FAMILY, name)
    if sym is not None or base is None:
        return sym
    sym = base.Duplicate(name)
    _size(sym, e.w_in, e.d_in, e.h_in, ("Length", "Depth", "Height"))
    _set(sym, "Fan Count", int(e.fans))
    _set(sym, "Air Throw", e.throw_ft)
    _set(sym, "Cooling Capacity", internal(e.btuh_10td, UnitTypeId.BritishThermalUnitsPerHour))
    _set_power(sym, *unit_cooler_values(e))
    for bip, val in ((BuiltInParameter.ALL_MODEL_MODEL, e.model), (BuiltInParameter.ALL_MODEL_DESCRIPTION,
                                                                    uc_description(e))):
        p = sym.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            p.Set(val)
    return sym


def condensing_unit_type(doc, cu, voltage_key, refrigerant=None):
    """FamilySymbol of condensing unit cu at voltage_key, made when missing. Inside a transaction."""
    name = condensing_unit_type_name(cu, voltage_key)
    sym, base = _type(doc, CONDENSING_UNIT_FAMILY, name)
    if sym is None and base is not None:
        sym = base.Duplicate(name)
    if sym is None:
        return None
    va, volts, poles, rla, fan, mca, mocp = condensing_unit_values(cu, voltage_key)
    _size(sym, cu.w_in, cu.d_in, cu.h_in, ("Width", "Depth", "Height"))
    _set(sym, "Cooling Capacity", internal(cu.btuh_rated, UnitTypeId.BritishThermalUnitsPerHour))
    _set(sym, "MCA", internal(mca, UnitTypeId.Amperes))
    _set(sym, "MOCP", internal(mocp, UnitTypeId.Amperes))
    _set(sym, "Service Clearance", cu.clear_service_in * IN)
    p = sym.LookupParameter(CURB_PARAM)
    if p is not None and not p.IsReadOnly and p.AsDouble() < 4.0 * IN:
        p.Set(CURB_IN * IN)
    _set_power(sym, va, volts, poles)
    for bip, val in ((BuiltInParameter.ALL_MODEL_MODEL, cu.model),
                     (BuiltInParameter.ALL_MODEL_DESCRIPTION, cu_description(cu, voltage_key, refrigerant))):
        p = sym.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            p.Set(val)
    return sym
