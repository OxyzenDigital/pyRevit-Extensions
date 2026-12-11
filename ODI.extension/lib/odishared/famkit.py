# -*- coding: utf-8 -*-
"""Helpers the ODI family generators share (ADA Restroom, Commercial Kitchen, Walk-In Cooler): the Generic Model
template, materials, family parameters, extrusion ranges, loading a family over the one in the project, and finding
a family and its first type. Lengths in inches. (Revit / IronPython.)"""

import math
import os
import re

from Autodesk.Revit.DB import (
    Arc,
    BuiltInParameter,
    Color,
    CurveArray,
    CurveArrArray,
    Family,
    FilteredElementCollector,
    GroupTypeId,
    IFamilyLoadOptions,
    Material,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    UnitTypeId,
    UnitUtils,
)

IN = 1.0 / 12.0
VERSION_PARAM = "ODI Family Version"
GENERATED_MAKER = "ODI Generic"     # Manufacturer of generated families; anything else counts as the user's

_templates = {}          # template folder -> path: the folder tree is searched once a session


def find_template(app):
    """The Generic Model family template (imperial, else metric) under Revit's family template folder, or None."""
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


def material(fdoc, name, rgb, transp=0):
    """The material of that name in the family document, made with this colour (0-255) and transparency when
    missing."""
    for m in FilteredElementCollector(fdoc).OfClass(Material):
        if m.Name == name:
            return m
    m = fdoc.GetElement(Material.Create(fdoc, name))
    m.Color = Color(rgb[0], rgb[1], rgb[2])
    if transp:
        m.Transparency = transp
    return m


_SPECS = {
    "length": lambda: SpecTypeId.Length,
    "number": lambda: SpecTypeId.Number,
    "text": lambda: SpecTypeId.String.Text,
    "yesno": lambda: SpecTypeId.Boolean.YesNo,
    "volt": lambda: SpecTypeId.ElectricalPotential,
    "poles": lambda: SpecTypeId.Int.NumberOfPoles,
    "va": lambda: SpecTypeId.ApparentPower,
}


def add_param(fm, name, kind, instance):
    """A family parameter: kind length / number / text / yesno / volt / poles / va."""
    group = GroupTypeId.Geometry if kind == "length" else (
        GroupTypeId.Visibility if kind == "yesno" else
        GroupTypeId.Electrical if kind in ("volt", "poles", "va") else GroupTypeId.Data)
    return fm.AddParameter(name, group, _SPECS[kind](), instance)


def set_param_value(fm, p, kind, value):
    """Set a family parameter in the current type; a length in inches, volts and VA as such."""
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


def circle_loop(center, r, xdir, ydir):
    """A full circle as two arcs (a closed CurveArray)."""
    arr = CurveArray()
    arr.Append(Arc.Create(center, r, 0.0, math.pi, xdir, ydir))
    arr.Append(Arc.Create(center, r, math.pi, 2.0 * math.pi, xdir, ydir))
    return arr


def profile(loop):
    """One loop as an extrusion profile."""
    prof = CurveArrArray()
    prof.Append(loop)
    return prof


def set_extrusion_range(ext, z0, z1):
    """An extrusion's start and end (feet), set so neither passes the other on the way."""
    pe = ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM)
    ps = ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM)
    pe.Set(max(z1, pe.AsDouble(), z0 + 1e-3) + 1.0)
    ps.Set(z0)
    pe.Set(z1)


class OverwriteLoadOptions(IFamilyLoadOptions):
    """Load over the family in the project, its parameter values too."""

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


def remove_backups(folder, name):
    """Delete Revit's 'name.0001.rfa' backup copies left by overwriting a generated family."""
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


def load_rfa(doc, rfa):
    """Load an .rfa over the family in the project, in its own transaction; a failure leaves the project as it was."""
    t = Transaction(doc, "Load " + os.path.basename(rfa))
    t.Start()
    try:
        doc.LoadFamily(rfa, OverwriteLoadOptions())
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
