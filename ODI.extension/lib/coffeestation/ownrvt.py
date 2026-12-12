# -*- coding: utf-8 -*-
"""Measuring and loading a downloaded family (see own.py). (Revit / IronPython.)"""

import os

import clr
from Autodesk.Revit.DB import (ConnectorElement, DirectShape, Family, FamilyInstance, FamilyPlacementType,
                               FilteredElementCollector, GenericForm, ImportInstance, Transaction)

from coffeestation import own as OWN
from odishared import famkit as FK

FT_IN = 12.0
OK_PLACEMENT = (FamilyPlacementType.OneLevelBased,)


class NotUsable(Exception):
    pass


def measure(app, path):
    """Opens the family, reads the box of its solids and counts its connectors, closes it unchanged.
    Returns an own.entry, or raises NotUsable with the reason in plain words."""
    if not os.path.isfile(path):
        raise NotUsable(u"The file is not there.")
    try:
        fd = app.OpenDocumentFile(path)
    except Exception as ex:
        raise NotUsable(u"Revit could not open it (saved in a newer Revit?): {0}".format(ex))
    try:
        if not fd.IsFamilyDocument:
            raise NotUsable(u"It is not a family.")
        fam = fd.OwnerFamily
        if fam.FamilyPlacementType not in OK_PLACEMENT:
            raise NotUsable(u"It is a hosted family ({0}): only free-standing families that go on a level can be "
                            u"placed on the counter.".format(fam.FamilyPlacementType))
        lo, hi = None, None
        for e in FilteredElementCollector(fd).WhereElementIsNotElementType():
            if not isinstance(e, (GenericForm, FamilyInstance, ImportInstance, DirectShape)):
                continue
            if isinstance(e, GenericForm) and not e.IsSolid:
                continue
            bb = e.get_BoundingBox(None)
            if bb is None:
                continue
            a, b = bb.Min, bb.Max
            lo = [a.X, a.Y, a.Z] if lo is None else [min(lo[0], a.X), min(lo[1], a.Y), min(lo[2], a.Z)]
            hi = [b.X, b.Y, b.Z] if hi is None else [max(hi[0], b.X), max(hi[1], b.Y), max(hi[2], b.Z)]
        if lo is None or min(hi[k] - lo[k] for k in range(3)) < 1.0 / 96.0:
            raise NotUsable(u"No solid geometry was found in it to measure.")
        if max(hi[k] - lo[k] for k in range(3)) > 20.0:
            raise NotUsable(u"It measures over 20 ft: not a counter machine.")
        conns = FilteredElementCollector(fd).OfClass(ConnectorElement).GetElementCount()
        return OWN.entry(path, [v * FT_IN for v in lo + hi], conns, util=utilities(fd))
    finally:
        try:
            fd.Close(False)
        except Exception:
            pass


def read_utilities(app, path):
    """utilities() of the family file at path, opened and closed unchanged; None when it cannot be read."""
    try:
        fd = app.OpenDocumentFile(path)
    except Exception:
        return None
    try:
        return utilities(fd) if fd.IsFamilyDocument else None
    except Exception:
        return None
    finally:
        try:
            fd.Close(False)
        except Exception:
            pass


def utilities(fd):
    """{"kw", "volts", "cw", "drain"} as the family's connectors give them: the load and voltage of its electrical
    connectors, the diameter of its cold water and sanitary connectors (inches). What it does not say is left out."""
    from Autodesk.Revit.DB import BuiltInParameter, Domain, MEPSystemClassification, UnitTypeId, UnitUtils
    va, volts, cw, drain = 0.0, 0.0, 0.0, 0.0
    for ce in FilteredElementCollector(fd).OfClass(ConnectorElement):
        try:
            dom = ce.Domain
        except Exception:
            continue
        if dom == Domain.DomainElectrical:
            for bip, unit in ((BuiltInParameter.RBS_ELEC_APPARENT_LOAD, UnitTypeId.VoltAmperes),
                              (BuiltInParameter.RBS_ELEC_VOLTAGE, UnitTypeId.Volts)):
                try:
                    p = ce.get_Parameter(bip)
                    v = UnitUtils.ConvertFromInternalUnits(p.AsDouble(), unit) if p is not None and p.HasValue else 0.0
                except Exception:
                    v = 0.0
                if unit == UnitTypeId.Volts:
                    volts = max(volts, v)
                else:
                    va += v
        elif dom == Domain.DomainPiping:
            try:
                kind, dia = ce.SystemClassification, ce.Radius * 2.0 * FT_IN
            except Exception:
                continue
            if kind == MEPSystemClassification.DomesticColdWater:
                cw = max(cw, dia)
            elif kind == MEPSystemClassification.Sanitary:
                drain = max(drain, dia)
    return {"kw": va / 1000.0, "volts": volts, "cw": cw, "drain": drain}


def find(doc, name):
    for f in FilteredElementCollector(doc).OfClass(Family):
        if f.Name == name:
            return f
    return None


def prepare(doc, fam, eq):
    """Gives the family in the project the ODI parameters the generated families carry (code reference, kW, water and
    drain sizes), with the catalog's values, in every type. The downloaded file is not touched. Returns the names
    added. Outside a transaction."""
    from coffeestation import famspecs as F
    want = F._info(eq)
    fd = doc.EditFamily(fam)
    try:
        fm = fd.FamilyManager
        have = set(p.Definition.Name for p in fm.Parameters)
        todo = [w for w in want if w[0] not in have]
        if not todo:
            return []
        t = Transaction(fd, u"ODI parameters")
        t.Start()
        try:
            if fm.CurrentType is None:
                fm.NewType(fam.Name)
            types = [ty for ty in fm.Types]
            for name, kind, inst, val, _f in todo:
                p = FK.add_param(fm, name, kind, inst)
                for ty in types:
                    fm.CurrentType = ty
                    FK.set_param_value(fm, p, kind, val)
            t.Commit()
        except Exception:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
            raise
        fd.LoadFamily(doc, FK.OverwriteLoadOptions())
        return [w[0] for w in todo]
    finally:
        try:
            fd.Close(False)
        except Exception:
            pass


def load(doc, o, eq=None, notes=None):
    """The mapped family in the project: the one loaded already, or loaded now from its file; with the ODI
    parameters of the catalog item it stands for (eq). Outside a transaction."""
    fam = _load(doc, o)
    if eq is not None:
        try:
            if prepare(doc, fam, eq):          # loaded again over itself: the Family object it was is gone
                fam = find(doc, o["name"]) or fam
        except Exception as ex:
            if notes is not None:
                notes.append(u"{0}: ODI parameters not added ({1})".format(o["name"], ex))
    return fam


def _load(doc, o):
    fam = find(doc, o["name"])
    if fam is not None:
        return fam
    if not os.path.isfile(o["path"]):
        raise IOError(u"file not found: {0}".format(o["path"]))
    t = Transaction(doc, u"Load " + o["name"])
    t.Start()
    try:
        ref = clr.Reference[Family]()
        doc.LoadFamily(o["path"], ref)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    fam = ref.Value or find(doc, o["name"])
    if fam is None:
        raise IOError(u"Revit did not load it")
    return fam
