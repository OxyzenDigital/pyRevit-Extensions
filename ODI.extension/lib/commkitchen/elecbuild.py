# -*- coding: utf-8 -*-
"""The planned circuits (elec.py) as Revit power circuits on a panel. (Revit / IronPython; inside a transaction.)

Every member gets its volts, poles and load on the instance (the family's power connector reads them), then the circuit
is created, named, rated and given to the panel picked - or left without one. A circuit whose members are already
together on one circuit of the same voltage is kept with its panel and number.
"""

import clr
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Domain,
    ElementId,
    FamilyInstance,
    FilteredElementCollector,
    UnitTypeId,
    UnitUtils,
)
from Autodesk.Revit.DB.Electrical import ElectricalSystem, ElectricalSystemType

from commkitchen import elec as E
from commkitchen import famspecs as FS


def _id(e):
    i = e.Id if hasattr(e, "Id") else e
    try:
        return i.Value
    except AttributeError:
        return i.IntegerValue


def panels(doc):
    """[(label, element id int)] of the panels with a distribution system, by name."""
    out = []
    for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_ElectricalEquipment).OfClass(FamilyInstance):
        try:
            p = e.get_Parameter(BuiltInParameter.RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM)
            if p is None or p.AsElementId() == ElementId.InvalidElementId:
                continue
            ds = p.AsValueString() or u""
            n = e.get_Parameter(BuiltInParameter.RBS_ELEC_PANEL_NAME)
            name = (n.AsString() if n is not None else None) or e.Symbol.FamilyName
            out.append((u"{0}  ({1})".format(name, ds) if ds else name, _id(e)))
        except Exception:
            continue
    return sorted(out)


def spares(doc):
    """Ids of the spare breakers on the panels."""
    out = set()
    for s in FilteredElementCollector(doc).OfClass(ElectricalSystem):
        try:
            if str(s.CircuitType) == "Spare":
                out.add(_id(s))
        except Exception:
            continue
    return out


def drop_spares(doc, before):
    """Revit leaves a spare in the slot of a circuit whose device was deleted: the ones that came since `before` go, so
    the new circuits find the slots. Yours stay."""
    from commkitchen import builder as B
    n = 0
    for i in spares(doc) - before:
        try:
            doc.Delete(B.eid(i))
            n += 1
        except Exception:
            pass
    return n


def systems_of(elem):
    try:
        m = elem.MEPModel
        got = m.GetElectricalSystems() if hasattr(m, "GetElectricalSystems") else m.ElectricalSystems
        return [s for s in (got or [])]
    except Exception:
        return []


def has_power(elem):
    try:
        for c in elem.MEPModel.ConnectorManager.Connectors:
            if c.Domain == Domain.DomainElectrical:
                return True
    except Exception:
        pass
    return False


def _set(elem, name, value, unit=None):
    p = elem.LookupParameter(name)
    if p is None or p.IsReadOnly:
        return False
    if unit is not None:
        value = UnitUtils.ConvertToInternalUnits(float(value), unit)
    try:
        p.Set(value)
        return True
    except Exception:
        return False


def _members(sysm):
    try:
        return set([_id(e) for e in sysm.Elements])
    except Exception:
        return set()


def _volts(sysm):
    try:
        return UnitUtils.ConvertFromInternalUnits(sysm.Voltage, UnitTypeId.Volts), sysm.PolesNumber
    except Exception:
        return None, None


def build(doc, sc, by_index, panel_id, notes):
    """Make (or keep) the circuits of `sc`. by_index: {index in sc.insts: element}. Returns the stats."""
    cs = E.circuits(sc)
    sc.circuits = cs
    pos = dict((id(it), k) for k, it in enumerate(sc.insts))
    panel = None
    if panel_id:
        from commkitchen import builder as B
        panel = doc.GetElement(B.eid(panel_id))
        if panel is None:
            notes.append(u"The panel picked is no longer in the model: circuits left without one.")
    st = {"made": 0, "kept": 0, "failed": 0, "no_connector": 0, "on_panel": 0}
    done = []
    keep = {}
    for c in cs:                                      # what is already right stays
        els = [by_index.get(pos.get(id(m))) for m in c.members]
        c.elems = [e for e in els if e is not None and has_power(e)]
        st["no_connector"] += len([e for e in els if e is not None]) - len(c.elems)
        c.old_panel = None
        if not c.elems:
            continue
        sy = [systems_of(e) for e in c.elems]
        first = sy[0][0] if sy[0] else None
        if first is not None:
            try:
                c.old_panel = first.BaseEquipment
            except Exception:
                pass
            v, p = _volts(first)
            if v is not None and abs(v - c.volts) < 2.0 and p == c.poles and \
                    _members(first) == set([_id(e) for e in c.elems]):
                keep[id(c)] = first
    kept = set([_id(s) for s in keep.values()])
    had = spares(doc)
    for c in cs:                                      # the others of these items go
        for e in c.elems:
            for s in systems_of(e):
                if _id(s) not in kept:
                    try:
                        mine = set([_id(x) for x in c.elems])
                        if _members(s) <= mine or len(_members(s)) == 1:
                            doc.Delete(s.Id)
                        else:                         # shared with something of yours: only this item leaves it
                            from Autodesk.Revit.DB import ConnectorSet
                            con = ConnectorSet()
                            for k in e.MEPModel.ConnectorManager.Connectors:
                                if k.Domain == Domain.DomainElectrical:
                                    con.Insert(k)
                            s.Remove(con)
                    except Exception as ex:
                        notes.append(u"{0}: old circuit not removed ({1})".format(c.label, ex))
    doc.Regenerate()
    drop_spares(doc, had)
    for c in cs:
        if not c.elems:
            continue
        for e in c.elems:
            _set(e, FS.P_POLES, int(c.poles))
            _set(e, FS.P_VOLT, c.volts, UnitTypeId.Volts)
            _set(e, FS.P_VA, c.va / len(c.elems), UnitTypeId.VoltAmperes)
            _set(e, FS.P_BREAKER, u"{0} A {1}P".format(c.breaker, c.poles))
    doc.Regenerate()
    bad_panel = {}
    if panel is None:                                 # none picked: new circuits join the panel the others are on
        on = {}
        for c in cs:
            if getattr(c, "old_panel", None) is not None:
                on.setdefault(_id(c.old_panel), []).append(c.old_panel)
        if on:
            usual = max(on.values(), key=len)[0]
            for c in cs:
                if getattr(c, "old_panel", None) is None:
                    c.old_panel = usual
    for c in cs:
        if not c.elems:
            continue
        s = keep.get(id(c))
        if s is None:
            try:
                s = ElectricalSystem.Create(doc, List[ElementId]([e.Id for e in c.elems]), ElectricalSystemType.PowerCircuit)
            except Exception as ex:
                s = None
                notes.append(u"{0}: circuit not made ({1})".format(c.label, ex))
            if s is None:
                st["failed"] += 1
                continue
            st["made"] += 1
        else:
            st["kept"] += 1
        done.append((c, s))
        for bip, val in ((BuiltInParameter.RBS_ELEC_CIRCUIT_NAME, c.label),):
            p = s.get_Parameter(bip)
            if p is not None and not p.IsReadOnly:
                p.Set(val)
        want = panel or c.old_panel
        try:
            now = s.BaseEquipment
        except Exception:
            now = None
        if want is not None and (now is None or now.Id != want.Id):
            try:
                s.SelectPanel(want)
            except Exception as ex:
                bad_panel.setdefault(str(ex).split("\n")[0][:120], []).append(c.volt_text)
        p = s.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_RATING_PARAM)
        if p is not None and not p.IsReadOnly:
            try:
                p.Set(UnitUtils.ConvertToInternalUnits(float(c.breaker), UnitTypeId.Amperes))
            except Exception:
                pass
    for why, vs in bad_panel.items():
        notes.append(u"{0} circuit(s) not taken by the panel ({1}): {2}".format(len(vs), u", ".join(sorted(set(vs))), why))
    doc.Regenerate()
    for c, s in done:
        num = u""
        try:
            if s.BaseEquipment is not None:
                st["on_panel"] += 1
                num = u"{0}-{1}".format(s.PanelName, s.CircuitNumber)
        except Exception:
            pass
        c.revit_number = num
        item = getattr(c, "item", None)
        extra = by_index.get(pos.get(id(item))) if item is not None else None
        for e in c.elems + ([extra] if extra is not None else []):
            _set(e, FS.P_CIRCUIT, num or u"(no panel)")
            _set(e, FS.P_BREAKER, u"{0} A {1}P".format(c.breaker, c.poles))
    if st["no_connector"]:
        notes.append(u"{0} item(s) have no electrical connector in their family: not on a circuit.".format(
            st["no_connector"]))
    notes.append(u"Circuits: {0} made, {1} kept, {2} on a panel{3}".format(
        st["made"], st["kept"], st["on_panel"], u"" if panel is not None or st["on_panel"] else
        u" (no panel picked: pick one and Update, or assign them in Revit)"))
    return st
