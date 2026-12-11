# -*- coding: utf-8 -*-
"""Remove Unit: take a restroom, walk-in cooler or kitchen out of the model, the reverse of placing it.

Everything that carries the unit's mark goes (units.py), with what goes along with it and has no mark of its own:
  - the groups it is in: a group that holds only the unit goes whole, one with more of yours is ungrouped first;
  - a cooler's calculation view;
  - pipe and duct systems left empty, and selection sets left empty;
  - then, when nothing uses them any more, the types, families, materials and patterns the tools made ('ODI ...').
One transaction: one undo puts it all back. (Revit / IronPython.)"""

from odishared import units as U

TITLE = u"Remove Unit"
MADE = (u"ODI", u"RR ")                     # names the tools give what they make


def _val(eid):
    return eid.Value if hasattr(eid, "Value") else eid.IntegerValue


def _ids(ids):
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementId
    out = List[ElementId]()
    for i in ids:
        out.Add(i)
    return out


def _groups(doc, ids):
    """(groups to delete whole, groups to ungroup) of these elements."""
    from Autodesk.Revit.DB import ElementId
    mine = set(_val(i) for i in ids)

    def ours(m):                                        # a pipe's centre line goes with its pipe
        e = doc.GetElement(m)
        return _val(m) in mine or (e is not None and e.Category is not None and e.Category.Parent is not None)
    whole, split, seen = [], [], set()
    for i in ids:
        e = doc.GetElement(i)
        g = e.GroupId if e is not None else ElementId.InvalidElementId
        while g != ElementId.InvalidElementId and _val(g) not in seen:     # nested groups: the outermost counts
            seen.add(_val(g))
            grp = doc.GetElement(g)
            (whole if all(ours(m) for m in grp.GetMemberIds()) else split).append(grp)
            g = grp.GroupId
    return whole, split


def _calc_views(doc, units):
    """A cooler's calculation view (its drafting view of the load calculation): the one whose record names the
    cooler and holds elements drawn in it (a duplicated view carries the original's list, none of them its own)."""
    from Autodesk.Revit.DB import FilteredElementCollector, ViewDrafting
    want = set(u.uid[4:] for u in units if u.uid.startswith(u"WIC-"))
    out = []
    if not want:
        return out
    for v in FilteredElementCollector(doc).OfClass(ViewDrafting):
        data = U.record(v, U.COOLER_DESIGN) or {}
        if data.get("calc") in want:
            els = [doc.GetElement(x) for x in data.get("drawn", [])]
            if any(e is not None and e.OwnerViewId == v.Id for e in els):
                out.append(v.Id)
                want.discard(data.get("calc"))
    return out


def _systems(doc, ids):
    """Pipe and duct systems and electrical circuits the elements are in."""
    out = set()
    for i in ids:
        e = doc.GetElement(i)
        mm = getattr(e, "MEPModel", None)
        try:
            for s in (mm.GetElectricalSystems() if mm is not None else ()):
                out.add(_val(s.Id))
        except Exception:
            pass
        cm = getattr(mm, "ConnectorManager", None) or getattr(e, "ConnectorManager", None)
        if cm is None:
            continue
        try:
            for c in cm.Connectors:
                s = c.MEPSystem
                if s is not None:
                    out.add(_val(s.Id))
        except Exception:
            pass
    return out


def _empty_systems(doc, before):
    from Autodesk.Revit.DB import ElementId
    out = []
    for v in before:
        s = doc.GetElement(ElementId(v))
        if s is None:
            continue
        try:
            if s.Elements.IsEmpty:
                out.append(s.Id)
        except Exception:
            pass
    return out


def _empty_sets(doc, gone):
    from Autodesk.Revit.DB import FilteredElementCollector, SelectionFilterElement
    out = []
    for s in FilteredElementCollector(doc).OfClass(SelectionFilterElement):
        ids = list(s.GetElementIds())
        if ids and all(_val(i) in gone for i in ids):
            out.append(s.Id)
    return out


def _name(e):
    """An element's name; a type's through Element.Name, which IronPython does not always reach as e.Name."""
    from Autodesk.Revit.DB import Element
    if e is None:
        return u""
    try:
        return Element.Name.__get__(e) or u""
    except Exception:
        try:
            return e.Name or u""
        except Exception:
            return u""


def purge(doc, rounds=4):
    """Delete what the tools made or loaded that nothing uses: 'ODI ...' types, families, materials and patterns, and
    the families of the tools' _Resources folders (round by round: a family is unused only once its types are).
    Returns how many."""
    from System.Collections.Generic import HashSet
    from Autodesk.Revit.DB import ElementId, ElementType, Family, FillPatternElement, Material
    n, loaded = 0, _resource_families()
    for _r in range(rounds):
        try:
            unused = doc.GetUnusedElements(HashSet[ElementId]())
        except Exception:
            return n                                    # before Revit 2024
        kill = []
        for i in unused:
            e = doc.GetElement(i)
            if isinstance(e, (ElementType, Family, Material, FillPatternElement)):
                nm = _name(e)
                fam = getattr(e, "FamilyName", u"") or u""
                if nm.startswith(MADE) or fam.startswith(MADE) or (isinstance(e, Family) and nm in loaded) or                         fam in loaded:
                    kill.append(i)
        if not kill:
            break
        n += _delete(doc, kill)
    return n


ERRORS = []                                         # what could not be deleted, for testing


def _delete(doc, ids):
    n = 0
    for i in ids:
        try:
            if doc.GetElement(i) is not None:
                doc.Delete(i)
                n += 1
        except Exception as ex:
            ERRORS.append(u"{0}: {1}".format(_name(doc.GetElement(i)), ex))
    return n


def _resource_families():
    """Names of the families in the tools' _Resources folders: the tools load them."""
    import os
    panel = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "ODI.tab", "01_MODELING.panel"))
    out = set()
    for tool in ("Restrooms", "Kitchens", "Coolers"):
        for root, _d, files in os.walk(os.path.join(panel, tool + ".pulldown", "_Resources")):
            out |= set(os.path.splitext(f)[0] for f in files if f.lower().endswith(".rfa"))
    return out


def _referenced_materials(doc):
    """Material ids any type uses (its parameters, its layers)."""
    from Autodesk.Revit.DB import FilteredElementCollector, StorageType
    used = set()
    for e in FilteredElementCollector(doc).WhereElementIsElementType():
        for p in e.Parameters:
            try:
                if p.StorageType == StorageType.ElementId:
                    used.add(_val(p.AsElementId()))
            except Exception:
                pass
        try:
            cs = e.GetCompoundStructure()
            for l in (cs.GetLayers() if cs is not None else ()):
                used.add(_val(l.MaterialId))
        except Exception:
            pass
    return used


def last_clean(doc):
    """With no ODI unit left in the model: the ODI materials no type uses (Revit keeps them for the subcategories the
    families left), the ODI fill patterns and render assets they had, and the ODI Clearances schedule when no zone is
    left. Returns how many."""
    from System.Collections.Generic import HashSet
    from Autodesk.Revit.DB import (AppearanceAssetElement, ElementId, FillPatternElement, FilteredElementCollector,
                                   Material, ViewSchedule)
    used = _referenced_materials(doc)
    allm = [m for m in FilteredElementCollector(doc).OfClass(Material) if _name(m).startswith(MADE)]
    mats = [m for m in allm if _val(m.Id) not in used]
    pats, assets = set(), set()
    for m in mats:
        for a in ("SurfaceForegroundPatternId", "SurfaceBackgroundPatternId", "CutForegroundPatternId",
                  "CutBackgroundPatternId", "AppearanceAssetId"):
            i = getattr(m, a, None)
            if i is not None and i != ElementId.InvalidElementId:
                (assets if a == "AppearanceAssetId" else pats).add(_val(i))
    n = _delete(doc, [m.Id for m in mats])
    still = set()
    for m in FilteredElementCollector(doc).OfClass(Material):
        for a in ("SurfaceForegroundPatternId", "SurfaceBackgroundPatternId", "CutForegroundPatternId",
                  "CutBackgroundPatternId", "AppearanceAssetId"):
            i = getattr(m, a, None)
            if i is not None:
                still.add(_val(i))
    n += _delete(doc, [p.Id for p in FilteredElementCollector(doc).OfClass(FillPatternElement)
                       if _name(p).startswith(MADE) and _val(p.Id) not in still])
    try:
        unused = set(_val(i) for i in doc.GetUnusedElements(HashSet[ElementId]()))
    except Exception:
        unused = set()
    n += _delete(doc, [a.Id for a in FilteredElementCollector(doc).OfClass(AppearanceAssetElement)
                       if _val(a.Id) in assets and _val(a.Id) not in still and _val(a.Id) in unused])
    from odishared import clearance as CL
    if not CL.zones(doc):                               # no clearance zone left: its schedule shows nothing
        n += _delete(doc, [v.Id for v in FilteredElementCollector(doc).OfClass(ViewSchedule)
                           if _name(v) == u"ODI Clearances"])
    return n


def _shared(doc, units, ids, every=None):
    """{element id value: other Unit} of the elements another unit still needs: walls that bound its Room, and walls,
    floors and ceilings its elements are hosted by (units in a row share a wall, which carries one unit's mark)."""
    from Autodesk.Revit.DB import SpatialElementBoundaryOptions
    from Autodesk.Revit.DB.Architecture import Room
    going = set(u.uid for u in units)
    others = [u for u in (U.read(doc) if every is None else every) if u.uid not in going]
    if not others:
        return {}
    mine = set(_val(i) for i in ids)
    need = {}
    for o in others:
        theirs = set(_val(i) for i in o.ids())
        for i in o.ids():
            e = doc.GetElement(i)
            if isinstance(e, Room):
                for loop in e.GetBoundarySegments(SpatialElementBoundaryOptions()) or []:
                    for s in loop:
                        v = _val(s.ElementId)
                        if v in mine:
                            need.setdefault(v, o)
            host = getattr(e, "Host", None)
            if host is not None and _val(host.Id) in mine:
                need.setdefault(_val(host.Id), o)
        for i in ids:
            if _val(i) in need:
                continue
            e = doc.GetElement(i)
            try:
                if any(_val(d) in theirs for d in e.GetDependentElements(None)):
                    need[_val(i)] = o
            except Exception:
                pass
    return need


def remove(doc, units, clean=True, every=None):
    """Take the units out (in the caller's transaction). every: U.read(doc), when the caller has it. Returns {what:
    how many} and [notes]."""
    ids = []
    for u in units:
        ids += u.ids()
    ids = [i for i in ids if doc.GetElement(i) is not None]
    handed = _shared(doc, units, ids, every)
    by_val = dict((_val(i), i) for i in ids)
    for v, o in handed.items():                         # kept, and made part of the unit that needs it
        U.mark(doc.GetElement(by_val[v]), o.uid, o.name)
    ids = [i for i in ids if _val(i) not in handed]
    gone = set(_val(i) for i in ids)
    systems = _systems(doc, ids)
    whole, split = _groups(doc, ids)
    out, notes = dict(elements=len(ids), groups=len(whole) + len(split), views=0, systems=0, sets=0, purged=0), []
    if handed:
        notes.append(u"Kept {0} element(s) another unit needs (a shared wall, or a host): now part of {1}.".format(
            len(handed), u", ".join(sorted(set(o.name for o in handed.values())))))
    gtypes = set()
    for g in whole + split:                             # its type, and the detail groups attached to it
        gtypes.add(_val(g.GroupType.Id))
        try:
            gtypes |= set(_val(i) for i in g.GroupType.GetAvailableAttachedDetailGroupTypeIds())
        except Exception:
            pass
    for g in whole:
        doc.Delete(g.Id)                                # its members go with it
    for g in split:
        g.UngroupMembers()
    rest = [i for i in ids if doc.GetElement(i) is not None]
    for i in rest:
        e = doc.GetElement(i)
        if e is not None and e.Pinned:
            e.Pinned = False
    try:
        doc.Delete(_ids(rest))
    except Exception:                                   # one by one: what cannot go is named
        for i in rest:
            if doc.GetElement(i) is None:
                continue
            try:
                doc.Delete(i)
            except Exception as ex:
                notes.append(u"{0} {1}: {2}".format(_name(doc.GetElement(i)), _val(i), ex))
    views = _calc_views(doc, units)
    for v in views:
        doc.Delete(v)
    out["views"] = len(views)
    doc.Regenerate()
    for i in _empty_systems(doc, systems):
        doc.Delete(i)
        out["systems"] += 1
    from Autodesk.Revit.DB import ElementId, GroupType
    doc.Regenerate()
    _delete(doc, [gt.Id for gt in (doc.GetElement(ElementId(v)) for v in gtypes)   # nothing is placed of them any more
                  if isinstance(gt, GroupType) and gt.Groups.Size == 0])
    for i in _empty_sets(doc, gone):
        doc.Delete(i)
        out["sets"] += 1
    if clean:
        out["purged"] = purge(doc)
        doc.Regenerate()
        if not U.read(doc):                             # the last unit: what all of them shared goes too
            out["purged"] += last_clean(doc)
    left = [i for i in ids if doc.GetElement(i) is not None]
    if left:
        notes.append(u"{0} element(s) could not be deleted (owned by someone else, or held by Revit).".format(len(left)))
    return out, notes


def run():
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    from pyrevit import forms, revit
    uidoc, doc = revit.uidoc, revit.doc
    units = U.read(doc)
    if not units:
        forms.alert(u"There are no ODI units in this model: nothing to remove.", title=TITLE, warn_icon=False)
        return
    chosen = U.containing(units, list(uidoc.Selection.GetElementIds()))

    class _Item(forms.TemplateListItem):
        @property
        def name(self):
            u = self.item
            return u"{0}   ({1} elements)".format(u.name, len(u.ids()))
    items = [_Item(u, checked=u in chosen) for u in units]
    pick = forms.SelectFromList.show(items, title=u"Remove which units?", button_name=u"Next", multiselect=True)
    if not pick:
        return
    lines = []
    for u in pick:
        lines.append(u"{0}: {1}".format(u.name, u", ".join(u"{0} {1}".format(len(u.parts[k]), n.lower())
                                                            for k, n, _t in U.PARTS if u.parts[k])))
    opt = forms.alert(u"Delete these, with their groups, calculation views and empty systems?\n\n" + u"\n".join(lines) +
                      u"\n\nOne undo puts them back.", title=TITLE,
                      options=[u"Remove, and purge what the tools made that is no longer used", u"Remove only",
                               u"Cancel"])
    if not opt or opt == u"Cancel":
        return
    t = Transaction(doc, u"ODI - Remove unit")
    t.Start()
    try:
        out, notes = remove(doc, pick, clean=opt.startswith(u"Remove, and purge"), every=units)
        if t.Commit() != TransactionStatus.Committed:
            raise Exception(u"Revit did not accept the removal.")
    except Exception as ex:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        forms.alert(u"Nothing was removed:\n\n{0}".format(ex), title=TITLE)
        return
    msg = [u"Removed {0} unit(s): {1} elements".format(len(pick), out["elements"])]
    for k, n in (("groups", u"groups"), ("views", u"calculation views"), ("systems", u"empty systems"),
                 ("sets", u"empty selection sets"), ("purged", u"unused ODI types, families and materials")):
        if out[k]:
            msg.append(u"{0} {1}".format(out[k], n))
    forms.alert(u", ".join(msg) + u".\n\n" + u"\n".join(notes[:15]), title=TITLE, warn_icon=False)
