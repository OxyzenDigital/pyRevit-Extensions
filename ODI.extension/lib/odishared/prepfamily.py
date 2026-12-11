# -*- coding: utf-8 -*-
"""Prepare Family, the part every tool shares: make a vendor family one an ODI tool places, keeping all it has.

  investigate()  which of its length parameters change its width, depth and height (tried on a placed copy, rolled back)
  adopt()        it gets ODI Family Item (what it is: never told by its name) and ODI Width / Depth / Height driving those
                 parameters; it is saved to the tool's _Resources/Standards and loaded back
  Records        _Resources/Standards/standards.json, {item key: {family, type, file, w, d, h, turn, controls}}
  run()          the button: select, say what it is, see what was found, prepare
What the tool needs to know about the item (loads, pipes, clearances) stays in the tool, by item. (Revit / IronPython.)"""

import io
import json
import os
import re
import traceback

from Autodesk.Revit.DB import (
    BuiltInParameter,
    FailureProcessingResult,
    FailureSeverity,
    Family,
    FamilyInstance,
    FamilyPlacementType,
    FamilySymbol,
    FilteredElementCollector,
    GroupTypeId,
    IFailuresPreprocessor,
    IFamilyLoadOptions,
    Level,
    SaveAsOptions,
    SpecTypeId,
    StorageType,
    SubTransaction,
    Transaction,
    TransactionStatus,
    XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralType

from odishared import params as PA

IN = 1.0 / 12.0
FOLDER, FILE = "Standards", "standards.json"
STEP = 3.0                                          # inches a parameter is moved to see what it drives
AXES = ("Width", "Depth", "Height")                 # x across, y front to back, z up: as the ODI families
CONTROL = dict((a, u"ODI " + a) for a in AXES)
TURNS = (0, 90, 180, 270)


# ---------------------------------------------------------------------------
# Records
# ---------------------------------------------------------------------------
def folder(resources_dir):
    return os.path.join(resources_dir, FOLDER)


def load(resources_dir):
    try:
        with io.open(os.path.join(folder(resources_dir), FILE), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def put(resources_dir, key, rec):
    """Set (rec None: take away) the family used for an item."""
    data = load(resources_dir)
    data.pop(key, None)
    if rec is not None:
        data[key] = rec
    if not os.path.isdir(folder(resources_dir)):
        os.makedirs(folder(resources_dir))
    with io.open(os.path.join(folder(resources_dir), FILE), "w", encoding="utf-8") as f:
        f.write(json.dumps(data, indent=1, sort_keys=True, ensure_ascii=False))


def find_family(doc, name):
    return next((f for f in FilteredElementCollector(doc).OfClass(Family) if f.Name == name), None)


def load_family(doc, resources_dir, rec):
    """The family of a record: in the project, else loaded from _Resources/Standards (own transaction). None: neither."""
    f = find_family(doc, rec["family"])
    path = os.path.join(folder(resources_dir), rec["file"])
    if f is None and os.path.isfile(path):
        t = Transaction(doc, "Load " + rec["family"])
        t.Start()
        try:
            doc.LoadFamily(path)
            t.Commit()
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
        f = find_family(doc, rec["family"])
    return f


def type_name(e):
    return e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM).AsString() if isinstance(e, FamilySymbol) else e.Name


def symbol(doc, fam, rec=None):
    """The record's type of a family, else its first."""
    first = None
    for sid in fam.GetFamilySymbolIds():
        s = doc.GetElement(sid)
        if rec is None or type_name(s) == rec.get("type"):
            return s
        first = first or s
    return first


# ---------------------------------------------------------------------------
# Investigate
# ---------------------------------------------------------------------------
def usable(sym, kinds=(FamilyPlacementType.OneLevelBased, FamilyPlacementType.WorkPlaneBased)):
    """None, or why this family cannot be prepared."""
    fam = sym.Family
    if fam.IsInPlace:
        return u"It is an in-place family."
    if not fam.IsEditable:
        return u"Revit does not let this family be edited."
    if fam.FamilyPlacementType not in kinds:
        return u"It is placed in a way this tool does not use ({0}).".format(fam.FamilyPlacementType)
    if fam.Name.startswith(u"ODI - "):
        return u"It is an ODI family: select the vendor family you want to use in its place."
    return None


def item_of(sym):
    return (PA.get_text(sym, PA.FAMILY_ITEM) or u"").strip()


def _id(i):
    try:
        return i.Value                                  # Revit 2024 and later
    except AttributeError:
        return i.IntegerValue


def _size(inst):
    bb = inst.get_BoundingBox(None)
    return [(bb.Max.X - bb.Min.X) / IN, (bb.Max.Y - bb.Min.Y) / IN, (bb.Max.Z - bb.Min.Z) / IN]


def _lengths(inst, sym):
    """[(name, is instance)] of the length parameters that can be set."""
    out = []
    for e, ins in ((sym, False), (inst, True)):
        for p in e.Parameters:
            try:
                ok = p.StorageType == StorageType.Double and not p.IsReadOnly and \
                    p.Definition.GetDataType() == SpecTypeId.Length and _id(p.Id) >= 0
            except Exception:
                ok = False
            if ok:
                out.append((p.Definition.Name, ins))
    return out


class Found(object):
    """size: [w, d, h] inches in the family's axes; drivers: {axis: (parameter, is instance)}."""

    def __init__(self, sym):
        self.sym, self.size, self.drivers = sym, None, {}


def _place(doc, sym):
    lv = FilteredElementCollector(doc).OfClass(Level).FirstElement()
    if sym.Family.FamilyPlacementType == FamilyPlacementType.WorkPlaneBased:
        from Autodesk.Revit.DB import Plane, SketchPlane
        sp = SketchPlane.Create(doc, Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ.Zero))
        return doc.Create.NewFamilyInstance(sp.GetPlaneReference(), XYZ.Zero, XYZ.BasisX, sym)
    return doc.Create.NewFamilyInstance(XYZ.Zero, sym, lv, StructuralType.NonStructural)


def investigate(doc, sym):
    """Place it for a moment and move each length parameter a little: what drives which size, one for one. Rolled back."""
    f = Found(sym)
    t = Transaction(doc, "Investigate family")
    t.Start()
    try:
        if not sym.IsActive:
            sym.Activate()
        inst = _place(doc, sym)
        doc.Regenerate()
        f.size = _size(inst)
        best = {}
        for n, ins in _lengths(inst, sym):
            for step in (STEP, -STEP):                  # larger, or smaller when Revit will not have it larger
                st = SubTransaction(doc)
                st.Start()
                d = None
                try:
                    p = (inst if ins else sym).LookupParameter(n)
                    if p.AsDouble() + step * IN > 0 and p.Set(p.AsDouble() + step * IN):
                        doc.Regenerate()
                        d = [(b - a) / step for a, b in zip(f.size, _size(inst))]
                except Exception:
                    d = None
                st.RollBack()
                if d is None:
                    continue
                moved = [i for i in range(3) if abs(d[i]) > 0.03]
                if len(moved) == 1 and abs(d[moved[0]] - 1.0) < 0.07:      # that size, one for one
                    i = moved[0]
                    score = (AXES[i].lower() in n.lower() or (i == 0 and "length" in n.lower()), -len(n))
                    if i not in best or score > best[i][0]:
                        best[i] = (score, n, ins)
                break
        f.drivers = dict((AXES[i], (b[1], b[2])) for i, b in best.items())
    finally:
        t.RollBack()
    return f


# ---------------------------------------------------------------------------
# Adopt
# ---------------------------------------------------------------------------
class _Reload(IFamilyLoadOptions):
    def OnFamilyFound(self, in_use, overwrite):
        overwrite.Value = True
        return True

    def OnSharedFamilyFound(self, shared, in_use, source, overwrite):
        overwrite.Value = True
        return True


class _NoErrors(IFailuresPreprocessor):
    """Warnings go; an error rolls the change back."""

    def PreprocessFailures(self, fa):
        for f in list(fa.GetFailureMessages()):
            if f.GetSeverity() == FailureSeverity.Warning:
                fa.DeleteWarning(f)
            else:
                return FailureProcessingResult.ProceedWithRollBack
        return FailureProcessingResult.Continue


def controls(fdoc, drivers):
    """ODI Width / Depth / Height, each driving the vendor's parameter by formula, each in its own transaction: one
    the family does not take (its own formulas, or geometry that fails) is left out. Returns the names added."""
    fm, added = fdoc.FamilyManager, []
    for axis, (name, ins) in sorted(drivers.items()):
        have = dict((p.Definition.Name, p) for p in fm.Parameters)
        vp, cn = have.get(name), CONTROL[axis]
        if vp is None or vp.IsDeterminedByFormula or cn in have:
            continue
        t = Transaction(fdoc, cn)
        o = t.GetFailureHandlingOptions()
        o.SetFailuresPreprocessor(_NoErrors())
        t.SetFailureHandlingOptions(o)
        t.Start()
        try:
            cp = fm.AddParameter(cn, GroupTypeId.Constraints, SpecTypeId.Length, vp.IsInstance)
            was = fm.CurrentType
            for ty in list(fm.Types):
                if (ty.Name or u"").strip():
                    fm.CurrentType = ty
                    fm.Set(cp, ty.AsDouble(vp) or 0.0)
            fm.CurrentType = was
            fm.SetFormula(vp, cn)
            if t.Commit() == TransactionStatus.Committed:
                added.append(cn)
        except Exception:
            pass
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
    return added


def identify(fdoc, app, key):
    """ODI Family Item = key, in every type (inside a transaction of the family)."""
    fm = fdoc.FamilyManager
    if fm.CurrentType is None:
        fm.NewType(u"Standard")
    p = next((p for p in fm.Parameters if p.Definition.Name == PA.FAMILY_ITEM), None)
    if p is None:
        p = PA.with_definitions(app, [PA.FAMILY_ITEM],
                                lambda d: fm.AddParameter(d[PA.FAMILY_ITEM], GroupTypeId.IdentityData, False))
    was = fm.CurrentType
    for ty in list(fm.Types):
        if (ty.Name or u"").strip():
            fm.CurrentType = ty
            fm.Set(p, key)
    fm.CurrentType = was


def mark_discipline(doc, app, family, discipline):
    """ODI Family Discipline = discipline in every type of the family, and load it back (outside a transaction).
    In-place families can't be edited this way: raises, so the caller marks their elements instead."""
    if family.IsInPlace:
        raise Exception(u"{0} is an in-place family".format(family.Name))
    fdoc = doc.EditFamily(family)
    try:
        fm = fdoc.FamilyManager
        t = Transaction(fdoc, "ODI Family Discipline")
        t.Start()
        try:
            if fm.CurrentType is None:
                fm.NewType(u"Standard")
            p = next((p for p in fm.Parameters if p.Definition.Name == PA.FAMILY_DISCIPLINE), None)
            if p is None:
                p = PA.with_definitions(app, [PA.FAMILY_DISCIPLINE], lambda d: fm.AddParameter(
                    d[PA.FAMILY_DISCIPLINE], GroupTypeId.IdentityData, False))
            was = fm.CurrentType
            for ty in list(fm.Types):
                if (ty.Name or u"").strip():
                    fm.CurrentType = ty
                    fm.Set(p, discipline)
            fm.CurrentType = was
            if t.Commit() != TransactionStatus.Committed:
                raise Exception(u"Revit did not accept the change to the family.")
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            raise
        fdoc.LoadFamily(doc, _Reload())
    finally:
        fdoc.Close(False)


def type_values(fdoc, app, values):
    """values {shared parameter name: text}: added to the family as type parameters set in every type where it has
    none; where it has one, its own value is kept. Inside a transaction of the family. Returns {name: value used}."""
    fm = fdoc.FamilyManager
    out = {}
    for name, v in (values or {}).items():
        p = next((p for p in fm.Parameters if p.Definition.Name == name), None)
        if p is not None:
            got = fm.CurrentType.AsString(p) if fm.CurrentType is not None else None
            out[name] = got if got else v
            if got:
                continue
        else:
            p = PA.with_definitions(app, [name], lambda d: fm.AddParameter(d[name], GroupTypeId.Plumbing, False))
        was = fm.CurrentType
        for ty in list(fm.Types):
            if (ty.Name or u"").strip():
                fm.CurrentType = ty
                fm.Set(p, v)
        fm.CurrentType = was
        out[name] = v
    return out


def adopt(doc, app, found, key, turn, resources_dir, work_plane=False, values=None):
    """Give the family what the tool reads, save it with the standards, load it back. work_plane: placed on a face or
    plane (else stands on the level). values: {shared parameter name: text} the tool reads from the family too (see
    type_values; the record keeps them under "params"). Returns (record, [controls added])."""
    sym = found.sym
    name, tname = sym.Family.Name, type_name(sym)
    fdoc = doc.EditFamily(sym.Family)
    try:
        added = controls(fdoc, found.drivers)
        t = Transaction(fdoc, "ODI parameters")
        t.Start()
        try:
            identify(fdoc, app, key)
            kept = type_values(fdoc, app, values)
            wp = fdoc.OwnerFamily.get_Parameter(BuiltInParameter.FAMILY_WORK_PLANE_BASED)
            if wp is not None and not wp.IsReadOnly and bool(wp.AsInteger()) != work_plane:
                wp.Set(1 if work_plane else 0)
            if t.Commit() != TransactionStatus.Committed:
                raise Exception(u"Revit did not accept the changes to the family.")
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            raise
        fname = re.sub(r'[<>:"/\\|?*]', "_", name) + ".rfa"
        if not os.path.isdir(folder(resources_dir)):
            os.makedirs(folder(resources_dir))
        o = SaveAsOptions()
        o.OverwriteExistingFile = True
        fdoc.SaveAs(os.path.join(folder(resources_dir), fname), o)
        fdoc.LoadFamily(doc, _Reload())
    finally:
        fdoc.Close(False)
    w, d, h = found.size
    if turn in (90, 270):
        w, d = d, w
    rec = dict(family=name, type=tname, file=fname, w=round(w, 2), d=round(d, 2), h=round(h, 2), turn=turn,
               controls=sorted(CONTROL[a] for a in found.drivers if CONTROL[a] in added))
    if values:
        rec["params"] = kept
    put(resources_dir, key, rec)
    return rec, added


# ---------------------------------------------------------------------------
# Button
# ---------------------------------------------------------------------------
class Choice(object):
    def __init__(self, key, text):
        self.key, self.text = key, text

    def __str__(self):
        return self.text


def selected(doc, uidoc, what):
    """The family type selected (an instance, a type or a family in the Project Browser), else picked."""
    from Autodesk.Revit.UI.Selection import ObjectType
    from pyrevit import forms
    for i in uidoc.Selection.GetElementIds():
        e = doc.GetElement(i)
        if isinstance(e, FamilyInstance):
            return e.Symbol
        if isinstance(e, FamilySymbol):
            return e
        if isinstance(e, Family):
            for sid in e.GetFamilySymbolIds():
                return doc.GetElement(sid)
    with forms.WarningBar(title=u"Pick the vendor family to use in the {0}".format(what)):
        e = doc.GetElement(uidoc.Selection.PickObject(ObjectType.Element, "Pick a family").ElementId)
    return e.Symbol if isinstance(e, FamilyInstance) else None


def run(resources_dir, what, items, guess, kinds, work_plane, after=None, fmt=None, front=True, values=None):
    """The button. what: 'kitchen tool'; items: [(key, label)]; guess(sym) -> key or None; kinds: placement types it
    takes; work_plane(key) -> bool; after(): the tool takes up the new record; fmt(inches) -> text; front: ask which
    way its front faces; values(key) -> {shared parameter name: text} written to the family where it has none."""
    from Autodesk.Revit.Exceptions import OperationCanceledException
    from pyrevit import HOST_APP, forms
    doc, uidoc, app = HOST_APP.doc, HOST_APP.uidoc, HOST_APP.app
    fmt = fmt or (lambda v: u'{0:.1f}"'.format(v))
    try:
        sym = selected(doc, uidoc, what)
    except OperationCanceledException:
        return
    if sym is None:
        forms.alert(u"Select a family placed in the model, or its type in the Project Browser.")
        return
    why = usable(sym, kinds)
    if why:
        forms.alert(u"{0} cannot be prepared. {1}".format(sym.FamilyName, why))
        return
    now = load(resources_dir)
    g = guess(sym)
    labels = dict(items)
    choices = sorted((Choice(k, u"{0}{1}".format(lb, u"   (now: {0})".format(now[k]["family"]) if k in now else u""))
                      for k, lb in items), key=lambda c: (c.key != g, c.text))
    pick = forms.SelectFromList.show(choices, title=u"What is {0}?".format(sym.FamilyName), button_name=u"Next",
                                     multiselect=False)
    if pick is None:
        return
    key, turn = pick.key, 0
    if front:
        turns = [Choice(a, u"Front faces -Y as modelled" if a == 0 else u"Turn {0} degrees".format(a)) for a in TURNS]
        tp = forms.SelectFromList.show(turns, title=u"Which way is its front?", button_name=u"Next", multiselect=False)
        if tp is None:
            return
        turn = tp.key
    found = investigate(doc, sym)
    w, d, h = found.size
    lines = [u"{0} : {1}".format(sym.FamilyName, type_name(sym)),
             u"Size {0} x {1} x {2} (across x front to back x tall).".format(fmt(w), fmt(d), fmt(h)), u""]
    for a in AXES:
        dv = found.drivers.get(a)
        lines.append(u"{0}: {1}".format(a, u"'{0}' ({1}), driven by {2}".format(
            dv[0], u"instance" if dv[1] else u"type", CONTROL[a]) if dv else u"fixed (no parameter changes it alone)"))
    lines += [u"", u"The {0} uses it as {1} from now on, with this size. What it needs to know about the item "
              u"(loads, pipes, clearances) stays in the tool.".format(what, labels[key])]
    if forms.alert(u"\n".join(lines), title=u"Prepare Family", options=[u"Prepare", u"Cancel"],
                   warn_icon=False) != u"Prepare":
        return
    try:
        rec, added = adopt(doc, app, found, key, turn, resources_dir, work_plane(key),
                           values(key) if values is not None else None)
        if after is not None:
            after()
    except Exception:
        forms.alert(u"Could not prepare {0}:\n\n{1}".format(sym.FamilyName, traceback.format_exc()))
        return
    forms.alert(u"{0} is now the {1} the {2} uses.\nSaved to _Resources\\Standards. To go back to the ODI family, "
                u"take its entry out of standards.json there.\n\nAdded: ODI Family Item{3}.".format(
                    rec["family"], labels[key], what, u", " + u", ".join(added) if added else u""),
                title=u"Prepare Family", warn_icon=False)
