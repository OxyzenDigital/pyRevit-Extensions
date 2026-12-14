# -*- coding: utf-8 -*-
"""Prepare Family: make a vendor family the ODI standard for a restroom item.

  measure()      reads its real size and how it is mounted (from a placed one, or a trial placement)
  inject()       gives the family the parameters the ODI families have, saves it to _Resources/Standards, loads it back
  resolve()      the types of the standards for a build (loads them into a project that does not have them)
  swap_placed()  puts it in restrooms placed before, where the old item was
standards.py keeps the record. (Revit / IronPython.)"""

import math
import os
import re
import traceback

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ConnectorElement,
    ElementId,
    Family,
    FamilyInstance,
    FamilyPlacementType,
    FamilySymbol,
    FilteredElementCollector,
    GenericForm,
    GroupTypeId,
    IFamilyLoadOptions,
    Level,
    MEPSystemClassification,
    Plane,
    SaveAsOptions,
    SketchPlane,
    StorageType,
    Transaction,
    TransactionStatus,
    Wall,
    XYZ,
)
from Autodesk.Revit.DB.Plumbing import PipeSystemType
from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from odishared.ui import severity as SV
from odishared.ui import theme as UT
from pyrevit import HOST_APP, forms

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import dwv as DWV
from adarestroom import edit as E
from adarestroom import families as F
from adarestroom import layout as L
from adarestroom import modelscene as MS
from adarestroom import roommodel as RM
from adarestroom import standards as ST
from adarestroom import track as TR
from odishared import clearance as CL
from odishared import params as PA

IN = 1.0 / 12.0
MOUNTS = [C.Option("level", u"Floor (stands on the level)"), C.Option("wall", u"Wall (face-based)")]
TURNS = [C.Option(str(a), u"{0} degrees".format(a) if a else u"As modelled (front to -Y)", turn=a)
         for a in (0, 90, 180, 270)]
FITTING_PARAMS = [PA.RESTROOM_ID, PA.ITEM_KEY, PA.ITEM_SOURCE, PA.UNIT_ID, PA.UNIT_NAME]


# ---------------------------------------------------------------------------
# Measuring
# ---------------------------------------------------------------------------
class Measured(object):
    """pts: geometry in the family's axes, inches. mount / turn: how it is used. aff: its origin above the floor
    (None: not placed). host_face: the wall's face in those axes (wall-hosted). sure: the turn was read off a wall."""

    def __init__(self, sym, pts):
        self.sym, self.pts = sym, pts
        self.mount, self.turn, self.aff, self.host_face, self.sure = "level", 0, None, None, False
        self.can_choose = sym.Family.FamilyPlacementType == FamilyPlacementType.WorkPlaneBased


def usable(doc, sym):
    """None, or why this family cannot be used."""
    fam = sym.Family
    if fam.IsInPlace:
        return u"It is an in-place family."
    if not fam.IsEditable:
        return u"Revit does not let this family be edited."
    if fam.FamilyPlacementType not in (FamilyPlacementType.OneLevelBased, FamilyPlacementType.OneLevelBasedHosted,
                                       FamilyPlacementType.WorkPlaneBased):
        return u"It is placed in a way the restroom tools do not support ({0}).".format(fam.FamilyPlacementType)
    if sym.FamilyName in ST.BY_NAME and F.is_generated(doc, fam):
        return u"It is the ODI family itself: select the vendor family you want to use in its place."
    return None


def _local(inst):
    inv = inst.GetTransform().Inverse
    return [(p.X / IN, p.Y / IN, p.Z / IN) for p in (inv.OfPoint(q) for q in B._geom_points(inst))]


def _wall_behind(doc, inst):
    """Unit vector out of the straight wall the instance stands against (within 8 inches), or None."""
    bb = inst.get_BoundingBox(None)
    if bb is None:
        return None
    mid, best = (bb.Min + bb.Max) * 0.5, None
    phase = TR.phase_of(inst)
    for w in FilteredElementCollector(doc).OfClass(Wall):
        crv = getattr(w.Location, "Curve", None)
        if crv is None or crv.GetType().Name != "Line" or not TR.stands(w, phase):
            continue
        p0 = crv.GetEndPoint(0)
        d = crv.Direction
        s = (mid - p0).DotProduct(d)
        wb = w.get_BoundingBox(None)
        if not 0.0 <= s <= crv.Length or wb is None or not wb.Min.Z - 0.5 <= mid.Z <= wb.Max.Z:
            continue
        n = XYZ(-d.Y, d.X, 0.0)
        off = (mid - p0).DotProduct(n)
        if off < 0:
            n, off = n.Negate(), -off
        half = abs(n.X) * (bb.Max.X - bb.Min.X) / 2.0 + abs(n.Y) * (bb.Max.Y - bb.Min.Y) / 2.0
        gap = abs(off - half - w.Width / 2.0)
        if gap < 8.0 * IN and (best is None or gap < best[0]):
            best = (gap, n)
    return best[1] if best is not None else None


def measure(doc, elem):
    """Measured of a placed instance, or of a family type (placed for a moment and taken away again)."""
    if isinstance(elem, FamilySymbol):
        return _measure_type(doc, elem)
    sym, tr = elem.Symbol, elem.GetTransform()
    m = Measured(sym, _local(elem))
    lv = doc.GetElement(elem.LevelId) if elem.LevelId != ElementId.InvalidElementId else None
    if lv is None:                              # face-based: the level at or below it
        lv = min(FilteredElementCollector(doc).OfClass(Level),
                 key=lambda l: (l.Elevation > tr.Origin.Z + 0.1, abs(l.Elevation - tr.Origin.Z)))
    m.aff = (tr.Origin.Z - lv.Elevation) / IN
    pt = sym.Family.FamilyPlacementType
    if pt == FamilyPlacementType.OneLevelBasedHosted:
        m.mount = "host"
        crv = getattr(getattr(elem.Host, "Location", None), "Curve", None)
        if isinstance(elem.Host, Wall) and crv is not None:
            c = tr.Inverse.OfPoint(crv.Project(tr.Origin).XYZPoint)
            m.host_face = c.Y / IN + elem.Host.Width / IN / 2.0
    elif pt == FamilyPlacementType.WorkPlaneBased and abs(tr.BasisZ.Z) < 0.5:
        m.mount = "wall"
    if m.mount == "level" and m.pts:
        n = _wall_behind(doc, elem)
        if n is not None:
            v = tr.Inverse.OfVector(n)
            m.turn = int(round(math.degrees(-math.pi / 2.0 - math.atan2(v.Y, v.X)) / 90.0)) * 90 % 360
            m.sure = True
        else:
            m.turn = ST.guess_turn(m.pts)
    return m


def _measure_type(doc, sym):
    if sym.Family.FamilyPlacementType == FamilyPlacementType.OneLevelBasedHosted:
        raise ValueError(u"This family is hosted by a wall or ceiling: place one, select it, and prepare it from there.")
    t = Transaction(doc, "Measure family")
    t.Start()
    try:
        lv = FilteredElementCollector(doc).OfClass(Level).FirstElement()
        inst = B.place_point_family(doc, sym, XYZ.Zero, lv)
        doc.Regenerate()
        m = Measured(sym, _local(inst))
    finally:
        t.RollBack()
    if m.pts:
        m.turn = ST.guess_turn(m.pts)
    return m


def guess_slot(sym):
    """The slot a family is probably for, from its parameters or names (None: no idea)."""
    key = PA.get_text(sym, PA.FAMILY_ITEM) or RM.recognize(sym.Category.Name if sym.Category is not None else u"",
                                                           sym.FamilyName, B.elem_name(sym))
    for s in ST.SLOTS:
        rec = ST.current().get(s.name)
        if rec is not None and rec["family"] == sym.FamilyName:
            return s
    for s in ST.SLOTS:
        if s.name == sym.FamilyName or (key and (s.key == key or key in s.item_keys)):
            return s
    return None


# ---------------------------------------------------------------------------
# Parameters in the family
# ---------------------------------------------------------------------------
class _Reload(IFamilyLoadOptions):
    """The family comes back with the new parameters; the values you have in the project stay."""

    def OnFamilyFound(self, in_use, overwrite):
        overwrite.Value = False
        return True

    def OnSharedFamilyFound(self, shared, in_use, source, overwrite):
        overwrite.Value = False
        return True


def odi_params(slot):
    """[(name, text)] the ODI family of this slot has: plumbing data and the ADA reference."""
    sp = F.SPECS.get(slot.name)
    return [(n, v) for n, kind, _i, v, _f in (sp.params if sp is not None else ())
            if kind == "text" and n.startswith("ODI ") and n != F.VERSION_PARAM]


def connectors(doc, sym):
    """System names of the family's connectors ('Sanitary', 'DomesticColdWater'...), read in the family."""
    fdoc = doc.EditFamily(sym.Family)
    out = []
    try:
        for c in FilteredElementCollector(fdoc).OfClass(ConnectorElement):
            try:
                out.append(str(c.SystemClassification))
            except Exception:
                pass
    finally:
        fdoc.Close(False)
    return out


def _add_params(fdoc, app, slot, type_name):
    """The parameters and their values, in every type; what the vendor filled in stays. Returns the names added."""
    fm = fdoc.FamilyManager
    if fm.CurrentType is None:
        fm.NewType(type_name)
    added = []
    have = dict((p.Definition.Name, p) for p in fm.Parameters)
    if PA.FAMILY_ITEM not in have:
        have[PA.FAMILY_ITEM] = PA.with_definitions(
            app, [PA.FAMILY_ITEM], lambda d: fm.AddParameter(d[PA.FAMILY_ITEM], GroupTypeId.IdentityData, False))
        added.append(PA.FAMILY_ITEM)
    vals = [(have[PA.FAMILY_ITEM], slot.key, True)]
    for n, v in odi_params(slot):
        if n not in have:
            have[n] = F._add_param(fm, n, "text", False)
            added.append(n)
        p = have[n]
        if p.StorageType == StorageType.String and not p.IsDeterminedByFormula:
            vals.append((p, v, False))
    was = fm.CurrentType
    for ty in list(fm.Types):
        if not (ty.Name or u"").strip():
            continue
        fm.CurrentType = ty
        for p, v, always in vals:
            if always or not (fm.CurrentType.AsString(p) or u"").strip():
                fm.Set(p, v)
    fm.CurrentType = was
    return added


def _stands_free(doc, fam):
    """It can be made level-based like the ODI families: no host, and none of those placed hangs on a wall or slope.
    Revit swaps types only between families that attach the same way."""
    p = fam.get_Parameter(BuiltInParameter.FAMILY_HOSTING_BEHAVIOR)
    if fam.FamilyPlacementType != FamilyPlacementType.WorkPlaneBased or (p is not None and p.AsInteger() != 0):
        return False
    return all(i.GetTransform().BasisZ.Z > 0.999 for i in FilteredElementCollector(doc).OfClass(FamilyInstance)
               if i.Symbol.Family.Id == fam.Id)


def _level_based(fam):
    """Turn 'Work Plane-Based' off (inside a transaction of the family's document)."""
    p = fam.get_Parameter(BuiltInParameter.FAMILY_WORK_PLANE_BASED)
    if p is not None and not p.IsReadOnly and p.AsInteger() != 0:
        p.Set(0)


def same_kind(doc, slot, sym):
    """Revit's own Type Selector can swap between the ODI family and sym (True when the project has no ODI one)."""
    odi = F.find_family(doc, slot.name)
    return odi is None or odi.FamilyPlacementType == sym.Family.FamilyPlacementType


CARRIER = "ODI Pipe Connection"         # subcategory of the small hidden solids the connectors sit on


FLOW = ("RBS_PIPE_FLOW_CONFIGURATION_PARAM", "RBS_PIPE_FLOW_DIRECTION_PARAM", "RBS_PIPE_FITTING_LOSS_METHOD_PARAM",
        "RBS_PIPE_FIXTURE_UNITS_PARAM", "RBS_PIPE_FLOW_PARAM", "RBS_PIPE_PRESSUREDROP_PARAM", "RBS_CONNECTOR_DESCRIPTION")


def _flow(fdoc, ce):
    """[(parameter, value, family parameter it is tied to)] of a connector: what the vendor says about its flow."""
    out = []
    for n in FLOW:
        bip = getattr(BuiltInParameter, n, None)
        q = ce.get_Parameter(bip) if bip is not None else None
        if q is not None:
            v = q.AsInteger() if q.StorageType == StorageType.Integer else (
                q.AsDouble() if q.StorageType == StorageType.Double else q.AsString())
            out.append((bip, v, fdoc.FamilyManager.GetAssociatedFamilyParameter(q)))
    return out


def _set_connectors(fdoc, rough):
    """Take the family's drain and water connectors out and put the ODI ones in (standards.rough_in): pipes drawn for
    the ODI family then meet this one too."""
    ours = set(str(getattr(MEPSystemClassification, r[0])) for r in rough)
    gone = [e.Id for e in FilteredElementCollector(fdoc).OfClass(GenericForm)
            if e.Subcategory is not None and e.Subcategory.Name == CARRIER]
    was = {}
    for e in FilteredElementCollector(fdoc).OfClass(ConnectorElement):
        try:
            system = str(e.SystemClassification)
        except Exception:
            continue
        if system in ours:
            was.setdefault(system, _flow(fdoc, e))
            gone.append(e.Id)
    for i in gone:
        e = fdoc.GetElement(i)
        if e is not None:                               # a connector goes with the solid it sits on
            e.Pinned = False
            fdoc.Delete(i)
    parent = fdoc.OwnerFamily.FamilyCategory
    sub = [s for s in parent.SubCategories if s.Name == CARRIER]
    sub = sub[0] if sub else fdoc.Settings.Categories.NewSubcategory(parent, CARRIER)
    for system, dia, p, n in rough:
        n = XYZ(*[float(v) for v in n])
        at = XYZ(*[v * IN for v in p]).Subtract(n.Multiply(0.25 * IN))
        pl = Plane.CreateByNormalAndOrigin(n, at)
        loop = F._circle_loop(at, 0.25 * IN, pl.XVec, pl.YVec)
        ext = fdoc.FamilyCreate.NewExtrusion(True, F._profile(loop), SketchPlane.Create(fdoc, pl), 0.25 * IN)
        ext.Subcategory = sub
        fdoc.Regenerate()
        ce = ConnectorElement.CreatePipeConnector(fdoc, getattr(PipeSystemType, system),
                                                  F._face_ref(fdoc, ext, (n.X, n.Y, n.Z)))
        for bip, v in ((BuiltInParameter.CONNECTOR_RADIUS, dia * IN / 2.0), (BuiltInParameter.CONNECTOR_DIAMETER, dia * IN)):
            q = ce.get_Parameter(bip)
            if q is not None and not q.IsReadOnly:
                q.Set(v)
                break
        for bip, v, link in was.get(str(getattr(MEPSystemClassification, system)), ()):
            q = ce.get_Parameter(bip)
            try:
                if link is not None:
                    fdoc.FamilyManager.AssociateElementParameterToFamilyParameter(q, link)
                elif q is not None and not q.IsReadOnly:
                    q.Set(v)
            except Exception:
                pass                                    # a value that does not go with the others
        ext.get_Parameter(BuiltInParameter.IS_VISIBLE_PARAM).Set(0)


def _save(fdoc, folder, fname):
    if not os.path.isdir(folder):
        os.makedirs(folder)
    o = SaveAsOptions()
    o.OverwriteExistingFile = True
    fdoc.SaveAs(os.path.join(folder, fname), o)
    F._remove_backups(folder, os.path.splitext(fname)[0])


def inject(doc, app, sym, slot, resources_dir, level_based=False, rough=()):
    """Add the parameters to the family (level_based: and let it stand on the level), save it with the standards, load it back into the project. Returns
    (type, file name, [parameters added]). Not inside a transaction."""
    type_name, name = B.elem_name(sym), sym.Family.Name
    fdoc = doc.EditFamily(sym.Family)
    try:
        t = Transaction(fdoc, "ODI parameters")
        t.Start()
        try:
            added = _add_params(fdoc, app, slot, type_name or name)
            if level_based:
                _level_based(fdoc.OwnerFamily)
            if rough:
                _set_connectors(fdoc, rough)
            if t.Commit() != TransactionStatus.Committed:
                raise Exception(u"Revit did not accept the changes to the family.")
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            raise
        fname = re.sub(r'[<>:"/\\|?*]', "_", name) + ".rfa"
        _save(fdoc, ST.folder(resources_dir), fname)
        fdoc.LoadFamily(doc, _Reload())
    finally:
        fdoc.Close(False)
    new = find_type(doc, name, type_name)
    if new is None:
        raise Exception(u"{0} did not load back into the project.".format(name))
    return new, fname, added


def inject_fitting(doc, app, sym):
    """Add restroom tracking parameters to the loaded family without changing its connectors or routing rules."""
    fam = sym.Family
    if fam.IsInPlace or not fam.IsEditable:
        raise ValueError(u"Revit does not allow this fitting family to be edited.")
    fdoc = doc.EditFamily(fam)
    try:
        fm = fdoc.FamilyManager
        existing = dict((p.Definition.Name, p) for p in fm.Parameters if p.Definition.Name in FITTING_PARAMS)
        for name, param in existing.items():
            if not param.IsShared or not param.IsInstance or str(param.GUID).lower() != PA.DEFS[name][1].lower():
                raise ValueError(u'{0} already has an incompatible "{1}" parameter. '
                                 u"Resolve the conflict in the family before preparing it.".format(fam.Name, name))
        missing = [name for name in FITTING_PARAMS if name not in existing]
        if not missing:
            return []
        t = Transaction(fdoc, "ODI fitting parameters")
        t.Start()
        try:
            def add(defs):
                for name in missing:
                    fm.AddParameter(defs[name], GroupTypeId.IdentityData, True)
            PA.with_definitions(app, missing, add)
            if t.Commit() != TransactionStatus.Committed:
                raise Exception(u"Revit did not accept the fitting parameters.")
        except Exception:
            if t.GetStatus() == TransactionStatus.Started:
                t.RollBack()
            raise
        if fdoc.LoadFamily(doc, _Reload()) is None:
            raise Exception(u"The prepared fitting could not be reloaded into the project.")
        return missing
    finally:
        fdoc.Close(False)


def find_type(doc, family, type_name):
    for s in FilteredElementCollector(doc).OfClass(FamilySymbol):
        if s.FamilyName == family and B.elem_name(s) == type_name:
            return s
    return None


def resolve(doc, resources_dir, names, notes):
    """{ODI family name: (type, record)} of the standards among names; loads those the project does not have."""
    out = {}
    for n in names:
        rec = ST.current().get(n)
        if rec is None:
            continue
        s = find_type(doc, rec["family"], rec["type"])
        path = os.path.join(ST.folder(resources_dir), rec["file"])
        if s is None and os.path.isfile(path):
            t = Transaction(doc, "Load " + rec["family"])
            t.Start()
            try:
                if F.find_family(doc, rec["family"]) is None:
                    doc.LoadFamily(path)
                else:
                    doc.LoadFamilySymbol(path, rec["type"])
                t.Commit()
            except Exception:
                if t.GetStatus() == TransactionStatus.Started:
                    t.RollBack()
            s = find_type(doc, rec["family"], rec["type"])
        if s is None:
            notes[n] = (u"failed: your standard {0} is neither in the project nor in _Resources\\Standards; the ODI "
                        u"family was used").format(ST.title(rec))
        else:
            out[n] = (s, rec)
    return out


def prepare(doc, app, sym, slot, rec, resources_dir, m=None):
    """Make sym the standard of the slot. m (Measured): also give it the ODI pipe connectors. Returns (type,
    [parameters added])."""
    sp = F.SPECS.get(slot.name)
    rough = ST.rough_in(sp.prims, sp.connectors, m.pts, rec, m.host_face) \
        if m is not None and sp is not None and slot.kind in ("fixture", "floor") else ()
    new, fname, added = inject(doc, app, sym, slot, resources_dir,
                               rec["mount"] == "level" and _stands_free(doc, sym.Family), rough)
    odi = F.find_family(doc, slot.name)
    if odi is not None and not same_kind(doc, slot, new) and _stands_free(doc, odi):      # changed in this project
        fdoc = doc.EditFamily(odi)                      # through the family: those placed let go of their old host
        try:
            t = Transaction(fdoc, "On the level")
            t.Start()
            _level_based(fdoc.OwnerFamily)
            t.Commit()
            fdoc.LoadFamily(doc, _Reload())
        finally:
            fdoc.Close(False)
    ST.put(resources_dir, slot.name, dict(rec, family=new.FamilyName, type=B.elem_name(new), file=fname))
    return new, added


# ---------------------------------------------------------------------------
# Restrooms placed before
# ---------------------------------------------------------------------------
def placed_items(doc, slot, infos=None):
    """[(restroom, Found)] of the items of this slot the tool placed. Not those in a group of yours: Revit only
    changes them while the group is edited."""
    out = []
    if infos is None:
        infos = E.all_infos(doc, FilteredElementCollector(doc).OfClass(Level).FirstElement())
    two = len([s for s in ST.SLOTS if s.key == slot.key]) > 1           # two kinds of WC / lavatory: only this kind
    for inf in infos:
        if two and (inf.settings or {}).get(slot.key) not in (None, slot.opts[0].Key):
            continue
        for k, f in sorted(MS.read(doc, inf).tool.items()):
            if (k in slot.item_keys or (slot.key == "light" and k.startswith("light_"))) \
                    and not E.grouped(doc.GetElement(MS.eid(f.elem_id))):
                out.append((inf, f))
    return out


def swap_placed(doc, slot, sym, rec, items, notes):
    """Replace the items by the standard, in place (own transaction). Returns how many."""
    items = [(i, f) for i, f in items if not (f.family == sym.FamilyName and f.type_name == B.elem_name(sym))]
    if not items:
        return 0
    n = 0
    t = Transaction(doc, u"ODI Restroom - swap {0}".format(slot.Label))
    t.Start()
    try:
        for inf, f in items:
            n += _swap_one(doc, inf, f, slot, sym, rec, notes) is not None
        if t.Commit() != TransactionStatus.Committed:
            raise Exception(u"Revit refused the swap.")
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        raise
    return n


def swappable(doc, ids):
    """[(slot, record, [(restroom, Found)] selected, [...] all)] for the placed items among ids (element ids) that
    have a standard and are not that family yet."""
    ids = set(B.eid_val(i) for i in ids)
    if not ids or not ST.current():
        return []
    infos, out = E.all_infos(doc, FilteredElementCollector(doc).OfClass(Level).FirstElement()), []
    for slot in ST.SLOTS:
        rec = ST.current().get(slot.name)
        if rec is None:
            continue
        al = [(i, f) for i, f in placed_items(doc, slot, infos)
              if (f.family, f.type_name) != (rec["family"], rec["type"])]
        mine = [(i, f) for i, f in al if f.elem_id in ids]
        if mine:
            out.append((slot, rec, mine, al))
    return out


def swap_to_standard(doc, resources_dir, slot, rec, items, notes):
    """Swap these items for the standard, loading it when the project does not have it. Returns how many."""
    got = resolve(doc, resources_dir, [slot.name], {}).get(slot.name)
    if got is None:
        notes.append(u"{0} is neither in the project nor in _Resources\\Standards.".format(ST.title(rec)))
        return 0
    return swap_placed(doc, slot, got[0], rec, items, notes)


def _offer_swap(doc, uidoc, resources_dir):
    """Placed restroom items are selected: swap them for your standard. True: that was what was wanted (or cancelled)."""
    found = swappable(doc, uidoc.Selection.GetElementIds())
    if not found:
        return False
    n, m = sum(len(x[2]) for x in found), sum(len(x[3]) for x in found)
    one = u"Swap the selected ({0})".format(n)
    every = u"Swap in all placed restrooms ({0})".format(m)
    pick = forms.alert(u"Swap for your standard?\n\n" + u"\n".join(
        u"{0}: {1}".format(s.Label, ST.title(r)) for s, r, _a, _b in found), title="Prepare Family", warn_icon=False,
        options=[one, every] if m > n else [one])
    if not pick:
        return True
    notes, done = [], 0
    for slot, rec, mine, al in found:
        done += swap_to_standard(doc, resources_dir, slot, rec, al if pick == every else mine, notes)
    forms.alert(u"\n".join([u"Swapped: {0}. Pipes that meet it stay connected; for others use Reconnect pipes on the "
                            u"Check tab of ADA Restroom, which also shows whether the room still passes.".format(done)] + sorted(set(notes))), title="Prepare Family", warn_icon=False)
    return True


def _swap_one(doc, inf, f, slot, sym, rec, notes):
    old = doc.GetElement(MS.eid(f.elem_id))
    fr, W, D = inf.room_frame(), inf.W, inf.D
    u, v = (f.box[0] + f.box[2]) / 2.0, (f.box[1] + f.box[3]) / 2.0
    walls, ceiling = {}, None
    for i in inf.member_ids:
        e = doc.GetElement(i)
        role = (B.parse_tag(e)[1] or "") if e is not None else ""
        if role.startswith("finish_wall_"):
            walls.setdefault(role[len("finish_wall_"):], []).append(e)
        elif role == "ceiling":
            ceiling = e
    extra = []
    if slot.kind == "ceiling":
        pt = fr.pt(u, v)
        inst = B.place_ceiling_family(doc, sym, pt, fr.level, f.box[4], ceiling, fr.U)
        doc.Regenerate()
        B._fit(doc, inst, pt, fr.U, fr.V, fr.level.Elevation, None, center_normal=True)
    else:
        o = slot.opts[-1] if f.key == "grab_rear" else slot.opts[0]
        wall, along = (None, 0.0) if slot.kind == "floor" else RM.box_wall(f.box, W, D)[:2]
        it = L.Item(f.key, o.Label, slot.name, wall=wall, along=along, width=o.width,
                    proj=getattr(o, "proj", None) or getattr(o, "depth", 0.0),
                    z0=f.box[4] if slot.kind in ("wall", "bar") else 0.0, z1=f.box[5], u=u, v=v,
                    plane="exterior" if f.outside else "wall",
                    params={"Length": o.width} if slot.key == "grab" else {})
        pt, n = B.item_spot(fr, it, W, D, B.BuildOptions())
        if f.outside:                                       # the sign: on the face it hangs on now
            pt = pt + n.Multiply((B.element_point(old) - pt).DotProduct(n))
        inst, extra = B.place_substitute(doc, sym, fr, it, pt, n, walls, notes, rec)
    if inst is None:
        return None
    for e in extra:
        B.tag(e, inf.rid, "host")
    B.tag(inst, inf.rid, f.key)
    doc.Regenerate()
    was, now = str(B.eid_val(old.Id)), str(B.eid_val(inst.Id))
    for z in CL.zones(doc, B.SOURCE):                       # its clearance zones go with the new one
        if PA.get_text(z, PA.CL_OWNER_ID) == was:
            PA.set_value(z, PA.CL_OWNER_ID, now)
            CL.link(doc, z)
    doc.Delete(old.Id)
    if slot.kind in ("fixture", "floor"):
        DWV.reconnect(doc, [inst])
    B.write_records(doc, [inst.Id] + [e.Id for e in extra], inf.placed_frame())
    return inst


# ---------------------------------------------------------------------------
# Window
# ---------------------------------------------------------------------------
def _is_joined(c):
    try:
        return c.IsConnected
    except Exception:
        return False


def fix_pipes(doc):
    """After the connectors moved: join the fixtures of placed restrooms to the pipes that meet them now."""
    infos = E.all_infos(doc, FilteredElementCollector(doc).OfClass(Level).FirstElement())
    fx = [e for i in infos for e in DWV.fixtures_of(doc, i) if not E.grouped(e)]
    if not fx:
        return 0
    t = Transaction(doc, u"ODI Restroom - reconnect pipes")
    t.Start()
    n = DWV.reconnect(doc, fx)[0]
    t.Commit() if n else t.RollBack()
    return n


class _FamiliesOnly(ISelectionFilter):
    def AllowElement(self, e):
        return isinstance(e, FamilyInstance) and not e.ViewSpecific

    def AllowReference(self, ref, pt):
        return False


def selected(doc, uidoc):
    """The family to prepare: a selected instance, or a type / family selected in the Project Browser; else picked."""
    for i in uidoc.Selection.GetElementIds():
        e = doc.GetElement(i)
        if isinstance(e, (FamilyInstance, FamilySymbol)):
            return e
        if isinstance(e, Family):
            for sid in e.GetFamilySymbolIds():
                return doc.GetElement(sid)
    with forms.WarningBar(title="Pick the family to use as the ODI standard"):
        return doc.GetElement(uidoc.Selection.PickObject(ObjectType.Element, _FamiliesOnly(), "Pick a family").ElementId)


class PrepareWindow(forms.WPFWindow):
    """A one-shot (modal) utility window, docs/UI_STANDARD.md section 9: Prepare and Use the ODI family again do their
    work from the window and say how it went in its status line."""

    def __init__(self, doc, m, conns, app=None, sym=None, resources_dir=None):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "prepare.xaml"))
        UT.apply(self)
        self.doc, self.m, self.conns = doc, m, conns
        self.app, self.sym, self.resources_dir = app, sym, resources_dir
        self.infos = E.all_infos(doc, FilteredElementCollector(doc).OfClass(Level).FirstElement())
        self.answer = None                  # None | "prepare" | "reset"
        self.slot = self.rec = None
        self._filling = True
        self.txtFamily.Text = u"{0} : {1}".format(m.sym.FamilyName, B.elem_name(m.sym))
        self.cbSlot.ItemsSource = ST.SLOTS
        self.cbMount.ItemsSource = MOUNTS
        self.cbTurn.ItemsSource = TURNS
        g = guess_slot(m.sym)
        self.cbSlot.SelectedIndex = ST.SLOTS.index(g) if g is not None else -1
        self.cbMount.SelectedIndex = 1 if m.mount == "wall" else 0
        self.cbMount.IsEnabled = m.can_choose
        if m.can_choose and m.aff is None and g is not None:            # not placed: how this item usually is
            self.cbMount.SelectedIndex = 0 if g.key in ("wc", "floor_drain") else 1
        self.cbTurn.SelectedIndex = m.turn // 90
        self.joined = sum(1 for i in FilteredElementCollector(doc).OfClass(FamilyInstance)
                          if i.Symbol.Family.Id == m.sym.Family.Id and any(_is_joined(x) for x in DWV._connectors(i)))
        self.txtTurn.Text = u"Read off the wall behind it." if m.sure else \
            u"Guessed from its tallest part: check the size below."
        self._filling = False
        for cb in (self.cbSlot, self.cbMount, self.cbTurn):
            cb.SelectionChanged += self._measure
        for tb in (self.tbW, self.tbD, self.tbH, self.tbFace):
            tb.LostFocus += self._typed
        self.chkConn.Checked += self._conn_changed
        self.chkConn.Unchecked += self._conn_changed
        self.btnPrepare.Click += self._prepare
        self.btnReset.Click += self._reset
        self._measure(None, None)

    def _measure(self, sender, args):
        if self._filling:
            return
        self.slot = self.cbSlot.SelectedItem
        self.btnPrepare.IsEnabled = self.slot is not None
        if self.slot is None:
            self.txtNow.Text = u"Choose what this family is."
            self.btnReset.IsEnabled = self.chkSwap.IsEnabled = False
            return
        m = self.m
        mount = m.mount if m.mount == "host" else MOUNTS[self.cbMount.SelectedIndex].Key
        self.rowTurn.IsEnabled = mount == "level"
        self.rec = ST.fit(self.slot, m.pts, mount, TURNS[self.cbTurn.SelectedIndex].turn, m.aff, m.host_face)
        cur = ST.current().get(self.slot.name)
        self.txtNow.Text = u"Standard now: {0}".format(ST.title(cur) if cur else u"the ODI family")
        self.btnReset.IsEnabled = cur is not None
        n = len(placed_items(self.doc, self.slot, self.infos))
        self.chkSwap.Content = u"Also swap it in the restrooms already placed ({0} item{1})".format(
            n, u"" if n == 1 else u"s")
        self.chkSwap.IsEnabled = n > 0
        self.chkConn.IsEnabled = self.slot.kind in ("fixture", "floor")
        self._show()

    def _conn_changed(self, sender, args):
        if self.rec is not None:
            self._show()

    def new_connectors(self):
        return self.chkConn.IsEnabled and bool(self.chkConn.IsChecked)

    def _show(self):
        r, s = self.rec, self.slot
        self._filling = True
        self.tbW.Text, self.tbD.Text, self.tbH.Text = [C.fmt_ft_in(r[k]) for k in ("w", "d", "h")]
        face = r["face"] if s.kind == "fixture" else r["bottom"]
        self.lblFace.Text = ST.FACE_LABEL.get(s.key, u"Bottom, above floor")
        self.tbFace.Text = C.fmt_ft_in(face) if face is not None else u""
        self.tbFace.IsEnabled = face is not None
        self._filling = False
        new = self.new_connectors()
        notes = ST.remarks(s, r, None if new else self.conns)
        if new and self.joined:
            notes.append(u"{0} placed already and connected to pipes: connectors move, so those pipes may come "
                         u"loose.".format(self.joined))
        self.txtNotes.Text = u"\n".join(u"- " + x for x in notes) if notes else u"Nothing to look at: it fits as it is."

    def _typed(self, sender, args):
        if self._filling or self.rec is None:
            return
        r = self.rec
        fields = [(self.tbW, "w"), (self.tbD, "d"), (self.tbH, "h")]
        if self.tbFace.IsEnabled:
            fields.append((self.tbFace, "face" if self.slot.kind == "fixture" else "bottom"))
        for tb, k in fields:
            v = C.parse_ft_in(tb.Text, bare="in")
            if v is None or tb.Text == C.fmt_ft_in(r[k]) or (v <= 0 and k != "bottom"):
                continue                                    # not changed (the text is rounded), or not a length
            if k == "face" and not (self.slot.key == "wc" and r["mount"] == "level"):
                r["bottom"] = round(r["bottom"] + v - r["face"], 2)
            r[k] = round(v, 2)
        self._show()

    def say(self, text, sev=None):
        self.txtStatus.Text = text
        self.txtStatus.Foreground = UT.sev_brush(self, sev) if sev else self.FindResource("KitText")

    def _finished(self, lines, sev):
        """Done: the result in the window, the buttons down to Close."""
        self.say(lines[0], sev)
        self.txtNotes.Text = u"\n".join(x for x in lines[1:] if x is not None).strip() or lines[0]
        self.btnPrepare.IsEnabled = self.btnReset.IsEnabled = False
        self.btnCancel.Content = u"Close"

    def _prepare(self, sender, args):
        self._typed(None, None)
        self.answer = "prepare"
        try:
            lines = do_prepare(self)
            self._finished(lines, SV.OK)
        except Exception:
            self._finished([u"Not prepared: {0} could not be made the standard.".format(self.sym.FamilyName),
                            traceback.format_exc()], SV.FAIL)

    def _reset(self, sender, args):
        self.answer = "reset"
        ST.put(self.resources_dir, self.slot.name, None)
        self._finished([u"{0}: the ODI family is the standard again.".format(self.slot.Label),
                        u"Restrooms already placed stay as they are; Update changes them."], SV.OK)


class PrepareFittingWindow(forms.WPFWindow):
    def __init__(self, doc, app, sym):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "prepare_fitting.xaml"))
        UT.apply(self)
        self.doc, self.app, self.sym = doc, app, sym
        self.txtFamily.Text = sym.FamilyName
        self.btnPrepare.Click += self._prepare

    def _prepare(self, sender, args):
        try:
            added = inject_fitting(self.doc, self.app, self.sym)
            self.txtStatus.Text = (u"Added: " + u", ".join(added)) if added else \
                u"The fitting already has all required tracking parameters."
            self.txtStatus.Foreground = UT.sev_brush(self, SV.OK)
        except Exception:
            self.txtStatus.Text = u"Fitting not prepared:\n" + traceback.format_exc()
            self.txtStatus.Foreground = UT.sev_brush(self, SV.FAIL)
        self.btnPrepare.IsEnabled = False
        self.btnCancel.Content = u"Close"


def do_prepare(win):
    """Prepare the family as the window has it; the result lines (the first one for the status line)."""
    doc, sym, slot = win.doc, win.sym, win.slot
    swap = bool(win.chkSwap.IsChecked) and win.chkSwap.IsEnabled
    new, added = prepare(doc, win.app, sym, slot, win.rec, win.resources_dir, win.m if win.new_connectors() else None)
    fix_pipes(doc)
    lines = [u"{0} is now the ODI standard for: {1}.".format(ST.title(ST.current()[slot.name]), slot.Label),
             u"Layouts are planned for its real size from now on, in every project."]
    if added:
        lines.append(u"Parameters added to the family: {0}.".format(u", ".join(added)))
    lines.append(u"To swap one placed item later, use Revit's Type Selector, or select it and click Prepare Family."
                 if same_kind(doc, slot, new) else
                 u"This family attaches to a face, the ODI one to the level, so Revit's Type Selector cannot swap them. "
                 u"To swap a placed item, select it and click Prepare Family.")
    if swap:
        notes = []
        n = swap_placed(doc, slot, new, win.rec, placed_items(doc, slot), notes)
        lines += [u"Swapped in placed restrooms: {0}. Pipes that meet it stay connected; for others use Reconnect "
                  u"pipes on the Check tab of ADA Restroom, which also shows whether they still pass.".format(n)] + \
            sorted(set(notes))
    return lines


def run(resources_dir):
    """Ribbon button."""
    doc, uidoc, app = HOST_APP.doc, HOST_APP.uidoc, HOST_APP.app
    ST.sync(resources_dir)
    if _offer_swap(doc, uidoc, resources_dir):
        return
    try:
        e = selected(doc, uidoc)
    except OperationCanceledException:
        return
    sym = e if isinstance(e, FamilySymbol) else e.Symbol
    if sym.Category is not None and sym.Category.Id == ElementId(BuiltInCategory.OST_PipeFitting):
        PrepareFittingWindow(doc, app, sym).ShowDialog()
        return
    why = usable(doc, sym)
    if why is not None:
        forms.alert(u"{0} cannot be prepared. {1}".format(sym.FamilyName, why))
        return
    try:
        m = measure(doc, e)
    except ValueError as ex:
        forms.alert(u"{0}".format(ex))
        return
    if not m.pts:
        forms.alert(u"{0} has no 3D geometry to measure.".format(sym.FamilyName))
        return
    PrepareWindow(doc, m, connectors(doc, sym), app, sym, resources_dir).ShowDialog()
