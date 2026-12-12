# -*- coding: utf-8 -*-
"""Focused clash check of one walk-in cooler: its own parts against the model elements around them, and its ceiling
lights against its unit coolers. Not a model-wide clash run: only what the tool placed is tested, each part against
what really overlaps it (touching faces and hosts do not count). Loaded linked models are tested too, read only.

find(r, ctx) -> [Clash]; findings(r, ctx) -> rules.Finding list with the choices to fix, show or leave each one."""
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BooleanOperationsType,
    BooleanOperationsUtils,
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    CategoryType,
    ElementId,
    ElementIntersectsElementFilter,
    ElementTransformUtils,
    ExclusionFilter,
    FilteredElementCollector,
    GeometryInstance,
    Options,
    Outline,
    RevitLinkInstance,
    Solid,
    SolidUtils,
    Transaction,
    XYZ,
)

from odishared import clearance as CL

from walkincooler import builder as B
from walkincooler import rules as R

MIN_FT3 = 0.01              # less overlap than this is two faces touching
MIN_PIPE_FT3 = 0.0005
MAX_FINDINGS = 12
LIGHT_GAP_FT = 0.25         # a ceiling light stays this clear of a unit cooler's footprint
BOX, SHELF, DEVICE, EVAP, CU, LINE = "box", "shelf", "device", "evap", "cu", "line"
GROUP_OF = {"SHELVING": SHELF, "DOOR_SHELF": SHELF, "CEIL_LIGHT": DEVICE, "DOOR_LIGHT": DEVICE, "OCC_SENSOR": DEVICE,
            "DOOR_OUTLET": DEVICE, "SWITCH": DEVICE, "THERMOMETER": DEVICE, "ALARM": DEVICE, "BUTTON": DEVICE,
            "RELIEF_PORT": DEVICE, "EMERGENCY_LIGHT": DEVICE, "EVAP": EVAP, "COND_UNIT": CU,
            "LINE": LINE}
GROUP_NAMES = {BOX: u"Box panels", SHELF: u"Shelving", DEVICE: u"Lights and devices", EVAP: u"Unit cooler",
               CU: u"Condensing unit", LINE: u"Pipes"}
SKIP_ROLES = ("CLEARANCE",)
NOT_SOLID = (BuiltInCategory.OST_Rooms, BuiltInCategory.OST_MEPSpaces, BuiltInCategory.OST_Areas,
             BuiltInCategory.OST_Mass, BuiltInCategory.OST_PipeInsulations, BuiltInCategory.OST_DuctInsulations)
# what a pipe is meant to pass through: reported once as a note, not as a clash
PASSED = (BuiltInCategory.OST_Roofs, BuiltInCategory.OST_Floors, BuiltInCategory.OST_Ceilings, BuiltInCategory.OST_Walls)
ABOVE = (BuiltInCategory.OST_DuctCurves, BuiltInCategory.OST_DuctFitting, BuiltInCategory.OST_StructuralFraming,
         BuiltInCategory.OST_Ceilings, BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_CableTray,
         BuiltInCategory.OST_Conduit, BuiltInCategory.OST_Roofs)


class Clash(object):
    def __init__(self, group, other, name, cat):
        self.group, self.other, self.name, self.cat = group, other, name, cat
        self.own = []               # ids (int) of the cooler's parts in it
        self.roles = set()
        self.volume = 0.0
        self.condensate = False
        self.link = None            # the RevitLinkInstance when `other` is in a linked model

    @property
    def key(self):
        if self.link is not None:
            return "clash:{0}:link{1}:{2}".format(self.group, B.get_id_val(self.link.Id), B.get_id_val(self.other.Id))
        return "clash:{0}:{1}".format(self.group, B.get_id_val(self.other.Id))


def _solids(el):
    out = []

    def walk(geom):
        for g in geom or ():
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                out.append(g)
    try:
        walk(el.get_Geometry(Options()))
    except Exception:
        pass
    return out


def _solids_of(el, cache):
    if cache is None:
        return _solids(el)
    k = B.get_id_val(el.Id)
    if k not in cache:
        cache[k] = _solids(el)
    return cache[k]


def _overlap(a, b, cache=None):
    """Volume two elements share, None when it cannot be worked out. `cache`: solids by element id, for one run."""
    return _volume(_solids_of(a, cache), _solids_of(b, cache))


def _cat_in(el, cats):
    c = el.Category
    return c is not None and any(B.get_id_val(c.Id) == B.get_id_val(ElementId(x)) for x in cats)


def _own(r, ctx):
    ids = list(ctx["delete_ids"]) + list(ctx.get("extra_ids") or [])
    out = []
    for i in list(ids):
        el = B.doc.GetElement(i)
        if el is None:
            continue
        role = B._parse_cooler_tag(el)[1]
        if role in SKIP_ROLES or CL.is_zone(el) or _cat_in(el, NOT_SOLID):
            continue
        out.append((el, role))
        grid = getattr(el, "CurtainGrid", None)             # the door bank's mullions and door panels are its own
        if grid is not None:
            try:
                ids += list(grid.GetMullionIds()) + list(grid.GetPanelIds())
            except Exception:
                pass
    return ids, out


def find(r, ctx):
    """([Clash] of the cooler's parts with other model elements, how many building elements its pipes pass through)."""
    doc = B.doc
    ids, own = _own(r, ctx)
    mine = List[ElementId]()
    for i in ids:
        mine.Add(i)
    partners = set(v for v in list((getattr(r.vm, "shared", None) or {}).values())
                   + list((getattr(r.vm, "serves", None) or {}).values()) if v)
    found, passed = {}, set()
    cid = ctx["cooler_id"]
    mark = u"WIC-{0}".format(cid)

    def is_mine(o):
        """A part of this unit the list does not have: a fitting Revit made at a connection, by its system."""
        if B._parse_cooler_tag(o)[0] == cid or (B.PM.get_text(o, B.PM.UNIT_ID) or u"") == mark:
            return True
        try:
            p = o.get_Parameter(BuiltInParameter.RBS_SYSTEM_NAME_PARAM)
            return p is not None and mark in (p.AsString() or u"")
        except Exception:
            return False
    # 1. everything that is not the unit's inside the box round all of the unit, screened once
    boxes = []
    for el, role in own:
        try:
            bb = el.get_BoundingBox(None)
        except Exception:
            bb = None
        if bb is not None:
            boxes.append((el, role, bb))
    if not boxes:
        return [], 0
    lo = XYZ(min(b.Min.X for _e, _r, b in boxes), min(b.Min.Y for _e, _r, b in boxes), min(b.Min.Z for _e, _r, b in boxes))
    hi = XYZ(max(b.Max.X for _e, _r, b in boxes), max(b.Max.Y for _e, _r, b in boxes), max(b.Max.Z for _e, _r, b in boxes))
    near = []
    for o in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(
            BoundingBoxIntersectsFilter(Outline(lo, hi))).WherePasses(ExclusionFilter(mine)):
        cat = o.Category
        if cat is None or cat.CategoryType != CategoryType.Model or _cat_in(o, NOT_SOLID) or CL.is_zone(o):
            continue
        if is_mine(o):
            continue
        unit = B.PM.get_text(o, B.PM.UNIT_ID) or u""
        if unit and any(p in unit or unit in p for p in partners):
            continue                                        # the unit this one shares a panel with
        try:
            ob = o.get_BoundingBox(None)
        except Exception:
            ob = None
        if ob is not None:
            near.append((o, ob.Min, ob.Max, _cat_in(o, PASSED)))
    if not near:
        return [], 0
    # 2. each part against the ones whose boxes meet its own, then solid against solid
    solids = {}
    for el, role, bb in boxes:
        a, b = bb.Min, bb.Max
        close = [n for n in near if n[1].X <= b.X and n[2].X >= a.X and n[1].Y <= b.Y and n[2].Y >= a.Y
                 and n[1].Z <= b.Z and n[2].Z >= a.Z]
        if not close:
            continue
        try:
            if not ElementIntersectsElementFilter.IsElementSupported(el):
                continue
            hits = ElementIntersectsElementFilter(el)
        except Exception:
            continue
        group = GROUP_OF.get(role, BOX)
        for o, _lo, _hi, is_passed in close:
            try:
                if not hits.PassesFilter(o):
                    continue
            except Exception:
                continue
            cat = o.Category
            if group == LINE and is_passed:
                passed.add(B.get_id_val(o.Id))
                continue
            vol = _overlap(el, o, solids)
            if vol is not None and vol < (MIN_PIPE_FT3 if group in (LINE, SHELF) else MIN_FT3):
                continue
            key = (group, B.get_id_val(o.Id))
            c = found.get(key)
            if c is None:
                c = found[key] = Clash(group, o, u"{0} ({1})".format(cat.Name, B.get_element_name(o)
                                                                     or B.get_id_val(o.Id)), cat)
            c.own.append(B.get_id_val(el.Id))
            c.roles.add(role)
            c.volume += vol or 0.0
            if group == LINE:
                try:
                    p = el.get_Parameter(BuiltInParameter.RBS_PIPING_SYSTEM_TYPE_PARAM)
                    c.condensate = c.condensate or u"condensate" in (p.AsValueString() or u"").lower()
                except Exception:
                    pass
            r.watch.add(B.get_id_val(o.Id))
    _linked(boxes, found, passed)
    return sorted(found.values(), key=lambda c: -c.volume), len(passed)


def _corners(bb):
    return [XYZ(x, y, z) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y) for z in (bb.Min.Z, bb.Max.Z)]


def _outline(pts):
    return Outline(XYZ(min(p.X for p in pts), min(p.Y for p in pts), min(p.Z for p in pts)),
                   XYZ(max(p.X for p in pts), max(p.Y for p in pts), max(p.Z for p in pts)))


def _linked(boxes, found, passed):
    """The cooler's parts against the elements of the loaded linked models (read only: a linked element is never
    changed, and only shown with the link). Each part's solids are carried into the link's coordinates."""
    doc = B.doc
    try:
        links = list(FilteredElementCollector(doc).OfClass(RevitLinkInstance))
    except Exception:
        return
    mine_solids = {}
    for li in links:
        try:
            ldoc = li.GetLinkDocument()
        except Exception:
            ldoc = None
        if ldoc is None:
            continue
        inv = li.GetTotalTransform().Inverse
        lid = B.get_id_val(li.Id)
        parts = [(el, role, _outline([inv.OfPoint(p) for p in _corners(bb)])) for el, role, bb in boxes]
        whole = _outline([p for _e, _r, o in parts for p in (o.MinimumPoint, o.MaximumPoint)])
        near = []
        for o in FilteredElementCollector(ldoc).WhereElementIsNotElementType().WherePasses(
                BoundingBoxIntersectsFilter(whole)):
            cat = o.Category
            if cat is None or cat.CategoryType != CategoryType.Model or _cat_in(o, NOT_SOLID):
                continue
            try:
                ob = o.get_BoundingBox(None)
            except Exception:
                ob = None
            if ob is not None:
                near.append((o, ob.Min, ob.Max, _cat_in(o, PASSED)))
        if not near:
            continue
        theirs = {}
        lname = u"{0}".format(B.get_element_name(li) or ldoc.Title).split(u" : ")[0]
        for el, role, ol in parts:
            a, b = ol.MinimumPoint, ol.MaximumPoint
            close = [n for n in near if n[1].X <= b.X and n[2].X >= a.X and n[1].Y <= b.Y and n[2].Y >= a.Y
                     and n[1].Z <= b.Z and n[2].Z >= a.Z]
            if not close:
                continue
            key_m = (lid, B.get_id_val(el.Id))
            if key_m not in mine_solids:
                mine_solids[key_m] = [SolidUtils.CreateTransformed(s, inv) for s in _solids(el)]
            sa = mine_solids[key_m]
            if not sa:
                continue
            group = GROUP_OF.get(role, BOX)
            for o, _lo, _hi, is_passed in close:
                oid = B.get_id_val(o.Id)
                if oid not in theirs:
                    theirs[oid] = _solids(o)
                vol = _volume(sa, theirs[oid])
                if vol is None or vol < (MIN_PIPE_FT3 if group in (LINE, SHELF) else MIN_FT3):
                    continue
                if group == LINE and is_passed:
                    passed.add((lid, oid))
                    continue
                key = (group, "link{0}:{1}".format(lid, oid))
                c = found.get(key)
                if c is None:
                    c = found[key] = Clash(group, o, u"{0} ({1}) in {2}".format(
                        o.Category.Name, B.get_element_name(o) or oid, lname), o.Category)
                    c.link = li
                c.own.append(B.get_id_val(el.Id))
                c.roles.add(role)
                c.volume += vol


def _volume(sa, sb):
    """Volume solids sa and sb share; None when nothing could be worked out."""
    if not sa or not sb:
        return None
    vol, failed = 0.0, False
    for x in sa:
        for y in sb:
            try:
                s = BooleanOperationsUtils.ExecuteBooleanOperation(x, y, BooleanOperationsType.Intersect)
                vol += s.Volume if s is not None else 0.0
            except Exception:
                failed = True
    return None if (failed and vol <= 0.0) else vol


def lights_by_evap(r):
    """[(light Found, unit cooler Found)] of ceiling lights under or within LIGHT_GAP_FT of a unit cooler."""
    out = []
    evaps = [f for f in r.found if f.role == "EVAP"]
    for lt in (f for f in r.found if f.role == "CEIL_LIGHT"):
        for e in evaps:
            q = e.rect
            if (lt.rect.u0 < q.u1 + LIGHT_GAP_FT and lt.rect.u1 > q.u0 - LIGHT_GAP_FT
                    and lt.rect.v0 < q.v1 + LIGHT_GAP_FT and lt.rect.v1 > q.v0 - LIGHT_GAP_FT):
                out.append((lt, e))
                break
    return out


def _advice(c):
    """(what to do as text, fix or None) of a clash with another model element."""
    if c.link is not None and c.group not in (SHELF, LINE):
        what = (u"Recommended: move the cooler's part by hand, or ask the owner of the linked model to move what is "
                u"in its way. A linked model is not changed from here.")
        return what, None
    other_is_mech = _cat_in(c.other, (BuiltInCategory.OST_MechanicalEquipment,))
    if c.group == SHELF:
        return (u"Recommended: take out the shelving unit that stands in it; the others stay.",
                (u"Take out that shelving", {"clash_fix": "remove_shelf", "ids": c.own}))
    if c.group == CU:
        if other_is_mech:
            return (u"Recommended: move the condensing unit to the nearest clear spot over the box.",
                    (u"Move to a clear spot", {"clash_fix": "move_cu"}))
        return u"Recommended: move the condensing unit on the roof by hand; Update keeps it there.", None
    if c.group == LINE:
        if c.condensate:
            return (u"Recommended: bring the drain down at the other end of the box, or move what is in its way.",
                    (u"Drain at the other end", {"clash_fix": "drain_other"}))
        return (u"Recommended: move the condensing unit or what is in the way; the lines are drawn again to the "
                u"unit's new place by \"Update pipes and clearances\".", None)
    if c.group == EVAP:
        return u"Recommended: move the unit cooler along its wall by hand, or move what is in its way.", None
    if c.group == DEVICE:
        return u"Recommended: move the light or device by hand; Update keeps it there.", None
    if _cat_in(c.other, ABOVE):
        return (u"Recommended: lower the box height or raise what crosses it. The box is not changed for you: its "
                u"height and place are yours to decide.", None)
    return (u"Recommended: move the box or make it smaller, or move what stands in it. The box is not changed for "
            u"you: its place is yours to decide.", None)


def findings(r, ctx):
    accepted = set(getattr(r.vm, "accepted", None) or [])
    out = []
    try:
        clashes, passed = find(r, ctx)
    except Exception as ex:
        return [R.Finding("clash_failed", R.INFO, u"Clash check did not run", u"{0}".format(ex), None)]
    for c in clashes[:MAX_FINDINGS]:
        left = c.key in accepted
        text, fix = _advice(c)
        ids = c.own[:40] + [B.get_id_val((c.link or c.other).Id)]       # a linked element: its link is shown
        show = (u"Show both", {"show": ids})
        f = R.Finding(c.key, R.INFO if left else R.WARN,
                      u"Clash: {0} with {1}{2}".format(GROUP_NAMES[c.group].lower(), c.name,
                                                      u" (left so)" if left else u""),
                      text + (u" {0} part{1} of the cooler in it.".format(len(c.own), u"" if len(c.own) == 1 else u"s")),
                      None, fix or show, None if left else (u"Leave it", {"accept": c.key}))
        f.left, f.show = left, (show if fix else None)
        out.append(f)
    if len(clashes) > MAX_FINDINGS:
        out.append(R.Finding("clash_more", R.WARN, u"{0} more clashes".format(len(clashes) - MAX_FINDINGS),
                             u"Settle the ones shown first; the rest then show here.", None))
    for lt, e in lights_by_evap(r):
        key = "clash:light:{0}".format(lt.id)
        left = key in accepted
        f = R.Finding(key, R.INFO if left else R.WARN,
                      u"Ceiling light under or beside the unit cooler" + (u" (left so)" if left else u""),
                      u"A fixture within {0:.0f} in of the unit cooler is in its air and is shaded by it. Recommended: "
                      u"slide it along its row until it is clear.".format(LIGHT_GAP_FT * 12.0), None,
                      (u"Slide the light clear", {"clash_fix": "slide_light", "ids": [lt.id, e.id]}),
                      None if left else (u"Leave it", {"accept": key}))
        f.left, f.show = left, (u"Show both", {"show": [lt.id, e.id]})
        out.append(f)
    if passed:
        out.append(R.Finding("clash_passed", R.INFO,
                             u"Pipes pass through {0} building element{1}".format(passed, u"" if passed == 1 else u"s"),
                             u"Roof, floor, ceiling or wall: a sleeve is drawn at each one with the pipes (seal it; a "
                             u"roof opening gets a pipe curb or boot). Where one is missing, use \"Update pipes and "
                             u"clearances\".", None))
    if not clashes and not out:
        out.append(R.Finding("clash_none", R.PASS, u"No clash with the elements around the cooler",
                             u"Every part the tool placed was tested against the model elements that overlap it, in this model "
                             u"and in the loaded linked models.",
                             None))
    return out


# ---------------------------------------------------------------------------------------------------------------------
# Fixes (each opens its own transaction)
# ---------------------------------------------------------------------------------------------------------------------
def slide_light(r, light_id, evap_id):
    """Move a ceiling light along its length until it is LIGHT_GAP_FT clear of the unit cooler and still in the box.
    Returns True when it was moved."""
    lt = next((f for f in r.found if f.id == light_id), None)
    ev = next((f for f in r.found if f.id == evap_id), None)
    if lt is None or ev is None:
        return False
    a, q = lt.rect, ev.rect
    along_u = (a.u1 - a.u0) >= (a.v1 - a.v0)
    lo, hi, e0, e1 = (a.u0, a.u1, q.u0, q.u1) if along_u else (a.v0, a.v1, q.v0, q.v1)
    cands = sorted([e0 - LIGHT_GAP_FT - hi, e1 + LIGHT_GAP_FT - lo], key=abs)
    plan = r.built.plan
    for d in cands:
        ends = [(a.u0 + d, a.v0), (a.u1 + d, a.v1)] if along_u else [(a.u0, a.v0 + d), (a.u1, a.v1 + d)]
        if all(plan.holds(u, v) for u, v in ends):
            with Transaction(B.doc, "Walk-In Cooler: slide light clear") as t:
                t.Start()
                ElementTransformUtils.MoveElement(B.doc, ElementId(light_id),
                                                  r.frame.vec((d, 0.0) if along_u else (0.0, d)))
                t.Commit()
            return True
    return False


def remove_shelving(ctx, ids):
    """Delete the shelving units in a clash and take them out of what the unit is built of. Returns how many."""
    n, gone = 0, {}
    with Transaction(B.doc, "Walk-In Cooler: remove shelving in a clash") as t:
        t.Start()
        for i in ids:
            el = B.doc.GetElement(ElementId(i))
            role = B._parse_cooler_tag(el)[1] if el is not None else None
            if role in ("SHELVING", "DOOR_SHELF"):
                B.doc.Delete(el.Id)
                gone[role] = gone.get(role, 0) + 1
                n += 1
        t.Commit()

    def change(d):
        built = dict(d.get("Built") or {})
        for role, k in gone.items():
            if role in built:
                built[role] = max(0, int(built[role]) - k)
        d["Built"] = built
    if n:
        B._edit_design(ctx["door_wall"], change)
    return n


def other_drain_end(ctx, vm):
    """Store the drain drop at the other end of the box; the pipes are then due. Returns the new choice's label."""
    key = vm.SelectedDrainDrop.key
    side = "out" if key.startswith("out") else "in"
    if key == "auto":
        new = "in_left"
    else:
        new = side + ("_right" if key.endswith("left") else "_left")
    B._edit_design(ctx["door_wall"], lambda d: d.__setitem__("DrainDrop", new))
    from walkincooler.viewmodel import DRAIN_DROPS
    return next(o.Label for o in DRAIN_DROPS if o.key == new)


def points_for_show(ids):
    out = List[ElementId]()
    for i in ids:
        e = ElementId(i)
        if B.doc.GetElement(e) is not None:
            out.Add(e)
    return out

