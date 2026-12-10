# -*- coding: utf-8 -*-
"""Manage Annotations: read a plan's level rooms and doors for numbering.plan, and write the numbers
(03_Engine.md section 17). Revit API context."""

from Autodesk.Revit.DB import (FilteredElementCollector, BuiltInCategory, BuiltInParameter, FamilyInstance,
                               ElementOnPhaseStatus, Level, Transaction, ViewType)

from autodim import numbering as NB
from autodim import revit_io as IO

PLAN_TYPES = (ViewType.FloorPlan, ViewType.CeilingPlan, ViewType.AreaPlan, ViewType.EngineeringPlan)


def applies(view):
    """Numbering works on plans with a level."""
    try:
        return view.ViewType in PLAN_TYPES and view.GenLevel is not None
    except Exception:
        return False


def _pt(e):
    loc = getattr(e, "Location", None)
    if loc is not None and hasattr(loc, "Point"):
        try:
            p = loc.Point
            return (p.X, p.Y)
        except Exception:
            pass
    bb = e.get_BoundingBox(None)
    if bb is None:
        return None
    return ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0)


def _width(doc, d):
    for src in (d, doc.GetElement(d.GetTypeId())):
        if src is None:
            continue
        for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.FAMILY_WIDTH_PARAM):
            try:
                p = src.get_Parameter(bip)
                if p is not None and p.HasValue and p.AsDouble() > 0:
                    return p.AsDouble()
            except Exception:
                pass
    bb = d.get_BoundingBox(None)
    if bb is None:
        return 0.0
    return max(bb.Max.X - bb.Min.X, bb.Max.Y - bb.Min.Y)


def _level_index(doc, level):
    """1-based place of the level among the levels with rooms, by elevation."""
    have = set()
    for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
        try:
            if r.Area > 0:
                have.add(IO.eid(r.LevelId))
        except Exception:
            pass
    lv = sorted((l for l in FilteredElementCollector(doc).OfClass(Level) if IO.eid(l.Id) in have),
                key=lambda l: l.Elevation)
    for k, l in enumerate(lv):
        if l.Id == level.Id:
            return k + 1
    return 1


def read(doc, view):
    """{"rooms": [Rm], "doors": [Dr], "base": level base number, "level": name, "phase": name, "labels": {id: text},
    "others": {mark: door id} marks of doors not on this level / not read (clash check)} or None (not a plan)."""
    if not applies(view):
        return None
    level = view.GenLevel
    ph_id = IO.view_phase_id(view)
    phase = doc.GetElement(ph_id) if ph_id is not None else None
    rooms, labels = [], {}
    for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
        try:
            if r.LevelId != level.Id or r.Area <= 0 or r.Location is None:
                continue
        except Exception:
            continue
        if not IO.room_in_phase(r, ph_id):
            continue
        bb = r.get_BoundingBox(None)
        if bb is None:
            continue
        name = r.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u""
        p = r.Location.Point
        rid = IO.eid(r.Id)
        rooms.append(NB.Rm(rid, r.Number, name, r.Area, (p.X, p.Y), (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y),
                           movable=True))       # Number varies per group copy
        labels[rid] = u"Room {0} {1}".format(r.Number or u"", name).strip()
    ids = set(r.id for r in rooms)
    doors, mine = [], set()
    for d in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).OfClass(FamilyInstance):
        st = None
        try:
            st = d.GetPhaseStatus(ph_id) if ph_id is not None else None
        except Exception:
            pass
        if st in (ElementOnPhaseStatus.Demolished, ElementOnPhaseStatus.Future, ElementOnPhaseStatus.Past):
            continue
        rs = []
        for getter in ("get_FromRoom", "get_ToRoom"):
            try:
                rr = getattr(d, getter)(phase) if phase is not None else getattr(d, getter.replace("get_", ""))
            except Exception:
                rr = None
            rs.append(IO.eid(rr.Id) if rr is not None else None)
        if not any(x in ids for x in rs):
            continue                            # no room of this level: left alone
        pt = _pt(d)
        if pt is None:
            continue
        mk = d.get_Parameter(BuiltInParameter.ALL_MODEL_MARK)
        mark = mk.AsString() if mk is not None else u""
        did = IO.eid(d.Id)
        doors.append(NB.Dr(did, mark, pt, rs, _width(doc, d), new=IO.is_new(d, view), movable=True))
        mine.add(did)
        labels[did] = u"Door " + (mark or u"(no mark)")
    others = {}
    for d in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Doors).WhereElementIsNotElementType():
        if IO.eid(d.Id) in mine:
            continue
        mk = d.get_Parameter(BuiltInParameter.ALL_MODEL_MARK)
        v = mk.AsString() if mk is not None else None
        if v:
            others[v] = IO.eid(d.Id)
    base = NB.level_base(level.Name, _level_index(doc, level))
    return {"rooms": rooms, "doors": doors, "base": base, "level": level.Name,
            "phase": phase.Name if phase is not None else u"", "labels": labels, "others": others}


def plan(data, renumber_rooms=True, existing_doors=False, base=None):
    """numbering.plan on what read gave, plus "clash": [(door id, mark)] marks another door already has."""
    res = NB.plan(data["rooms"], data["doors"], base or data["base"], renumber_rooms, existing_doors)
    res["clash"] = [(i, m) for i, m in res["doors"].items() if m in data["others"]]
    return res


def write(doc, res, name=u"ODI Manage Annotations: room and door numbers"):
    """Set the room numbers and door marks (one undo). Two passes, so numbers that swap never clash on the way.
    Returns (rooms set, doors set, [(id, why)] Revit refused)."""
    t = Transaction(doc, name)
    t.Start()
    try:
        rooms = [(doc.GetElement(IO.to_id(i)), v) for i, v in res["rooms"].items()]
        doors = [(doc.GetElement(IO.to_id(i)), v) for i, v in res["doors"].items()]
        failed = []

        def put(e, v, room):
            try:
                if room:
                    e.Number = v
                else:
                    e.get_Parameter(BuiltInParameter.ALL_MODEL_MARK).Set(v)
                return True
            except Exception as ex:
                failed.append((IO.eid(e.Id), u"{0}".format(ex)))
                return False
        rooms = [(e, v) for e, v in rooms if e is not None]
        doors = [(e, v) for e, v in doors if e is not None]
        rooms = [(e, v) for k, (e, v) in enumerate(rooms) if put(e, u"~odi{0}".format(k), True)]
        doors = [(e, v) for k, (e, v) in enumerate(doors) if put(e, u"~odi{0}".format(k), False)]
        nr = sum(1 for e, v in rooms if put(e, v, True))
        nd = sum(1 for e, v in doors if put(e, v, False))
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return nr, nd, failed
