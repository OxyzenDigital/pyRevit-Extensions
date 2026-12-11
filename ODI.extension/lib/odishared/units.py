# -*- coding: utf-8 -*-
"""The units placed in a model (walk-in coolers, restrooms...) and the parts they are made of.

A unit is not a Revit group: it is the elements that carry its ODI Unit ID (params.stamp_unit). Units placed before that
parameter are known by what they had then: ODI Restroom ID, or a tag in Comments. Reference planes and room separation
lines cannot carry a parameter: mark() stores the ID in them; a cooler's and a restroom's planes are known by their name.

    read(doc)                     [Unit], those copied by hand listed one by one
    of(elem)                      the unit ID an element belongs to, or None
    mark(elem, unit_id, name)     make an element part of a unit (in a transaction)
    Unit.ids(parts)               Element Ids of some parts (PARTS) of it
    save_set(doc, name, ids, add) one of Revit's own selection sets (Manage > Selection)

Importing the module needs no Revit."""

import re

from odishared import params as P

# key, what the window calls it, what is in it
PARTS = [
    ("arch", u"Architecture", u"Walls, floors, ceilings, roofs, doors, columns, curtain panels, Rooms and room separation lines"),
    ("equip", u"Equipment and fixtures", u"Plumbing fixtures, mechanical and specialty equipment, accessories, shelving"),
    ("elec", u"Electrical and lighting", u"Lights, switches, outlets, panels, sensors and data devices"),
    ("systems", u"Systems", u"Pipes, ducts and conduit with their fittings, accessories, insulation and air terminals"),
    ("clear", u"Clearances", u"Clearance zones"),
    ("planes", u"Reference planes", u"The unit's reference planes: take them along when you move the whole unit"),
]
ARCH = ("Walls", "Floors", "Ceilings", "Roofs", "Doors", "Windows", "Columns", "StructuralColumns", "CurtainWallPanels",
        "CurtainWallMullions", "Rooms", "RoomSeparationLines")
ELEC = ("ElectricalFixtures", "ElectricalEquipment", "LightingFixtures", "LightingDevices", "DataDevices",
        "CommunicationDevices", "FireAlarmDevices", "SecurityDevices")
SYSTEMS = ("Pipe", "Duct", "FlexPipe", "FlexDuct", "Conduit", "CableTray")        # every category starting with these

TAGS = (("ODI_COOLER_ID=", u"WIC-"), ("ODI_RESTROOM_ID=", u"RR-"))
SCHEMA = "b1c0a7d2-5e3f-4c88-9a41-6d27e0f35b90"        # the ID stored in what cannot carry the parameter
# the records the tools store in their elements (a JSON text in a "Data" field), read here without the tools
RESTROOM_RECORD = "3d6c1f0e-8a52-4b7e-9e43-0b6d2a51c7a4"   # a restroom's planes and frame: {"id", "role", ...}
COOLER_DESIGN = "6f0c3e2a-8b1d-4c57-9a4e-2d7b5c1e9f31"      # a cooler's design; its calculation view: {"calc", "drawn"}
NAMES = {u"WIC": u"Walk-In Cooler", u"RR": u"ADA Restroom", u"CK": u"Commercial Kitchen", u"CS": u"Coffee Station"}
PLANES = ((re.compile(r"^ODI Cooler Roof Reference - (\w+)"), u"WIC-"), (re.compile(r"^ODI Cooler (\w+) - "), u"WIC-"),
          (re.compile(r"^RR (?!host)(\w+) - "), u"RR-"))


# ---------------------------------------------------------------------------
# No Revit needed
# ---------------------------------------------------------------------------
def from_comments(text):
    """Unit ID of a tag in Comments (units placed before the parameters), or None."""
    for part in (text or u"").split(u"|"):
        for key, pre in TAGS:
            if part.startswith(key) and len(part) > len(key):
                return pre + part[len(key):]
    return None


def from_plane(name):
    for rx, pre in PLANES:
        m = rx.match(name or u"")
        if m:
            return pre + m.group(1)
    return None


def default_name(uid):
    pre, _d, rest = uid.partition(u"-")
    return u"{0} {1}".format(NAMES.get(pre, u"Unit"), rest if pre in NAMES else uid)


def part_of(bic, zone=False, plane=False):
    """Part (PARTS key) of an element by its built-in category name."""
    if plane or zone:
        return "planes" if plane else "clear"
    c = (bic or "").replace("OST_", "")
    if c in ARCH:
        return "arch"
    if c in ELEC:
        return "elec"
    return "systems" if c.startswith(SYSTEMS) else "equip"


def places(boxes):
    """Boxes (x0, y0, x1, y1) of the floors that stand in different places: the copies of one unit. Floors over one
    another, or a small one inside another, are one place."""
    out = []
    for b in sorted(boxes, key=lambda b: -(b[2] - b[0]) * (b[3] - b[1])):
        x, y = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
        if not any(o[0] <= x <= o[2] and o[1] <= y <= o[3] for o in out):
            out.append(b)
    return sorted(out)


def nearest(boxes, x, y):
    def key(i):
        b = boxes[i]
        out = max(b[0] - x, 0.0, x - b[2]) ** 2 + max(b[1] - y, 0.0, y - b[3]) ** 2
        return out, (x - (b[0] + b[2]) / 2.0) ** 2 + (y - (b[1] + b[3]) / 2.0) ** 2
    return min(range(len(boxes)), key=key)


class Unit(object):
    def __init__(self, uid, name):
        self.uid, self.name = uid, name
        self.parts = dict((k, []) for k, _n, _t in PARTS)          # part -> [ElementId]

    def ids(self, parts=None):
        return [i for k, _n, _t in PARTS if parts is None or k in parts for i in self.parts[k]]


def label(units, parts):
    """Name to suggest for a selection set: 'ADA Restroom 6A320C - Architecture'."""
    what = [n for k, n, _t in PARTS if k in parts]
    who = units[0].name if len(units) == 1 else u"{0} units".format(len(units))
    txt = who if len(what) in (0, len(PARTS)) else u"{0} - {1}".format(who, u", ".join(what))
    return clean(txt)


def clean(name):
    """Without the characters Revit refuses in a name."""
    return re.sub(r"[\\:{}\[\]|;<>?`~]", u"-", name or u"").strip()


# ---------------------------------------------------------------------------
# Revit
# ---------------------------------------------------------------------------
def _val(eid):
    return eid.Value if hasattr(eid, "Value") else eid.IntegerValue


def _comments(e):
    from Autodesk.Revit.DB import BuiltInParameter
    p = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
    return p.AsString() if p is not None else None


def _schema(make=False):
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    sc = Schema.Lookup(System.Guid(SCHEMA))
    if sc is not None or not make:
        return sc
    sb = SchemaBuilder(System.Guid(SCHEMA))
    sb.SetSchemaName("ODIUnit")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Unit", System.String)
    return sb.Finish()


def _stored(e):
    import System
    sc = _schema()
    ent = e.GetEntity(sc) if sc is not None else None
    return (ent.Get[System.String]("Unit") or None) if ent is not None and ent.IsValid() else None


def record(e, guid):
    """The dict a tool stored in the element under its schema `guid` (a JSON text in "Data"), or None."""
    import json
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Schema
    try:
        sc = Schema.Lookup(System.Guid(guid))
        ent = e.GetEntity(sc) if sc is not None and e is not None else None
        if ent is None or not ent.IsValid():
            return None
        d = json.loads(ent.Get[System.String]("Data") or u"")
        return d if isinstance(d, dict) else None
    except Exception:
        return None


def mark(e, uid, name):
    """Make an element part of a unit: the parameters, or the ID stored in it when it cannot carry them."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Entity
    if e.get_Parameter(P.guid(P.UNIT_ID)) is not None:
        return P.stamp_unit(e, uid, name)
    ent = Entity(_schema(True))
    ent.Set[System.String]("Unit", uid)
    e.SetEntity(ent)
    return True


def of(e):
    """ID of the unit an element belongs to, or None."""
    from Autodesk.Revit.DB import ReferencePlane
    if isinstance(e, ReferencePlane):
        uid = _stored(e) or from_plane(e.Name)
        if uid is None:                                  # a copied restroom's planes lose their names, not their record
            rid = (record(e, RESTROOM_RECORD) or {}).get("id")
            uid = u"RR-{0}".format(rid) if rid and rid != "host" else None
        return uid
    uid = P.get_text(e, P.UNIT_ID)
    if uid:
        return uid
    rid = P.get_text(e, P.RESTROOM_ID)
    return u"RR-{0}".format(rid) if rid else from_comments(_comments(e)) or _stored(e)


def _marked(doc):
    """Every element that carries a mark of a unit."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import (BuiltInParameter, ElementFilter, ElementId, ElementParameterFilter,
                                   FilteredElementCollector, LogicalOrFilter, ParameterFilterRuleFactory as F,
                                   ReferencePlane, SharedParameterElement)
    rules = []
    for n in (P.UNIT_ID, P.RESTROOM_ID):
        sp = SharedParameterElement.Lookup(doc, P.guid(n))
        if sp is not None:
            rules.append(F.CreateHasValueParameterRule(sp.Id))
    com = ElementId(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
    for key, _pre in TAGS:
        try:
            rules.append(F.CreateContainsRule(com, key))
        except TypeError:                                # before Revit 2023
            rules.append(F.CreateContainsRule(com, key, False))
    seen = {}
    for e in FilteredElementCollector(doc).OfClass(ReferencePlane):
        seen[_val(e.Id)] = e
    if _schema() is not None:
        import System
        from Autodesk.Revit.DB.ExtensibleStorage import ExtensibleStorageFilter
        for e in FilteredElementCollector(doc).WherePasses(ExtensibleStorageFilter(System.Guid(SCHEMA))):
            seen[_val(e.Id)] = e
    # one pass over the model for every rule, not one pass each
    filters = [ElementParameterFilter(r) for r in rules]
    either = filters[0] if len(filters) == 1 else LogicalOrFilter(List[ElementFilter](filters))
    for e in FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(either):
        # a pipe's centre line shows its owner's values too: it has a subcategory, and goes with its owner
        if e.Category is not None and e.Category.Parent is None:
            seen[_val(e.Id)] = e
    return [seen[k] for k in sorted(seen)]


def _part(e):
    from Autodesk.Revit.DB import ReferencePlane
    from odishared import clearance as CL
    if isinstance(e, ReferencePlane):
        return "planes"
    return part_of(str(e.Category.BuiltInCategory), zone=CL.is_zone(e) or e.ViewSpecific)


def _at(e):
    from Autodesk.Revit.DB import ReferencePlane
    if isinstance(e, ReferencePlane):
        p = (e.BubbleEnd + e.FreeEnd) * 0.5
        return p.X, p.Y
    b = e.get_BoundingBox(None)
    return ((b.Min.X + b.Max.X) / 2.0, (b.Min.Y + b.Max.Y) / 2.0) if b is not None else None


def read(doc):
    """[Unit] of the model by name. A unit copied by hand keeps its ID until its tool updates it: every copy has its
    own floor (or Room, when the unit has no floor), and is listed as a unit of its own."""
    from Autodesk.Revit.DB import Floor
    from Autodesk.Revit.DB.Architecture import Room
    found = {}
    for e in _marked(doc):
        uid = of(e)
        if uid:
            found.setdefault(uid, []).append(e)
    out = []
    for uid, els in found.items():
        name = None
        floors, rooms = [], []
        for e in els:
            name = name or P.get_text(e, P.UNIT_NAME)
            b = e.get_BoundingBox(None) if isinstance(e, (Floor, Room)) else None
            if b is not None:
                (floors if isinstance(e, Floor) else rooms).append((b.Min.X, b.Min.Y, b.Max.X, b.Max.Y))
        name = name or default_name(uid)
        boxes = places(floors or rooms)
        n = max(len(boxes), 1)
        units = [Unit(uid, name if n == 1 else u"{0} ({1} of {2})".format(name, k + 1, n)) for k in range(n)]
        for e in els:
            p = _at(e) if n > 1 else None
            units[nearest(boxes, *p) if p else 0].parts[_part(e)].append(e.Id)
        out += [u for u in units if u.ids([k for k, _n, _t in PARTS if k != "planes"])]      # planes alone: a deleted unit
    return sorted(out, key=lambda u: u.name)


def containing(units, ids):
    """The units any of these Element Ids belong to."""
    want = set(_val(i) for i in ids)
    return [u for u in units if any(_val(i) in want for i in u.ids())]


def _idlist(ids):
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementId
    out, seen = List[ElementId](), set()
    for i in ids:
        if _val(i) not in seen:
            seen.add(_val(i))
            out.Add(i)
    return out


def select(uidoc, ids, add=False):
    """Make these the selection, or add them to it. Returns how many are selected."""
    now = [i for i in uidoc.Selection.GetElementIds()] if add else []
    ids = _idlist(now + list(ids))
    uidoc.Selection.SetElementIds(ids)
    return ids.Count


def sets(doc):
    """{name: SelectionFilterElement} of the project's selection sets."""
    from Autodesk.Revit.DB import FilteredElementCollector, SelectionFilterElement
    return dict((s.Name, s) for s in FilteredElementCollector(doc).OfClass(SelectionFilterElement))


def save_set(doc, name, ids, add=False):
    """Save a selection set; one of that name is replaced, or added to (add). Call in a transaction. Returns its
    number of elements."""
    from Autodesk.Revit.DB import FilterElement, SelectionFilterElement
    s = sets(doc).get(name)
    if s is None:
        if not FilterElement.IsNameUnique(doc, name):
            raise ValueError(u"A view filter is already called '{0}': use another name.".format(name))
        s = SelectionFilterElement.Create(doc, name)
        add = False
    ids = _idlist((list(s.GetElementIds()) if add else []) + list(ids))
    s.SetElementIds(ids)
    return ids.Count
