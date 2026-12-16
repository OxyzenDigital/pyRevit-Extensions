# -*- coding: utf-8 -*-
"""Which elements belong to which restroom, and how they were when the tool placed them.

A restroom is not a group: it is the elements that carry its ID.
  ODI Restroom ID   one ID per placed room             (shared parameters, odishared.params: schedule
  ODI Item Key      what it is: wc, lav, finish_wall... them, filter views by them)
  ODI Item Source   'ADA Restroom'; empty on your own elements the tool only took note of
  ODI Unit ID, ODI Unit   the same marker every ODI unit has (coolers too): what Select Unit works with
Each element also stores a record (extensible storage, not visible): where it stood in the room's frame, which way
it faced, its family and type. Comparing it with the element now tells what you moved, turned or swapped. Comments
is yours. The restroom's settings and frame are on two reference planes (the frame markers).

Earlier versions tagged the elements in Comments (still done when the parameters cannot be bound); those tags are
read, and replaced by the parameters when the restroom is updated. (Revit / IronPython.)"""

import System

from Autodesk.Revit.DB import BuiltInParameter, ElementId, ElementOnPhaseStatus, ReferencePlane
from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Entity, Schema, SchemaBuilder

from adarestroom import editmath as EM
from odishared import params as P
from odishared import units as U

SOURCE = u"ADA Restroom"
TAG_KEY = "ODI_RESTROOM_ID"          # Comments tag of restrooms placed before the parameters
SCHEMA_GUID = System.Guid(U.RESTROOM_RECORD)      # odishared.units reads it too (a copied restroom's planes)
FRAME_U, FRAME_V = "frame_u", "frame_v"
CARRY = ("tieins", "rough", "vents")          # what a rebuilt U marker takes over from the old one (the pipes' tie-ins; what was drawn)
EXTRA_CATS = ("OST_Walls", "OST_Floors", "OST_Ceilings", "OST_PipeCurves", "OST_PipeFitting", "OST_Rooms")
PARAMS = [P.RESTROOM_ID, P.ITEM_KEY, P.ITEM_SOURCE]


def ensure(doc, notes=None):
    """Bind the parameters (own transaction unless one is open). False: they could not be bound (a workshared
    model whose project standards someone else holds) - then the tags go to Comments as before."""
    try:
        P.bind_params(doc, doc.Application, PARAMS, P.item_categories(doc, EXTRA_CATS))
        P.ensure_unit_params(doc, doc.Application)
        return True
    except Exception as ex:
        if notes is not None:
            notes.append(u"The ODI Restroom ID parameter could not be added ({0}); the elements are tagged in "
                         u"Comments instead.".format(ex))
        return False


# ---------------------------------------------------------------------------
# Tags
# ---------------------------------------------------------------------------
def _comments(elem):
    try:
        p = elem.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        return p, (p.AsString() if p is not None and p.HasValue else None) or u""
    except Exception:
        return None, u""


def _parse_comments(elem):
    _p, txt = _comments(elem)
    if TAG_KEY + "=" not in txt:
        return None, None
    rid = role = None
    for part in txt.split("|"):
        if part.startswith(TAG_KEY + "="):
            rid = part.split("=", 1)[1]
        elif part.startswith("ROLE="):
            role = part.split("=", 1)[1]
    return rid, role


def stamp_unit(elem, rid):
    """The marker all ODI units share (ODI Unit ID, ODI Unit)."""
    return P.stamp_unit(elem, u"RR-{0}".format(rid), u"{0} {1}".format(SOURCE, rid))


def tag(elem, rid, role, own=False):
    """Say what an element is and which restroom it belongs to. own: it is yours, the tool did not place it."""
    if isinstance(elem, ReferencePlane):
        rec = record(elem) or {}
        rec.update(id=rid, role=role)
        set_record(elem, rec)
        return
    ok = P.set_value(elem, P.RESTROOM_ID, rid)
    ok = P.set_value(elem, P.ITEM_KEY, role) and ok
    P.set_value(elem, P.ITEM_SOURCE, u"" if own else SOURCE)
    stamp_unit(elem, rid)
    p, txt = _comments(elem)
    if ok:
        if TAG_KEY + "=" in txt and not p.IsReadOnly:            # a tag of an earlier version: give Comments back
            rest = [x for x in txt.split("|") if not x.startswith((TAG_KEY + "=", "ROLE="))]
            p.Set(u"|".join(rest))
    elif p is not None and not p.IsReadOnly:
        p.Set(u"{0}={1}|ROLE={2}".format(TAG_KEY, rid, role))


def parse_tag(elem):
    """(restroom ID, what it is), or (None, None) for an element that is not a restroom's."""
    if elem is None:
        return None, None
    if isinstance(elem, ReferencePlane):
        r = record(elem)
        if r is None:                        # an earlier version's planes are known by their name only
            n = elem.Name or u""
            return (n[3:].split(u" - ")[0], "ref") if n.startswith(u"RR ") and u" - " in n else (None, None)
        return r.get("id"), r.get("role")
    rid = P.get_text(elem, P.RESTROOM_ID)
    if rid:
        return rid, (P.get_text(elem, P.ITEM_KEY) or (record(elem) or {}).get("role"))
    return _parse_comments(elem)


# ---------------------------------------------------------------------------
# Stored data
# ---------------------------------------------------------------------------
def _schema():
    sc = Schema.Lookup(SCHEMA_GUID)
    if sc is not None:
        return sc
    sb = SchemaBuilder(SCHEMA_GUID)
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.SetSchemaName("ODIAdaRestroom")
    sb.SetDocumentation("ODI ADA Restroom settings / frame markers")
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def set_data(elem, text):
    ent = Entity(_schema())
    ent.Set[System.String]("Data", text)
    elem.SetEntity(ent)


def get_data(elem):
    sc = Schema.Lookup(SCHEMA_GUID)
    if sc is None or elem is None:
        return None
    try:
        ent = elem.GetEntity(sc)
        if ent is None or not ent.IsValid():
            return None
        return ent.Get[System.String]("Data")
    except Exception:
        return None


def record(elem):
    """The element's record as a dict, or None. (Frame markers of earlier versions hold just their name.)"""
    txt = get_data(elem)
    if txt in (FRAME_U, FRAME_V):
        rid = None
        try:
            n = elem.Name or u""
            rid = n[3:].split(u" - ")[0] if n.startswith(u"RR ") else None
        except Exception:
            pass
        return {"role": txt, "id": rid, "old": True}
    return EM.loads(txt)


def set_record(elem, rec):
    set_data(elem, EM.dumps(rec))


# ---------------------------------------------------------------------------
# Phases: what is demolished, or stands in another phase, is not part of a restroom
# ---------------------------------------------------------------------------
def phase_of(elem):
    """Id of the phase an element was made in (a Room: the phase it belongs to), or None."""
    try:
        p = elem.get_Parameter(BuiltInParameter.ROOM_PHASE)
        i = p.AsElementId() if p is not None else elem.CreatedPhaseId
        return i if i is not None and i != ElementId.InvalidElementId else None
    except Exception:
        return None


def stands(elem, phase):
    """Is the element there in this phase (not demolished, not built later)? Without a phase: yes."""
    if phase is None:
        return True
    try:
        return elem.GetPhaseStatus(phase) in (ElementOnPhaseStatus.New, ElementOnPhaseStatus.Existing,
                                              getattr(ElementOnPhaseStatus, "None"))
    except Exception:
        return True
