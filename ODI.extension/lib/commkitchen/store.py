# -*- coding: utf-8 -*-
"""The design settings of a kitchen, stored with its Room (extensible storage): layout.Config as JSON. (Revit.)"""

from odishared import jsontext as json

GUID = "2f9f6a51-0d1e-4b86-a0f2-6a7c9d3e5b14"


def _schema(make=False):
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    guid = System.Guid(GUID)
    sc = Schema.Lookup(guid)
    if sc is not None or not make:
        return sc
    sb = SchemaBuilder(guid)
    sb.SetSchemaName("ODI_CommercialKitchenDesign")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def save(room, cfg, extra=None):
    """Inside a transaction."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Entity
    d = {"config": cfg.to_dict()}
    d.update(extra or {})
    ent = Entity(_schema(True))
    ent.Set[System.String]("Data", json.dumps(d))
    room.SetEntity(ent)


def load(room):
    """{'config': {...}, ...} or None."""
    import System
    sc = _schema()
    if sc is None or room is None:
        return None
    try:
        ent = room.GetEntity(sc)
        if ent is None or not ent.IsValid():
            return None
        return json.loads(ent.Get[System.String]("Data"))
    except Exception:
        return None
