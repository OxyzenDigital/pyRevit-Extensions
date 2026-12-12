# -*- coding: utf-8 -*-
"""Auto Dimension presets kept in the project: extensible storage on Project Information, the text of
presets.dumps. (Revit.)"""

from autodim import presets as PS
from autodim import rules as R

GUID = "db70c5e9-3ee3-4822-acaa-422ea266b07c"


def _schema(make=False):
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    guid = System.Guid(GUID)
    sc = Schema.Lookup(guid)
    if sc is not None or not make:
        return sc
    sb = SchemaBuilder(guid)
    sb.SetSchemaName("ODI_AutoDimensionPresets")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def load(doc):
    """The project's presets {"presets": [...], "active": name or None}."""
    import System
    sc = _schema()
    if sc is None:
        return PS.loads(None)
    try:
        ent = doc.ProjectInformation.GetEntity(sc)
        if ent is None or not ent.IsValid():
            return PS.loads(None)
        return PS.loads(ent.Get[System.String]("Data"))
    except Exception:
        return PS.loads(None)


def save(doc, store):
    """Write the presets (inside a transaction)."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Entity
    ent = Entity(_schema(True))
    ent.Set[System.String]("Data", PS.dumps(store))
    doc.ProjectInformation.SetEntity(ent)


def save_in_transaction(doc, store, what=u"save preset"):
    from Autodesk.Revit.DB import Transaction
    t = Transaction(doc, u"ODI Auto Dimension: " + what)
    t.Start()
    try:
        save(doc, store)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise


def active(doc):
    """The active preset, or None."""
    store = load(doc)
    return PS.find(store, store.get("active")) if store.get("active") else None


def ruleset(doc, disc, values=None):
    """The discipline's rule set with the window's values (when given), else the project's active preset's."""
    rs = R.RULESETS[disc]
    if values is None:
        p = active(doc)
        values = (p or {}).get("values")
    return PS.applied(rs, values)
