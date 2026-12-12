# -*- coding: utf-8 -*-
"""ODI shared parameters: one definition file, fixed GUIDs, so every tool and family uses the same parameters.

Identification (project parameters, bound to the model categories in ITEM_CATEGORIES):
    ODI Item Key     what the element is, a short key such as 'fryer', 'hand_sink', 'clearance'. A tool writes
                     it on what it places; type it on your own families to have the checks recognize them.
    ODI Item Source  the tool that placed it ('Commercial Kitchen', 'ADA Restroom', ...). Empty: placed by hand.
    ODI Item Parent  Element Id of the item it belongs with (a suppression cabinet's hood); empty for a parent.
    ODI Item Offset  where it sat from that parent when placed ("dx, dy, dz, turn" in the parent's axes), so a
                     check can bring it back beside a parent that was moved.

ODI Restroom ID      which restroom an element belongs to (ADA Restroom): one ID per placed room, on everything
                     the tool placed there - bound to walls, floors, ceilings, pipes and Rooms too.

ODI Unit ID, ODI Unit   which placed unit (a walk-in cooler, a kitchen, a restroom) an element belongs to and that
                     unit's name: on everything the tool placed for it, pipes included, so a unit that is not a
                     Revit group can still be filtered, scheduled and selected as one (unit_elements, select_unit).

Clearance zone parameters (in the 'ODI - Clearance Zone' family, see clearance.py): CLEARANCE_PARAMS.

Auto Dimension (bound by ensure_dim_params when the tool runs):
    ODI Dim Rules    on views (text): which rule set dimensions the view - Architectural, Structural,
                     Mechanical, Electrical or Plumbing. Filled in = no question asked.
    ODI Dim Clear    on Rooms (yes/no): dimension the room finish face to finish face, with CLEAR.
    ODI Dim Datum    on walls (yes/no): the wall callouts / enlarged plans dimension from.

Discipline of elements in shared categories (generic models, specialty equipment, furniture, casework, ...):
    ODI Discipline          on the element (project parameter on the shared categories): Architectural,
                            Structural, Mechanical, Electrical or Plumbing. Overrides the family.
    ODI Family Discipline   in the family, every type (written by prepfamily.mark_discipline): every placement
                            of that family lands on that discipline's plans.

The definition file is ODI_SharedParameters.txt next to this module; it is (re)written from DEFS when a
definition is missing, so it can also be loaded by hand in Revit to add these parameters to tags and schedules.
Everything here that touches Revit runs only when called; importing the module needs no Revit.
"""

import os

GROUP = "ODI"

ITEM_KEY = "ODI Item Key"
ITEM_SOURCE = "ODI Item Source"
ITEM_PARENT = "ODI Item Parent"
ITEM_OFFSET = "ODI Item Offset"
RESTROOM_ID = "ODI Restroom ID"
UNIT_ID = "ODI Unit ID"
UNIT_NAME = "ODI Unit"
FAMILY_ITEM = "ODI Family Item"          # type parameter in a family prepared as the ODI standard: what it is

CL_NAME = "ODI Clearance Name"
CL_KIND = "ODI Clearance Kind"
CL_OWNER = "ODI Clearance Owner"
CL_OWNER_KEY = "ODI Clearance Owner Key"
CL_OWNER_ID = "ODI Clearance Owner Id"
CL_CODE = "ODI Clearance Code"
CL_STATUS = "ODI Clearance Status"
CL_WIDTH = "ODI Clearance Width"
CL_DEPTH = "ODI Clearance Depth"
CL_HEIGHT = "ODI Clearance Height"
CL_ROUND = "ODI Clearance Round"
CL_AREA = "ODI Clearance Area"
CL_VOLUME = "ODI Clearance Volume"
CL_LINK = "ODI Clearance Link"

DIM_RULES = "ODI Dim Rules"
DIM_CLEAR = "ODI Dim Clear"
DIM_DATUM = "ODI Dim Datum"
DISCIPLINE = "ODI Discipline"
FAMILY_DISCIPLINE = "ODI Family Discipline"
DFU = "ODI DFU"                            # type parameter: drainage fixture units of one drain outlet
SHARED_CATEGORIES = ("OST_GenericModel", "OST_SpecialityEquipment", "OST_Furniture", "OST_Casework",
                     "OST_FoodServiceEquipment", "OST_MedicalEquipment", "OST_Columns", "OST_Entourage")

# name: (kind, GUID, description)
DEFS = {
    ITEM_KEY: ("text", "c6c98d13-bd86-427d-b78a-444ae89a864c",
               "What the element is (fryer, hand_sink, clearance...): read by the ODI checks."),
    ITEM_SOURCE: ("text", "4ea59ba2-9fa1-497e-9c79-7c11bc99e0d3",
                  "The ODI tool that placed the element. Empty when placed by hand."),
    ITEM_PARENT: ("text", "09e3517c-b279-446b-9754-292a5c505603",
                  "Element Id of the item this one belongs with (suppression cabinet -> hood)."),
    ITEM_OFFSET: ("text", "6b94abf1-cd32-43bf-a99e-6aac04b189ed",
                  "Where it sat from its parent when placed: dx, dy, dz (in), turn (deg) in the parent's axes."),
    RESTROOM_ID: ("text", "5f0e6c1b-94d7-4c2a-8a3e-7d1b2c90e4f6",
                  "The restroom the element belongs to (one ID per room placed by ADA Restroom)."),
    UNIT_ID: ("text", "7314b2a0-a72f-4e20-a3c5-d39aa33466a6",
              "The placed unit the element belongs to: one ID per walk-in cooler, kitchen or restroom."),
    UNIT_NAME: ("text", "0a82ea36-767a-471a-ba90-3a53143add6c",
                "Name of the placed unit the element belongs to."),
    FAMILY_ITEM: ("text", "c7a1d9e2-3b58-4f60-9d17-52e8b04f6ac3",
                  "What this family is for the ODI tools (wc, lav, soap...): set by Prepare Family."),
    CL_NAME: ("text", "eaadf05d-8188-40db-8e48-446808173496", "Clearance name, e.g. Work aisle 42 in."),
    CL_KIND: ("text", "008cb056-050c-4890-a668-28b44662257f",
              "Work aisle, keep clear, door swing, turning space, information..."),
    CL_OWNER: ("text", "4097f0d9-328e-492c-ab71-51a4ba483d8d", "The item the clearance belongs to."),
    CL_OWNER_KEY: ("text", "62cf3699-ea23-49a5-8a05-b9190c6419a2", "ODI Item Key of the owner."),
    CL_OWNER_ID: ("text", "e8d4dfa6-9d8f-4858-982a-63b4b6a838fa", "Element Id of the owner."),
    CL_CODE: ("text", "2b6d7082-ffbc-46e0-9396-7611fdef1920", "Code section the clearance comes from."),
    CL_STATUS: ("text", "a6f15bcf-d3ab-4850-9b67-b07e9cee6bfd", "Clear, or what is in it (last check)."),
    CL_WIDTH: ("length", "55b931c0-b8a0-4df8-b492-3cfd4493bea5", "Width (diameter when round)."),
    CL_DEPTH: ("length", "5e347934-3540-4be0-8433-641abfb8d8da", "Depth."),
    CL_HEIGHT: ("length", "87634e1c-d831-4a3d-a537-7aa4c25cc45f", "Height of the zone above its base."),
    CL_ROUND: ("yesno", "0d78a60a-190e-48c7-8b0a-2c7c9acf471e", "Round zone (diameter = width)."),
    CL_AREA: ("area", "9405c23a-2d81-4f8b-8d2a-fc4bde1ac96a", "Floor area of the zone."),
    CL_VOLUME: ("volume", "3f0c5c5e-6d0b-4c39-9a55-5c1d0f5e7b21", "Volume the zone keeps clear."),
    CL_LINK: ("text", "b7a1f2d4-18ce-4e0f-8d3b-2f6f0a9c4e68",
              "Where the zone sits from its owner (written by the ODI tools; Update Clearances reads it)."),
    DIM_RULES: ("text", "85c887ca-6832-4fec-925e-bcbd5f86383f",
                "Auto Dimension rule set for this view: Architectural, Structural, Mechanical, Electrical, Plumbing."),
    DIM_CLEAR: ("yesno", "0caa5bac-7775-4da9-a533-9b68c2bdbebc",
                "Auto Dimension: dimension this room finish face to finish face, marked CLEAR."),
    DIM_DATUM: ("yesno", "ec1cdbc9-29e1-49f5-925d-1d5c9e171cfb",
                "Auto Dimension: callouts and enlarged plans dimension from this wall."),
    DISCIPLINE: ("text", "9acad2fe-2c42-4efd-8e94-580b6bef4c10",
                 "Discipline whose plans show this element: Architectural, Structural, Mechanical, Electrical, Plumbing."),
    FAMILY_DISCIPLINE: ("text", "41157095-07b8-4986-9c65-9b58341287bd",
                        "Discipline whose plans show this family (every type). ODI Discipline on an element overrides it."),
    DFU: ("text", "cfe668fd-1f52-4429-ae6e-78c331010f0c",
          "Drainage fixture units of one drain outlet (IPC Table 709.1 / 709.2). The ODI tools size the floor sinks, "
          "drains, vents and the grease interceptor from it: set the fixture's own value here."),
}

ITEM_PARAMS = [ITEM_KEY, ITEM_SOURCE, ITEM_PARENT, ITEM_OFFSET]
UNIT_PARAMS = [UNIT_ID, UNIT_NAME]
UNIT_EXTRA = ["OST_Walls", "OST_Floors", "OST_Ceilings", "OST_Roofs", "OST_PipeCurves", "OST_PipeFitting",
              "OST_PipeInsulations", "OST_FlexPipeCurves", "OST_DuctCurves", "OST_DuctFitting", "OST_DuctAccessory",
              "OST_DuctInsulations", "OST_FlexDuctCurves", "OST_Conduit", "OST_ConduitFitting", "OST_Rooms",
              "OST_CurtainWallPanels", "OST_Columns", "OST_DataDevices", "OST_CommunicationDevices"]

CLEARANCE_PARAMS = [CL_NAME, CL_KIND, CL_OWNER, CL_OWNER_KEY, CL_OWNER_ID, CL_CODE, CL_STATUS, ITEM_SOURCE,
                    CL_WIDTH, CL_DEPTH, CL_HEIGHT, CL_ROUND, CL_AREA, CL_VOLUME, CL_LINK]

HERE = os.path.dirname(os.path.abspath(__file__))
SP_FILE = os.path.join(HERE, "ODI_SharedParameters.txt")


_GUIDS = {}


def guid(name):
    g = _GUIDS.get(name)                     # parsed once: get_text() asks for it for every element it reads
    if g is None:
        import System
        g = _GUIDS[name] = System.Guid(DEFS[name][1])
    return g


def _spec(kind):
    from Autodesk.Revit.DB import SpecTypeId
    return {"text": SpecTypeId.String.Text, "length": SpecTypeId.Length, "area": SpecTypeId.Area,
            "volume": SpecTypeId.Volume,
            "yesno": SpecTypeId.Boolean.YesNo}[kind]


def _file_path():
    """The definition file: next to this module, or in %APPDATA% when that folder is read-only."""
    for path in (SP_FILE, os.path.join(os.environ.get("APPDATA") or HERE, "pyRevit", "ODI_SharedParameters.txt")):
        try:
            if not os.path.isfile(path):
                d = os.path.dirname(path)
                if not os.path.isdir(d):
                    os.makedirs(d)
                open(path, "a").close()
            if os.access(path, os.W_OK) or os.path.isfile(path):
                return path
        except (IOError, OSError):
            continue
    raise Exception("No writable place for the ODI shared parameter file")


def with_definitions(app, names, fn):
    """Call fn({name: ExternalDefinition}) with the ODI definitions (created when missing). The user's shared
    parameter file setting is restored afterwards."""
    from Autodesk.Revit.DB import ExternalDefinitionCreationOptions
    original = app.SharedParametersFilename
    try:
        app.SharedParametersFilename = _file_path()
        dfile = app.OpenSharedParameterFile()
        if dfile is None:
            raise Exception("Could not open the ODI shared parameter file")
        grp = dfile.Groups.get_Item(GROUP)
        if grp is None:
            grp = dfile.Groups.Create(GROUP)
        out = {}
        for n in names:
            d = grp.Definitions.get_Item(n)
            if d is None:
                kind, g, desc = DEFS[n]
                opts = ExternalDefinitionCreationOptions(n, _spec(kind))
                opts.GUID = guid(n)
                opts.Description = desc
                d = grp.Definitions.Create(opts)
            out[n] = d
        return fn(out)
    finally:
        try:
            app.SharedParametersFilename = original
        except Exception:
            pass


def item_categories(doc, extra=()):
    """Model categories the identification parameters are bound to (those this Revit has)."""
    from Autodesk.Revit.DB import BuiltInCategory, Category
    names = ["OST_SpecialityEquipment", "OST_PlumbingFixtures", "OST_PlumbingEquipment", "OST_MechanicalEquipment",
             "OST_FireAlarmDevices", "OST_DuctTerminal", "OST_GenericModel", "OST_ElectricalFixtures",
             "OST_ElectricalEquipment", "OST_LightingFixtures", "OST_LightingDevices", "OST_Furniture",
             "OST_Casework", "OST_PipeAccessory", "OST_FoodServiceEquipment", "OST_FireProtection",
             "OST_Sprinklers", "OST_Doors", "OST_MedicalEquipment", "OST_SecurityDevices", "OST_DataDevices",
             "OST_CommunicationDevices"] + list(extra)
    out, seen = [], set()
    for n in names:
        bic = getattr(BuiltInCategory, n, None)
        if bic is None or n in seen:
            continue
        seen.add(n)
        try:
            c = Category.GetCategory(doc, bic)
        except Exception:
            c = None
        if c is not None and c.AllowsBoundParameters:
            out.append(c)
    return out


def ensure_item_params(doc, app):
    """Bind the ODI Item parameters (see bind_params)."""
    return bind_params(doc, app, ITEM_PARAMS, item_categories(doc))


def bind_params(doc, app, names, cats):
    """Bind ODI parameters as instance project parameters to the categories (own transaction unless one is
    open). Categories a parameter already has stay. Returns the names newly bound or extended."""
    from Autodesk.Revit.DB import GroupTypeId, Transaction
    have = {}
    it = doc.ParameterBindings.ForwardIterator()
    while it.MoveNext():
        have[it.Key.Name] = it.Current
    todo = []
    for n in names:
        b = have.get(n)
        if b is None or any(not b.Categories.Contains(c) for c in cats):
            todo.append(n)
    if not todo:
        return []

    def bind(defs):
        done = []
        for n in todo:
            cs = app.Create.NewCategorySet()
            for c in cats:
                cs.Insert(c)
            if have.get(n) is not None:
                for c in have[n].Categories:            # taking a category away would delete its values
                    cs.Insert(c)
            binding = app.Create.NewInstanceBinding(cs)
            ok = doc.ParameterBindings.Insert(defs[n], binding, GroupTypeId.IdentityData)
            if not ok:
                ok = doc.ParameterBindings.ReInsert(defs[n], binding, GroupTypeId.IdentityData)
            if ok:
                done.append(n)
        return done
    t = None
    if not doc.IsModifiable:
        t = Transaction(doc, "ODI identification parameters")
        t.Start()
    try:
        done = with_definitions(app, todo, bind)
        if t is not None:
            t.Commit()
        return done
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise


def ensure_dim_params(doc, app):
    """Bind the Auto Dimension parameters: ODI Dim Rules to views, ODI Dim Clear to Rooms, ODI Dim Datum to
    walls (see bind_params). Returns the names newly bound."""
    from Autodesk.Revit.DB import BuiltInCategory, Category
    done = []
    for name, bic in ((DIM_RULES, BuiltInCategory.OST_Views), (DIM_CLEAR, BuiltInCategory.OST_Rooms),
                      (DIM_DATUM, BuiltInCategory.OST_Walls)):
        c = Category.GetCategory(doc, bic)
        if c is not None and c.AllowsBoundParameters:
            done += bind_params(doc, app, [name], [c])
    return done


def ensure_discipline_param(doc, app):
    """Bind ODI Discipline to the shared categories (see bind_params). Returns the names newly bound."""
    from Autodesk.Revit.DB import BuiltInCategory, Category
    cats = []
    for n in SHARED_CATEGORIES:
        bic = getattr(BuiltInCategory, n, None)
        c = Category.GetCategory(doc, bic) if bic is not None else None
        if c is not None and c.AllowsBoundParameters:
            cats.append(c)
    return bind_params(doc, app, [DISCIPLINE], cats) if cats else []


def ensure_unit_params(doc, app):
    """Bind ODI Unit ID and ODI Unit to everything a tool builds a unit from (see bind_params)."""
    return bind_params(doc, app, UNIT_PARAMS, item_categories(doc, UNIT_EXTRA))


def stamp_unit(elem, unit_id, name=None):
    """Mark an element as part of a unit."""
    ok = set_value(elem, UNIT_ID, unit_id)
    if name is not None:
        set_value(elem, UNIT_NAME, name)
    return ok


def unit_elements(doc, unit_id):
    """Every element marked with this unit id (a parameter filter: quick in big models)."""
    from Autodesk.Revit.DB import (ElementParameterFilter, FilteredElementCollector, ParameterFilterRuleFactory,
                                   SharedParameterElement)
    sp = SharedParameterElement.Lookup(doc, guid(UNIT_ID))
    if sp is None or not unit_id:
        return []
    try:
        rule = ParameterFilterRuleFactory.CreateEqualsRule(sp.Id, unit_id)
    except TypeError:                                   # before Revit 2023
        rule = ParameterFilterRuleFactory.CreateEqualsRule(sp.Id, unit_id, True)
    col = FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(ElementParameterFilter(rule))
    return [e for e in col if get_text(e, UNIT_ID) == unit_id]


def select_unit(uidoc, unit_id, more=()):
    """Select the whole unit (more: ids of parts that cannot carry the parameter). Returns how many."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementId
    ids = List[ElementId]()
    for e in unit_elements(uidoc.Document, unit_id):
        ids.Add(e.Id)
    for i in more:
        if not ids.Contains(i):
            ids.Add(i)
    uidoc.Selection.SetElementIds(ids)
    return ids.Count


def get_text(elem, name):
    try:
        p = elem.get_Parameter(guid(name))
    except Exception:
        p = None
    if p is None:
        p = elem.LookupParameter(name)
    if p is None:
        return None
    try:
        return p.AsString()
    except Exception:
        return None


def set_value(elem, name, value):
    """Set an ODI parameter on an element (text, yes/no or a length in inches). False when it has none."""
    try:
        p = elem.get_Parameter(guid(name))
    except Exception:
        p = None
    if p is None:
        p = elem.LookupParameter(name)
    if p is None or p.IsReadOnly:
        return False
    kind = DEFS[name][0] if name in DEFS else "text"
    try:
        if kind == "length":
            p.Set(float(value) / 12.0)
        elif kind == "yesno":
            p.Set(1 if value else 0)
        elif kind == "area":
            p.Set(float(value) / 144.0)
        else:
            p.Set(u"" if value is None else u"{0}".format(value))
        return True
    except Exception:
        return False


def stamp(elem, key, source):
    """Write the identification parameters on an element a tool placed."""
    a = set_value(elem, ITEM_KEY, key)
    b = set_value(elem, ITEM_SOURCE, source)
    return a and b
