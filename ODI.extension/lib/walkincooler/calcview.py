# -*- coding: utf-8 -*-
"""The calculation sheet (calcsheet.py) drawn in a drafting view, full size (scale 1:1), for the user to put on a sheet.

Each cooler has one view. Drawing it again replaces only what the tool drew there: the view keeps its place on a sheet,
its name, and anything the user added. The view remembers its cooler and the drawn elements in extensible storage.
(Revit / IronPython.)"""

import json

import System
from Autodesk.Revit.DB import (
    BuiltInParameter,
    ElementId,
    ElementTypeGroup,
    FilteredElementCollector,
    HorizontalTextAlignment,
    Line,
    TextNote,
    TextNoteOptions,
    TextNoteType,
    Transaction,
    ViewDrafting,
    ViewFamily,
    ViewFamilyType,
    XYZ,
)
from Autodesk.Revit.DB.ExtensibleStorage import Entity, Schema

from walkincooler import builder as B
from walkincooler import calcsheet as CS

NOT_PLACED = "not placed"
IN = 1.0 / 12.0


def _stored(view):
    sc = Schema.Lookup(System.Guid(B.DESIGN_SCHEMA_GUID))
    if sc is None:
        return {}
    ent = view.GetEntity(sc)
    if ent is None or not ent.IsValid():
        return {}
    try:
        return json.loads(ent.Get[System.String]("Data"))
    except Exception:
        return {}


def _drawn(doc, view, data):
    """The elements the tool drew in this view (a duplicated view carries the original's list: none are its own)."""
    els = [doc.GetElement(u) for u in data.get("drawn", [])]
    return [e for e in els if e is not None and e.OwnerViewId == view.Id]


def find_view(doc, cooler_id):
    """(view, drawn elements) of this cooler's calculation view, or (None, [])."""
    for v in FilteredElementCollector(doc).OfClass(ViewDrafting):
        data = _stored(v)
        if data.get("calc") == cooler_id:
            els = _drawn(doc, v, data)
            if els:
                return v, els
    return None, []


def _text_type(doc, size_in, bold):
    name = u"ODI Calc {0:g}\"{1}".format(size_in, u" Bold" if bold else u"")
    for t in FilteredElementCollector(doc).OfClass(TextNoteType):
        if B.get_element_name(t) == name:
            return t.Id
    base = doc.GetElement(doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType)) or \
        FilteredElementCollector(doc).OfClass(TextNoteType).FirstElement()
    t = base.Duplicate(name)
    for bip, val in ((BuiltInParameter.TEXT_FONT, "Arial"), (BuiltInParameter.TEXT_SIZE, size_in * IN),
                     (BuiltInParameter.TEXT_STYLE_BOLD, 1 if bold else 0), (BuiltInParameter.TEXT_STYLE_ITALIC, 0),
                     (BuiltInParameter.TEXT_STYLE_UNDERLINE, 0), (BuiltInParameter.TEXT_WIDTH_SCALE, 1.0),
                     (BuiltInParameter.TEXT_BACKGROUND, 1), (BuiltInParameter.TEXT_BOX_VISIBILITY, 0),
                     (BuiltInParameter.LEADER_OFFSET_SHEET, 0.0)):
        p = t.get_Parameter(bip)
        if p is not None and not p.IsReadOnly:
            p.Set(val)
    return t.Id


def _new_view(doc, label):
    vft = next((t for t in FilteredElementCollector(doc).OfClass(ViewFamilyType)
                if t.ViewFamily == ViewFamily.Drafting), None)
    if vft is None:
        raise Exception("This project has no drafting view type.")
    v = ViewDrafting.Create(doc, vft.Id)
    v.ViewTemplateId = ElementId.InvalidElementId
    v.Scale = 1
    names = set(B.get_element_name(x) for x in FilteredElementCollector(doc).OfClass(ViewDrafting))
    base = name = u"Walk-In Cooler Calculations - {0}".format(label)
    n = 2
    while name in names:
        name = u"{0} ({1})".format(base, n)
        n += 1
    v.Name = name
    return v


def draw(doc, cooler_id, label, tabs, head):
    """(view, True when an existing view was redrawn). Opens its own transaction."""
    cooler_id = cooler_id or NOT_PLACED
    texts, lines, _h = CS.layout(tabs, head)
    view, old = find_view(doc, cooler_id)
    redrawn = view is not None
    with Transaction(doc, "Walk-In Cooler: calculation view") as t:
        t.Start()
        if redrawn:
            for e in old:
                if e.IsValidObject:
                    doc.Delete(e.Id)
        else:
            view = _new_view(doc, label if cooler_id != NOT_PLACED else label + u", not placed")
        k = IN * view.Scale                 # paper inches to view feet, also when the user changed the scale
        ids = []
        for x0, y0, x1, y1 in lines:
            ids.append(doc.Create.NewDetailCurve(view, Line.CreateBound(XYZ(x0 * k, -y0 * k, 0.0),
                                                                       XYZ(x1 * k, -y1 * k, 0.0))))
        types = {}
        for s in texts:
            key = (s.size, s.bold)
            if key not in types:
                types[key] = _text_type(doc, *key)
            opts = TextNoteOptions(types[key])
            opts.HorizontalAlignment = HorizontalTextAlignment.Right if s.right else HorizontalTextAlignment.Left
            ids.append(TextNote.Create(doc, view.Id, XYZ(s.x * k, -s.y * k, 0.0), s.text, opts))
        ent = Entity(B._design_schema())
        ent.Set[System.String]("Data", json.dumps({"calc": cooler_id, "drawn": [e.UniqueId for e in ids]}))
        view.SetEntity(ent)
        t.Commit()
    return view, redrawn
