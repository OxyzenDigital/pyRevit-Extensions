# -*- coding: utf-8 -*-
"""The calculation sheet (calcsheet.py) drawn in a drafting view, full size (scale 1:1), for the user to put on a sheet.

Each cooler has one view. Drawing it again replaces only what the tool drew there: the view keeps its place on a sheet,
its name, and anything the user added. The view remembers its cooler and the drawn elements in extensible storage.
(Revit / IronPython.)"""

import json

import System
from Autodesk.Revit.DB import (
    BuiltInCategory,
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
    ViewSheet,
    Viewport,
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


SHEET_NAME = u"Walk-In Cooler Calculations"
DEFAULT_PREFIX = u"M-"        # no sheets to follow: a mechanical sheet
DEFAULT_FIRST = u"601"


def sheet_of(doc, view):
    """The sheet the view is placed on, or None."""
    for vp in FilteredElementCollector(doc).OfClass(Viewport):
        if vp.ViewId == view.Id:
            return doc.GetElement(vp.SheetId)
    return None


def _split(number):
    """(prefix, digits, suffix) around the last run of digits in a sheet number, or None."""
    import re
    m = re.match(r"^(.*?)(\d+)(\D*)$", number or u"")
    return (m.group(1), m.group(2), m.group(3)) if m else None


def next_number(numbers):
    """The project's next mechanical sheet number, following how its sheets are numbered: after the highest sheet
    whose number starts with M (M-101, M1.01, M201...), else the first one in the M series shaped like the
    project's other numbers, else M-601. (number, how it was chosen)."""
    taken = set(numbers)
    parts = [(n, _split(n)) for n in numbers]
    parts = [(n, p) for n, p in parts if p]
    mech = [(n, p) for n, p in parts if p[0][:1].upper() == u"M" and not p[0][1:2].isalpha()]
    if mech:
        n, (pre, dig, suf) = max(mech, key=lambda x: (x[1][0], int(x[1][1])))
        how = u"after " + n
    elif parts:
        n, (pre, dig, suf) = max(parts, key=lambda x: len(x[1][1]))
        pre = u"M" + pre[1:] if pre[:1].isalpha() else u"M-"
        dig, suf = u"6" + u"0" * (len(dig) - 2) + u"0" if len(dig) > 1 else u"6", u""
        how = u"shaped like " + n
    else:
        pre, dig, suf, how = DEFAULT_PREFIX, u"600", u"", u"no sheets to follow"
    k = int(dig)
    while True:
        k += 1
        cand = u"{0}{1}{2}".format(pre, str(k).zfill(len(dig)), suf)
        if cand not in taken:
            return cand, how


def _title_block(doc):
    """The title block most used on the project's sheets, else the first one loaded, else None."""
    count = {}
    for tb in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_TitleBlocks).WhereElementIsNotElementType():
        k = B.get_id_val(tb.GetTypeId())
        count[k] = count.get(k, 0) + 1
    if count:
        best = max(count, key=lambda k: count[k])
        return next(t.Id for t in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_TitleBlocks)
                    .WhereElementIsElementType() if B.get_id_val(t.Id) == best)
    t = FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_TitleBlocks).WhereElementIsElementType() \
        .FirstElement()
    return t.Id if t is not None else None


def _centre(doc, sheet):
    tb = FilteredElementCollector(doc, sheet.Id).OfCategory(BuiltInCategory.OST_TitleBlocks).FirstElement()
    bb = tb.get_BoundingBox(sheet) if tb is not None else None
    if bb is None:
        return XYZ(17.0 / 24.0, 11.0 / 24.0, 0.0)          # the middle of an 11 x 17 sheet
    return XYZ(0.5 * (bb.Min.X + bb.Max.X), 0.5 * (bb.Min.Y + bb.Max.Y), 0.0)


def place_on_sheet(doc, view, label):
    """Put the calculation view on a new sheet with the project's title block, numbered after the project's own
    mechanical sheets (inside the caller's transaction). A view already on a sheet stays there.
    Returns (sheet, made, note)."""
    on = sheet_of(doc, view)
    if on is not None:
        return on, False, u""
    sheets = [s for s in FilteredElementCollector(doc).OfClass(ViewSheet) if not s.IsPlaceholder]
    number, how = next_number([s.SheetNumber for s in sheets])
    tb = _title_block(doc)
    sheet = ViewSheet.Create(doc, tb if tb is not None else ElementId.InvalidElementId)
    sheet.SheetNumber = number
    names = [s.Name for s in sheets]
    upper = names and sum(1 for n in names if n == n.upper()) * 2 > len(names)
    name = u"{0} - {1}".format(SHEET_NAME, label)
    sheet.Name = name.upper() if upper else name
    doc.Regenerate()
    Viewport.Create(doc, sheet.Id, view.Id, _centre(doc, sheet))
    note = u"" if tb is not None else u" The project has no title block: the sheet has none."
    return sheet, True, u"Numbered {0} ({1}).{2}".format(number, how, note)


def draw(doc, cooler_id, label, tabs, head):
    """(view, True when an existing view was redrawn, (sheet, made, note)). Opens its own transaction."""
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
        try:
            placed = place_on_sheet(doc, view, label)
        except Exception as ex:
            placed = (None, False, u"Not put on a sheet: {0}.".format(ex))
        t.Commit()
    return view, redrawn, placed
