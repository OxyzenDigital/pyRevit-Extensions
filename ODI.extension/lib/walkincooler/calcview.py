# -*- coding: utf-8 -*-
"""The calculation sheet (calcsheet.py) drawn in a drafting view, full size (scale 1:1), for the user to put on a sheet.

Each cooler has one view. Drawing it again replaces only what the tool drew there: the view keeps its place on a sheet,
its name, and anything the user added. The view remembers its cooler and the drawn elements in extensible storage.
(Revit / IronPython.)"""

from odishared import jsontext as json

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


def find_views(doc, cooler_id):
    """{page: (view, drawn elements)} of this cooler's calculation views (page 1 for one drawn before pages)."""
    out = {}
    for v in FilteredElementCollector(doc).OfClass(ViewDrafting):
        data = _stored(v)
        if data.get("calc") == cooler_id:
            els = _drawn(doc, v, data)
            if els:
                out.setdefault(int(data.get("page", 1)), (v, els))
    return out


def find_view(doc, cooler_id):
    """(view, drawn elements) of this cooler's first calculation page, or (None, [])."""
    return find_views(doc, cooler_id).get(1, (None, []))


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


def _new_view(doc, label, page=1):
    vft = next((t for t in FilteredElementCollector(doc).OfClass(ViewFamilyType)
                if t.ViewFamily == ViewFamily.Drafting), None)
    if vft is None:
        raise Exception("This project has no drafting view type.")
    v = ViewDrafting.Create(doc, vft.Id)
    v.ViewTemplateId = ElementId.InvalidElementId
    v.Scale = 1
    names = set(B.get_element_name(x) for x in FilteredElementCollector(doc).OfClass(ViewDrafting))
    base = name = u"Walk-In Cooler Calculations - {0}{1}".format(label, u"" if page == 1 else u" (page {0})".format(page))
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


BORDER_IN = (0.6, 0.6)          # from the title block's top-left corner to the drawing area
STRIP_IN = (3.0, 1.6)           # width and height the border and title strip take from the sheet


def _sheet_box(doc, sheet):
    """(left, top, width, height) in feet of the sheet's drawing area: inside its title block, else an 11 x 17."""
    tb = FilteredElementCollector(doc, sheet.Id).OfCategory(BuiltInCategory.OST_TitleBlocks).FirstElement() \
        if sheet is not None else None
    bb = tb.get_BoundingBox(sheet) if tb is not None else None
    if bb is None:
        x0, y1, w, h = 0.0, 11.0 * IN, 17.0 * IN, 11.0 * IN
    else:
        x0, y1, w, h = bb.Min.X, bb.Max.Y, bb.Max.X - bb.Min.X, bb.Max.Y - bb.Min.Y
    return (x0 + BORDER_IN[0] * IN, y1 - BORDER_IN[1] * IN, max(4.0 * IN, w - STRIP_IN[0] * IN),
            max(4.0 * IN, h - STRIP_IN[1] * IN))


def _new_sheet(doc, label, page, cooler_id=None):
    """A new sheet with the project's title block, numbered after the project's own mechanical sheets.
    (sheet, note)."""
    sheets = [s for s in FilteredElementCollector(doc).OfClass(ViewSheet) if not s.IsPlaceholder]
    number, how = next_number([s.SheetNumber for s in sheets])
    tb = _title_block(doc)
    sheet = ViewSheet.Create(doc, tb if tb is not None else ElementId.InvalidElementId)
    sheet.SheetNumber = number
    names = [s.Name for s in sheets]
    upper = names and sum(1 for n in names if n == n.upper()) * 2 > len(names)
    name = u"{0} - {1}{2}".format(SHEET_NAME, label, u"" if page == 1 else u" (page {0})".format(page))
    sheet.Name = name.upper() if upper else name
    doc.Regenerate()
    born = [e.UniqueId for e in FilteredElementCollector(doc, sheet.Id).WhereElementIsNotElementType()
            if e.OwnerViewId == sheet.Id]          # what the title block and template put on it
    ent = Entity(B._design_schema())                # marked as the tool's: only such a sheet is ever removed
    ent.Set[System.String]("Data", json.dumps({"calc_sheet": cooler_id or NOT_PLACED, "page": page, "born": born}))
    sheet.SetEntity(ent)
    note = u"" if tb is not None else u" The project has no title block: the sheet has none."
    return sheet, u"{0} ({1}).{2}".format(number, how, note)


def _put(doc, sheet, view):
    """The view on the sheet, its top-left corner at the drawing area's (inside the caller's transaction)."""
    left, top, _w, _h = _sheet_box(doc, sheet)
    vp = Viewport.Create(doc, sheet.Id, view.Id, XYZ(left, top, 0.0))
    doc.Regenerate()
    o = vp.GetBoxOutline()
    vp.SetBoxCenter(vp.GetBoxCenter() + XYZ(left - o.MinimumPoint.X, top - o.MaximumPoint.Y, 0.0))
    return vp


def _drop_page(doc, view, cooler_id):
    """A calculation page no longer needed: the view, and its sheet when the tool made that sheet for this cooler's
    calculation and nothing else is on it. A sheet the user made stays, even empty."""
    sheet = sheet_of(doc, view)
    doc.Delete(view.Id)
    if sheet is not None and sheet.IsValidObject and _stored(sheet).get("calc_sheet") == cooler_id and \
            _only_title_block(doc, sheet):
        doc.Delete(sheet.Id)


def _only_title_block(doc, sheet):
    """Nothing on the sheet but what it had when the tool made it (its title block, and what the title block and
    template bring): no viewport, and no schedule, text or other element added since."""
    if list(sheet.GetAllViewports()):
        return False
    born = set(_stored(sheet).get("born") or [])
    tb = B.get_id_val(ElementId(BuiltInCategory.OST_TitleBlocks))
    for e in FilteredElementCollector(doc, sheet.Id).WhereElementIsNotElementType():
        if e.OwnerViewId == sheet.Id and e.UniqueId not in born and \
                (e.Category is None or B.get_id_val(e.Category.Id) != tb):
            return False
    return True


def _drop_empty_sheets(doc, cooler_id):
    """Sheets the tool made for this cooler's calculation that now hold nothing but their title block (a page was
    moved to another sheet). A sheet without the tool's mark is never removed."""
    for sh in list(FilteredElementCollector(doc).OfClass(ViewSheet)):
        if _stored(sh).get("calc_sheet") == cooler_id and _only_title_block(doc, sh):
            doc.Delete(sh.Id)


def draw(doc, cooler_id, label, tabs, head):
    """The calculation in drafting views, one per page, each on a sheet: the tables flow down columns that fit the
    sheet's drawing area at the same text size, onto as many pages as they need. A page already on a sheet stays
    there; a new page goes on a new sheet with the project's title block. Opens its own transaction.
    (first view, True when it was drawn before, [(sheet, made, note)] per page)."""
    cooler_id = cooler_id or NOT_PLACED
    name = label if cooler_id != NOT_PLACED else label + u", not placed"
    old = find_views(doc, cooler_id)
    redrawn = 1 in old
    placed = []
    with Transaction(doc, "Walk-In Cooler: calculation view") as t:
        t.Start()
        first = old[1][0] if redrawn else None
        sheet1 = sheet_of(doc, first) if first is not None else None
        made1, note1 = False, u""
        if sheet1 is None:
            try:
                sheet1, note1 = _new_sheet(doc, name, 1, cooler_id)
                made1 = True
            except Exception as ex:
                note1 = u"Not put on a sheet: {0}.".format(ex)
        _l, _t, w, h = _sheet_box(doc, sheet1)
        pages = CS.pages(tabs, head, w / IN, h / IN)
        views = []
        for n, (texts, lines, _h) in enumerate(pages, 1):
            view, els = old.get(n, (None, []))
            if view is None:
                view = _new_view(doc, name, n)
            for e in els:
                if e.IsValidObject:
                    doc.Delete(e.Id)
            _fill(doc, view, texts, lines, cooler_id, n)
            sheet, made, note = sheet_of(doc, view), False, u""
            if sheet is None:
                try:
                    if n == 1:
                        sheet, made, note = sheet1, made1, note1
                    else:
                        sheet, note = _new_sheet(doc, name, n, cooler_id)
                        made = True
                except Exception as ex:
                    sheet, note = None, u"Not put on a sheet: {0}.".format(ex)
                if sheet is not None:
                    _put(doc, sheet, view)
            elif n == 1:
                note = note1
            placed.append((sheet, made, note))
            views.append(view)
        for n in sorted(old):
            if n > len(pages) and old[n][0].IsValidObject:
                _drop_page(doc, old[n][0], cooler_id)
        _drop_empty_sheets(doc, cooler_id)
        t.Commit()
    return views[0], redrawn, placed


def _fill(doc, view, texts, lines, cooler_id, page):
    """Draw one page in its view and remember what was drawn (inside the caller's transaction)."""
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
    ent.Set[System.String]("Data", json.dumps({"calc": cooler_id, "page": page,
                                               "drawn": [e.UniqueId for e in ids]}))
    view.SetEntity(ent)
