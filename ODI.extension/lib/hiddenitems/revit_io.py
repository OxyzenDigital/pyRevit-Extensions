# -*- coding: utf-8 -*-
"""
Revit side of Unhide Items: find what is hidden in a view and unhide it.

Everything here needs Revit API context. Functions that change the model open
their own transaction.
"""

from System.Collections.Generic import List

from pyrevit import DB

# (group key, title, main switch on View, template parameter)
_CATEGORY_GROUPS = [
    ("Model", u"Model categories", "AreModelCategoriesHidden", "VIS_GRAPHICS_MODEL"),
    ("Annotation", u"Annotation categories", "AreAnnotationCategoriesHidden",
     "VIS_GRAPHICS_ANNOTATION"),
    ("AnalyticalModel", u"Analytical categories", "AreAnalyticalModelCategoriesHidden",
     "VIS_GRAPHICS_ANALYTICAL_MODEL"),
    ("Import", u"Imported categories", "AreImportCategoriesHidden", "VIS_GRAPHICS_IMPORT"),
    ("PointCloud", u"Point clouds", "ArePointCloudsHidden", "VIS_GRAPHICS_POINT_CLOUDS"),
]
_GROUP_BY_KEY = dict((g[0], g) for g in _CATEGORY_GROUPS)
_GROUP_ORDER = dict((g[1], i) for i, g in enumerate(_CATEGORY_GROUPS))


def id_int(element_id):
    value = getattr(element_id, "Value", None)
    return int(value if value is not None else element_id.IntegerValue)


def id_list(ids):
    return List[DB.ElementId](ids)


def _name(element):
    try:
        return DB.Element.Name.GetValue(element) or u""
    except Exception:
        return getattr(element, "Name", u"") or u""


def active_view(uidoc):
    """The view the user looks at, also while the Project Browser has focus."""
    if uidoc is None:
        return None
    view = uidoc.ActiveGraphicalView or uidoc.ActiveView
    if view is None or view.IsTemplate or isinstance(view, DB.TableView):
        return None
    return view


def view_key(doc, view):
    if doc is None or view is None:
        return None
    return (doc.PathName or doc.Title, id_int(view.Id))


class _TemplateLocks(object):
    """Which visibility settings the view template takes away from the view."""

    def __init__(self, doc, view):
        self.template = None
        self._free = set()
        if view.ViewTemplateId != DB.ElementId.InvalidElementId:
            self.template = doc.GetElement(view.ViewTemplateId)
        if self.template is not None:
            self._free = set(
                id_int(i) for i in self.template.GetNonControlledTemplateParameterIds())

    def reason(self, param_name):
        bip = getattr(DB.BuiltInParameter, param_name, None)
        if self.template is None or bip is None:
            return u""
        if id_int(DB.ElementId(bip)) in self._free:
            return u""
        return u"set by view template"


def _record(kind, uid, target, path, label, detail=u"", note=u"", locked=u"",
            off_category=None):
    return {
        "key": u"{}:{}".format(kind, uid), "kind": kind, "id": target,
        "path": tuple(path), "label": label, "detail": detail, "note": note,
        "locked": locked, "off_category": off_category,
    }


def _category_group(category):
    top = category.Parent or category
    top_id = id_int(top.Id)
    if top_id == id_int(DB.ElementId(DB.BuiltInCategory.OST_PointClouds)):
        return "PointCloud"
    if top_id > 0:
        return "Import"
    return str(top.CategoryType)


def _scan_categories(doc, view, locks):
    """Hidden categories of a view.

    Returns (records, hidden category ids, groups whose main switch is off).
    """
    hidden = set()
    off_groups = set()
    records = []
    # a view cannot change categories its template controls, so the template
    # is also asked whether a category can be hidden at all
    judges = [view]
    if locks.template is not None:
        judges.append(locks.template)

    def is_hidden(category):
        try:
            return (view.GetCategoryHidden(category.Id)
                    and any([v.CanCategoryBeHidden(category.Id) for v in judges])
                    and getattr(category, "IsVisibleInUI", True))
        except Exception:
            return False

    for key, title, switch, param in _CATEGORY_GROUPS:
        if getattr(view, switch, False):
            off_groups.add(key)
            records.append(_record(
                "switch", switch, switch, (title,), u"Show {} in this view".format(title.lower()),
                detail=u"main switch", locked=locks.reason(param)))

    for category in doc.Settings.Categories:
        key = _category_group(category)
        group = _GROUP_BY_KEY.get(key)
        if group is None:
            continue
        top_hidden = is_hidden(category)
        members = [(category, category.Name, False)] if top_hidden else []
        for sub in category.SubCategories:
            if is_hidden(sub):
                members.append((sub, u"{} : {}".format(category.Name, sub.Name), True))
        for member, label, is_sub in members:
            hidden.add(id_int(member.Id))
            note = u""
            if key in off_groups:
                note = u"main switch is off"
            elif is_sub and top_hidden:
                note = u"parent category is off"
            records.append(_record(
                "category", id_int(member.Id), member.Id, (group[1],), label,
                detail=u"subcategory" if is_sub else u"", note=note,
                locked=locks.reason(group[3])))

    records.sort(key=lambda r: (_GROUP_ORDER[r["path"][0]], r["kind"] != "switch",
                                r["label"].lower()))
    return records, hidden, off_groups


def _scan_filters(doc, view, locks):
    if not view.AreGraphicsOverridesAllowed():
        return []
    locked = locks.reason("VIS_GRAPHICS_FILTERS")
    records = []
    for fid in view.GetFilters():
        if view.GetFilterVisibility(fid):
            continue
        if hasattr(view, "GetIsFilterEnabled") and not view.GetIsFilterEnabled(fid):
            continue
        records.append(_record(
            "filter", id_int(fid), fid, (u"View filters",), _name(doc.GetElement(fid)),
            locked=locked))
    return records


def _scan_worksets(doc, view, locks):
    """Returns (records, ids of the worksets that do not show in the view)."""
    records = []
    hidden = set()
    if not doc.IsWorkshared:
        return records, hidden
    locked = locks.reason("VIS_GRAPHICS_WORKSETS")
    defaults = DB.WorksetDefaultVisibilitySettings.GetWorksetDefaultVisibilitySettings(doc)
    for workset in DB.FilteredWorksetCollector(doc).OfKind(DB.WorksetKind.UserWorkset):
        state = view.GetWorksetVisibility(workset.Id)
        by_default = (state == DB.WorksetVisibility.UseGlobalSetting
                      and not defaults.IsWorksetVisible(workset.Id))
        if state != DB.WorksetVisibility.Hidden and not by_default:
            continue
        number = workset.Id.IntegerValue
        hidden.add(number)
        records.append(_record(
            "workset", number, workset.Id, (u"Worksets",), workset.Name,
            detail=u"off by default in all views" if by_default else u"hidden in this view",
            note=u"" if workset.IsOpen else u"workset is closed", locked=locked))
    return records, hidden


def _describe_element(doc, element, types, levels):
    """(type, label, detail) texts of an element row; caches type and level names."""
    none = DB.ElementId.InvalidElementId
    tid = element.GetTypeId()
    if tid not in types:
        etype = doc.GetElement(tid) if tid != none else None
        name = u""
        if etype is not None:
            family = getattr(etype, "FamilyName", u"") or u""
            name = u" : ".join([t for t in (family, _name(etype)) if t])
        types[tid] = name

    label = u""
    if isinstance(element, DB.TextNote):
        label = u" ".join((element.Text or u"").split())[:60]
    label = label or _name(element) or element.GetType().Name

    detail = []
    mark = element.get_Parameter(DB.BuiltInParameter.ALL_MODEL_MARK)
    if mark is not None and mark.AsString():
        detail.append(u"Mark " + mark.AsString())
    level_id = element.LevelId
    if level_id is not None and level_id != none:
        if level_id not in levels:
            levels[level_id] = _name(doc.GetElement(level_id))
        detail.append(levels[level_id])
    detail.append(u"ID {}".format(id_int(element.Id)))
    return types[tid] or element.GetType().Name, label, u"  |  ".join(detail)


def _hideable_elements(doc, view):
    """The elements that can be hidden by element in the view.

    Most elements of a model (styles, parameters, assets, sketches) have no
    category, and annotations of other views never show here. Revit drops both
    far faster than a Python loop. The one thing without a category that a user
    can hide is the crop region, which depends on the view.
    """
    none = DB.ElementId.InvalidElementId
    owned = DB.LogicalOrFilter(DB.ElementOwnerViewFilter(none), DB.ElementOwnerViewFilter(view.Id))
    collector = (DB.FilteredElementCollector(doc).WhereElementIsNotElementType()
                 .WherePasses(DB.ElementCategoryFilter(none, True)).WherePasses(owned))
    for element in collector:
        yield element
    for eid in view.GetDependentElements(None):
        element = doc.GetElement(eid)
        if element is not None and element.Category is None:
            yield element


def _scan_elements(doc, view, hidden_categories, off_groups, hidden_worksets):
    records = []
    types = {}
    levels = {}
    for element in _hideable_elements(doc, view):
        try:
            if not element.IsHidden(view):
                continue
        except Exception:
            continue
        type_name, label, detail = _describe_element(doc, element, types, levels)
        category = element.Category
        notes = []
        off_category = None
        if category is not None and (id_int(category.Id) in hidden_categories
                                     or _category_group(category) in off_groups):
            notes.append(u"category is off")
            off_category = category.Id
        if hidden_worksets and element.WorksetId.IntegerValue in hidden_worksets:
            notes.append(u"workset is hidden")
        records.append(_record(
            "element", id_int(element.Id), element.Id,
            (category.Name if category is not None else u"No category", type_name),
            label, detail, note=u", ".join(notes), off_category=off_category))
    records.sort(key=lambda r: (r["path"][0].lower(), r["path"][1].lower(),
                                r["label"].lower(), id_int(r["id"])))
    return records


def scan_view(doc, view):
    """Everything permanently hidden in the view, for HiddenItemsViewModel.load()."""
    scan = {
        "records": [], "view_name": u"No graphical view", "has_view": False,
        "banner": u"", "temp_active": False, "reveal_on": False, "can_reveal": False,
        "key": None,
    }
    if doc is None or view is None:
        return scan
    locks = _TemplateLocks(doc, view)
    categories, hidden_categories, off_groups = _scan_categories(doc, view, locks)
    worksets, hidden_worksets = _scan_worksets(doc, view, locks)
    records = _scan_elements(doc, view, hidden_categories, off_groups, hidden_worksets)
    records += categories + _scan_filters(doc, view, locks) + worksets

    if any([r["locked"] for r in records]):
        scan["banner"] = (
            u'View template "{}" controls the dimmed rows under Categories and Filters & worksets. '
            u"Elements can still be unhidden here.").format(_name(locks.template))
    scan.update({
        "records": records,
        "view_name": _name(view),
        "has_view": True,
        "key": view_key(doc, view),
    })
    scan.update(view_modes(view))
    return scan


def view_modes(view):
    """The temporary modes of the view, as keys of a scan."""
    modes = DB.TemporaryViewMode
    return {
        "temp_active": view.IsInTemporaryViewMode(modes.TemporaryHideIsolate),
        "reveal_on": view.IsInTemporaryViewMode(modes.RevealHiddenElements),
        "can_reveal": view.CanUseTemporaryVisibilityModes(),
    }


def still_hidden(doc, view, records):
    """The element records that are hidden in the view now."""
    result = []
    for rec in records:
        element = doc.GetElement(rec["id"])
        if element is not None and element.IsHidden(view):
            result.append(rec)
    return result


def _transact(doc, name, action):
    """Run action in a transaction; raises, with nothing changed, when it fails."""
    transaction = DB.Transaction(doc, name)
    transaction.Start()
    try:
        result = action()
    except Exception:
        transaction.RollBack()
        raise
    if transaction.Commit() != DB.TransactionStatus.Committed:
        raise Exception("Revit did not accept the change.")
    return result


def _unhide_elements(doc, view, records):
    """Returns the records Revit refused."""
    alive = [r for r in records if doc.GetElement(r["id"]) is not None]
    if not alive:
        return []
    try:
        view.UnhideElements(id_list([r["id"] for r in alive]))
        return []
    except Exception:
        # one bad element rejects the whole batch
        failed = []
        for rec in alive:
            try:
                view.UnhideElements(id_list([rec["id"]]))
            except Exception:
                failed.append(rec)
        return failed


def _show_category(doc, view, category_id):
    """Turn on a category, its parent and the main switch above them."""
    category = DB.Category.GetCategory(doc, category_id)
    if category is None:
        return
    group = _GROUP_BY_KEY.get(_category_group(category))
    if group is not None and getattr(view, group[2], False):
        setattr(view, group[2], False)
    for item in (category.Parent, category):
        if item is not None and view.GetCategoryHidden(item.Id):
            view.SetCategoryHidden(item.Id, False)


def unhide_records(doc, view, records, with_categories=False):
    """Unhide records in one undo step.

    with_categories also turns on the hidden categories of the given elements.
    Returns (done records, failed records).
    """
    def action():
        elements = [r for r in records if r["kind"] == "element"]
        failed = _unhide_elements(doc, view, elements)
        for rec in records:
            try:
                if rec["kind"] == "category":
                    view.SetCategoryHidden(rec["id"], False)
                elif rec["kind"] == "switch":
                    setattr(view, rec["id"], False)
                elif rec["kind"] == "filter":
                    view.SetFilterVisibility(rec["id"], True)
                elif rec["kind"] == "workset":
                    view.SetWorksetVisibility(rec["id"], DB.WorksetVisibility.Visible)
            except Exception:
                failed.append(rec)
        if with_categories:
            wanted = dict((id_int(r["off_category"]), r["off_category"])
                          for r in elements if r["off_category"] is not None)
            for category_id in wanted.values():
                try:
                    _show_category(doc, view, category_id)
                except Exception:
                    # controlled by the template; the caller reports elements
                    # that are still covered by a hidden category
                    pass
        return failed

    failed = _transact(doc, "Unhide Items", action)
    bad = set(r["key"] for r in failed)
    return [r for r in records if r["key"] not in bad], failed


def still_covered(doc, view, records):
    """How many of the unhidden elements have a category that is still off."""
    count = 0
    for rec in records:
        if rec["off_category"] is None:
            continue
        category = DB.Category.GetCategory(doc, rec["off_category"])
        group = _GROUP_BY_KEY.get(_category_group(category)) if category else None
        if category is not None and (view.GetCategoryHidden(category.Id)
                                     or (group and getattr(view, group[2], False))):
            count += 1
    return count


def set_reveal(doc, view, on):
    mode = DB.TemporaryViewMode.RevealHiddenElements
    if bool(view.IsInTemporaryViewMode(mode)) == bool(on):
        return
    if on:
        _transact(doc, "Reveal Hidden Elements", view.EnableRevealHiddenMode)
    else:
        _transact(doc, "Stop Revealing Hidden Elements",
                  lambda: view.DisableTemporaryViewMode(mode))


def reset_temporary_hide(doc, view):
    _transact(doc, "Reset Temporary Hide/Isolate",
              lambda: view.DisableTemporaryViewMode(DB.TemporaryViewMode.TemporaryHideIsolate))


def select(uidoc, ids):
    doc = uidoc.Document
    uidoc.Selection.SetElementIds(id_list([i for i in ids if doc.GetElement(i) is not None]))


def zoom_to(uidoc, view, ids):
    """Zoom the open view to elements, hidden ones included.

    UIDocument.ShowElements is no use here: for elements hidden in the view it
    offers to search other views. Returns False when nothing has an extent.
    """
    ui_view = None
    for candidate in uidoc.GetOpenUIViews():
        if candidate.ViewId == view.Id:
            ui_view = candidate
    if ui_view is None:
        return False
    right, up, toward = view.RightDirection, view.UpDirection, view.ViewDirection
    xs, ys, zs = [], [], []
    for eid in ids:
        element = uidoc.Document.GetElement(eid)
        if element is None:
            continue
        box = element.get_BoundingBox(view) or element.get_BoundingBox(None)
        if box is None:
            continue
        for x in (box.Min.X, box.Max.X):
            for y in (box.Min.Y, box.Max.Y):
                for z in (box.Min.Z, box.Max.Z):
                    point = box.Transform.OfPoint(DB.XYZ(x, y, z))
                    xs.append(point.DotProduct(right))
                    ys.append(point.DotProduct(up))
                    zs.append(point.DotProduct(toward))
    if not xs:
        return False
    # room around the element: half its size, at least a quarter inch on paper
    pad = max(max(xs) - min(xs), max(ys) - min(ys)) * 0.5 + max(view.Scale, 1) / 48.0

    def corner(a, b):
        return right.Multiply(a).Add(up.Multiply(b)).Add(toward.Multiply(zs[0]))

    ui_view.ZoomAndCenterRectangle(
        corner(min(xs) - pad, min(ys) - pad), corner(max(xs) + pad, max(ys) + pad))
    return True
