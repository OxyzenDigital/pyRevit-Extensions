# -*- coding: utf-8 -*-
"""
Revit API Read/Write Boundary for Quantify & Measure.

IronPython 2.7 + CPython 3 compatible.
Zero WPF imports; all Revit DB/UI/System imports are guarded so CPython unit
tests can import this module cleanly outside Revit.
"""

import hashlib

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    import System
    from System.Collections.Generic import List as DotNetList
    _HAS_SYSTEM = True
except ImportError:
    System = None
    DotNetList = None
    _HAS_SYSTEM = False

try:
    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        ElementId,
        BuiltInParameter,
        StorageType,
        Transaction,
        OverrideGraphicSettings,
        Color,
        FillPatternElement,
        TemporaryViewMode,
        ParameterFilterElement,
        UnitUtils,
        LabelUtils,
    )
    _HAS_REVIT = True
except ImportError:
    FilteredElementCollector = None
    ElementId = None
    BuiltInParameter = None
    StorageType = None
    Transaction = None
    OverrideGraphicSettings = None
    Color = None
    FillPatternElement = None
    TemporaryViewMode = None
    ParameterFilterElement = None
    UnitUtils = None
    LabelUtils = None
    _HAS_REVIT = False

try:
    from Autodesk.Revit.UI import UIThemeManager, UITheme
    _HAS_THEME = True
except ImportError:
    UIThemeManager = None
    UITheme = None
    _HAS_THEME = False


MEASURABLE_NAMES = set([
    "Area",
    "Volume",
    "Length",
    "Perimeter",
    "Width",
    "Thickness",
    "Height",
    "Diameter",
    "Cut Length",
])

METRIC_PARAM_HINTS = {
    "Area": "area_sf",
    "Length": "length_ft",
    "Cut Length": "length_ft",
    "Perimeter": "perimeter_ft",
    "Volume": "volume_cf",
}

_MEASURABLE_NAMES_LOWER = set([n.lower() for n in MEASURABLE_NAMES])
_METRIC_HINTS_LOWER = dict([(k.lower(), v) for k, v in METRIC_PARAM_HINTS.items()])


def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def element_id_int(eid):
    """Safely convert a Revit ElementId (2024+ Value or <=2023 IntegerValue) or int to int."""
    if eid is None:
        return -1
    if ElementId is not None and eid == ElementId.InvalidElementId:
        return -1
    if isinstance(eid, int):
        return eid
    if hasattr(eid, "Value"):
        return int(eid.Value)
    if hasattr(eid, "IntegerValue"):
        return int(eid.IntegerValue)
    try:
        return int(eid)
    except Exception:
        return -1


def make_element_id(int_val):
    """Create a Revit ElementId across Revit 2020-2026+."""
    if ElementId is None:
        return int(int_val) if int_val is not None else -1
    if int_val is None:
        return ElementId.InvalidElementId
    try:
        iv = int(int_val)
    except Exception:
        return ElementId.InvalidElementId
    if iv < 0:
        return ElementId.InvalidElementId
    try:
        if System is not None and hasattr(ElementId, "Value"):
            return ElementId(System.Int64(iv))
    except Exception:
        pass
    return ElementId(iv)


def _to_element_id_list(ids_int):
    """Convert iterable of int IDs to System.Collections.Generic.List[ElementId] (or Python list)."""
    items = []
    seen = set()
    for raw_id in (ids_int or []):
        iv = element_id_int(raw_id)
        if iv < 0 or iv in seen:
            continue
        seen.add(iv)
        eid = make_element_id(iv)
        if ElementId is None or eid != ElementId.InvalidElementId:
            items.append(eid)

    if DotNetList is not None and ElementId is not None:
        net_list = DotNetList[ElementId]()
        for eid in items:
            net_list.Add(eid)
        return net_list
    return items


def _normalize_filter_id(fid):
    if ElementId is not None and isinstance(fid, ElementId):
        return fid
    return make_element_id(fid)


def _refresh_views(uidoc, update_all=False):
    if uidoc is None:
        return
    try:
        uidoc.RefreshActiveView()
    except Exception:
        pass
    if update_all:
        try:
            uidoc.UpdateAllOpenViews()
        except Exception:
            pass


def is_dark_theme():
    """Check if Revit is currently using Dark Theme; returns False outside Revit."""
    if _HAS_THEME and UIThemeManager is not None and UITheme is not None:
        try:
            return UIThemeManager.CurrentTheme == UITheme.Dark
        except Exception:
            pass
    return False


def compute_doc_key(doc_title, doc_path):
    """Compute a 12-char MD5 key from doc_path or doc_title or 'Untitled'."""
    seed = _to_str(doc_path or doc_title or u"Untitled")
    try:
        raw_bytes = seed.encode("utf-8")
    except Exception:
        raw_bytes = str(seed).encode("ascii", "ignore")
    return hashlib.md5(raw_bytes).hexdigest()[:12]


def get_display_val_and_label(param, doc):
    """Convert a Double parameter to Project Units and extract its unit label."""
    if param is None:
        return 0.0, u""
    internal_val = float(param.AsDouble())
    val = internal_val
    label = u""

    try:
        if doc is not None and UnitUtils is not None and LabelUtils is not None:
            spec_id = None
            if hasattr(param.Definition, "GetDataType"):
                spec_id = param.Definition.GetDataType()

            if spec_id and UnitUtils.IsMeasurableSpec(spec_id):
                units = doc.GetUnits()
                format_opts = units.GetFormatOptions(spec_id)
                unit_id = format_opts.GetUnitTypeId()
                val = float(UnitUtils.ConvertFromInternalUnits(internal_val, unit_id))

                symbol_id = format_opts.GetSymbolTypeId()
                if not symbol_id.Empty():
                    label = _to_str(LabelUtils.GetLabelForSymbol(symbol_id))
                else:
                    u_label = _to_str(LabelUtils.GetLabelForUnit(unit_id))
                    if "Feet" in u_label:
                        label = u"ft"
                    elif "Meters" in u_label:
                        label = u"m"
                    elif "Inches" in u_label:
                        label = u"in"
                    elif "Millimeters" in u_label:
                        label = u"mm"
                    elif "Square Feet" in u_label:
                        label = u"SF"
                    elif "Square Meters" in u_label:
                        label = u"m\u00b2"
                    elif "Cubic Feet" in u_label:
                        label = u"CF"
                    elif "Cubic Meters" in u_label:
                        label = u"m\u00b3"
                    elif "Cubic Yards" in u_label:
                        label = u"CY"
    except Exception:
        try:
            val_str = param.AsValueString()
            if val_str:
                parts = _to_str(val_str).strip().split(u" ")
                if len(parts) > 1:
                    candidate = parts[-1]
                    if any(c.isalpha() for c in candidate) or any(
                        s in candidate for s in [u"\u00b0", u"\u00b3", u"\u00b2"]
                    ):
                        label = candidate
        except Exception:
            pass

    return val, _to_str(label)


def get_element_level_name(doc, element):
    """Resolve an element's Level name via LevelId and common level BuiltInParameters."""
    if doc is None or element is None:
        return u"-"

    try:
        lid = getattr(element, "LevelId", None)
        if element_id_int(lid) >= 0:
            lvl = doc.GetElement(lid)
            if lvl is not None and getattr(lvl, "Name", None):
                return _to_str(lvl.Name)
    except Exception:
        pass

    if BuiltInParameter is not None:
        bips = (
            BuiltInParameter.LEVEL_PARAM,
            BuiltInParameter.FAMILY_LEVEL_PARAM,
            BuiltInParameter.WALL_BASE_CONSTRAINT,
            BuiltInParameter.SCHEDULE_LEVEL_PARAM,
        )
        for bip in bips:
            try:
                param = element.get_Parameter(bip)
                if param is None or not param.HasValue:
                    continue
                if StorageType is not None and param.StorageType == StorageType.ElementId:
                    eid = param.AsElementId()
                    if element_id_int(eid) >= 0:
                        lvl = doc.GetElement(eid)
                        if lvl is not None and getattr(lvl, "Name", None):
                            return _to_str(lvl.Name)
                else:
                    s_val = _to_str(param.AsValueString() or param.AsString()).strip()
                    if s_val and s_val != u"-":
                        return s_val
            except Exception:
                pass

    return u"-"


def _color_to_rgb(c):
    if c is None:
        return None
    if isinstance(c, tuple) and len(c) == 3:
        return (int(c[0]), int(c[1]), int(c[2]))
    try:
        if getattr(c, "IsValid", False):
            return (int(c.Red), int(c.Green), int(c.Blue))
    except Exception:
        pass
    return None


def get_color_from_ogs(ogs):
    """Extract highest-priority RGB tuple (r, g, b) from OverrideGraphicSettings, or None."""
    if ogs is None:
        return None

    props = (
        "SurfaceBackgroundPatternColor",
        "CutBackgroundPatternColor",
        "SurfaceForegroundPatternColor",
        "CutForegroundPatternColor",
        "ProjectionFillColor",
        "CutFillColor",
    )
    for prop in props:
        try:
            if hasattr(ogs, prop):
                rgb = _color_to_rgb(getattr(ogs, prop))
                if rgb is not None:
                    return rgb
        except Exception:
            pass
    return None


def get_element_color_rgb(element, active_view, filter_data, cat_color_cache):
    """Resolve Element > Filter > Category color override as (r, g, b) tuple or None."""
    if element is None or active_view is None:
        return None

    rgb = None
    try:
        ogs = active_view.GetElementOverrides(element.Id)
        rgb = get_color_from_ogs(ogs)
    except Exception:
        rgb = None

    if rgb is None and filter_data:
        for f_filter, f_color in filter_data:
            try:
                if f_filter is not None and f_filter.PassesFilter(element):
                    rgb = _color_to_rgb(f_color)
                    if rgb is not None:
                        break
            except Exception:
                pass

    if rgb is None:
        cat = getattr(element, "Category", None)
        if cat is not None:
            cid_val = element_id_int(getattr(cat, "Id", None))
            if cid_val in cat_color_cache:
                rgb = cat_color_cache[cid_val]
            else:
                try:
                    ogs_cat = active_view.GetCategoryOverrides(cat.Id)
                    rgb = get_color_from_ogs(ogs_cat)
                except Exception:
                    rgb = None
                cat_color_cache[cid_val] = rgb

    return rgb


def _get_element_family_name(element, fallback_category_name):
    if BuiltInParameter is not None:
        try:
            param = element.get_Parameter(BuiltInParameter.ELEM_FAMILY_PARAM)
            if param is not None and param.HasValue:
                fam = _to_str(param.AsValueString() or param.AsString()).strip()
                if fam:
                    return fam
        except Exception:
            pass
    return fallback_category_name


def _extract_element_record(doc, el, active_view, filter_data, cat_color_cache):
    eid_int = element_id_int(getattr(el, "Id", None))
    try:
        name = _to_str(getattr(el, "Name", u"")) or u"Unnamed Element"
    except Exception:
        name = u"Unnamed Element"

    cat = getattr(el, "Category", None)
    if cat is not None and getattr(cat, "Name", None):
        category_name = _to_str(cat.Name)
    else:
        category_name = u"Uncategorized"

    family_name = _get_element_family_name(el, category_name)
    level_name = get_element_level_name(doc, el)

    color_rgb = None
    if active_view is not None:
        try:
            color_rgb = get_element_color_rgb(el, active_view, filter_data, cat_color_cache)
        except Exception:
            color_rgb = None

    measurements = {}
    raw_metrics = {
        "area_sf": 0.0,
        "length_ft": 0.0,
        "perimeter_ft": 0.0,
        "volume_cf": 0.0,
    }

    try:
        params = getattr(el, "Parameters", None) or []
    except Exception:
        params = []

    for p in params:
        try:
            if StorageType is not None and p.StorageType != StorageType.Double:
                continue
            if not p.HasValue:
                continue
            p_name = _to_str(p.Definition.Name)
            p_lower = p_name.lower()
            if p_lower not in _MEASURABLE_NAMES_LOWER:
                continue

            internal_val = float(p.AsDouble())
            if p_lower in _METRIC_HINTS_LOWER:
                metric_key = _METRIC_HINTS_LOWER[p_lower]
                if p_name == u"Length" or raw_metrics[metric_key] == 0.0:
                    if abs(internal_val) >= 0.0001:
                        raw_metrics[metric_key] = internal_val

            display_val, unit_label = get_display_val_and_label(p, doc)
            if abs(display_val) >= 0.0001:
                measurements[p_name] = {
                    "value": float(display_val),
                    "unit": _to_str(unit_label),
                }
        except Exception:
            pass

    if BuiltInParameter is not None:
        if raw_metrics["area_sf"] == 0.0:
            try:
                p_area = el.get_Parameter(BuiltInParameter.HOST_AREA_COMPUTED)
                if p_area is not None and p_area.HasValue:
                    raw_metrics["area_sf"] = float(p_area.AsDouble())
            except Exception:
                pass
        if raw_metrics["length_ft"] == 0.0:
            try:
                p_len = el.get_Parameter(BuiltInParameter.CURVE_ELEM_LENGTH)
                if p_len is not None and p_len.HasValue:
                    raw_metrics["length_ft"] = float(p_len.AsDouble())
            except Exception:
                pass

    return {
        "id": eid_int,
        "name": name,
        "family_name": family_name,
        "category_name": category_name,
        "level_name": level_name,
        "color_rgb": color_rgb,
        "measurements": measurements,
        "raw_metrics": raw_metrics,
    }


def harvest_elements(doc, uidoc, mode="selection", element_ids_int=None):
    """Read-only collector returning element metadata, colors, and measurable quantities."""
    if doc is None:
        return {
            "doc_title": u"",
            "doc_key": "",
            "view_name": u"",
            "view_id_int": -1,
            "source_mode": mode,
            "selected_ids_int": [],
            "elements": [],
        }

    doc_title = _to_str(getattr(doc, "Title", u"Untitled") or u"Untitled")
    doc_path = _to_str(getattr(doc, "PathName", u""))
    doc_key = compute_doc_key(doc_title, doc_path)

    active_view = getattr(doc, "ActiveView", None)
    view_name = _to_str(getattr(active_view, "Name", u"")) if active_view is not None else u""
    view_id_int = element_id_int(getattr(active_view, "Id", None)) if active_view is not None else -1

    selected_ids_int = []
    if uidoc is not None:
        try:
            for eid in uidoc.Selection.GetElementIds():
                iv = element_id_int(eid)
                if iv >= 0:
                    selected_ids_int.append(iv)
        except Exception:
            pass

    raw_elements = []
    if element_ids_int is not None:
        for raw_id in element_ids_int:
            eid = make_element_id(raw_id)
            el = doc.GetElement(eid)
            if el is not None:
                raw_elements.append(el)
    elif mode == "selection":
        for iv in selected_ids_int:
            el = doc.GetElement(make_element_id(iv))
            if el is not None:
                raw_elements.append(el)
    elif mode == "view" and active_view is not None and FilteredElementCollector is not None:
        collector = FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType()
        cat_hidden_cache = {}
        for el in collector:
            try:
                if el.IsHidden(active_view):
                    continue
                cat = getattr(el, "Category", None)
                if cat is not None:
                    cid_val = element_id_int(cat.Id)
                    if cid_val not in cat_hidden_cache:
                        is_hidden = False
                        if active_view.CanCategoryBeHidden(cat.Id) and active_view.GetCategoryHidden(cat.Id):
                            is_hidden = True
                        cat_hidden_cache[cid_val] = is_hidden
                    if cat_hidden_cache[cid_val]:
                        continue
                raw_elements.append(el)
            except Exception:
                pass

    filter_data = []
    if active_view is not None:
        try:
            for fid in active_view.GetFilters():
                if active_view.GetFilterVisibility(fid):
                    ogs = active_view.GetFilterOverrides(fid)
                    rgb = get_color_from_ogs(ogs)
                    if rgb is not None:
                        f_elem = doc.GetElement(fid)
                        if ParameterFilterElement is not None and isinstance(f_elem, ParameterFilterElement):
                            el_filter = f_elem.GetElementFilter()
                            if el_filter is not None:
                                filter_data.append((el_filter, rgb))
        except Exception:
            pass

    cat_color_cache = {}
    elements_out = []
    for el in raw_elements:
        elements_out.append(_extract_element_record(doc, el, active_view, filter_data, cat_color_cache))

    return {
        "doc_title": doc_title,
        "doc_key": doc_key,
        "view_name": view_name,
        "view_id_int": view_id_int,
        "source_mode": mode,
        "selected_ids_int": selected_ids_int,
        "elements": elements_out,
    }


def get_solid_pattern_id(doc):
    """Return the ElementId of the Solid Fill pattern in doc, or None."""
    if doc is None or FilteredElementCollector is None or FillPatternElement is None:
        return None
    try:
        for pat in FilteredElementCollector(doc).OfClass(FillPatternElement):
            fp = pat.GetFillPattern()
            if fp is not None and getattr(fp, "IsSolidFill", False):
                return pat.Id
    except Exception:
        pass
    return None


def select_elements(uidoc, ids_int, auto_zoom=False):
    """Set Revit selection to ids_int and optionally zoom to them. Returns error string or None."""
    if uidoc is None:
        return None
    elem_list = _to_element_id_list(ids_int)
    errors = []
    try:
        uidoc.Selection.SetElementIds(elem_list)
    except Exception as ex:
        errors.append(u"SetElementIds: {}".format(_to_str(ex)))

    if auto_zoom:
        has_items = len(elem_list) > 0 if hasattr(elem_list, "__len__") else elem_list.Count > 0
        if has_items:
            try:
                uidoc.ShowElements(elem_list)
                _refresh_views(uidoc, update_all=False)
            except Exception as ex:
                errors.append(u"ShowElements: {}".format(_to_str(ex)))

    if errors:
        return u"; ".join(errors)
    return None


def zoom_elements(uidoc, ids_int):
    """Zoom Revit active view to show ids_int."""
    if uidoc is None:
        return
    elem_list = _to_element_id_list(ids_int)
    try:
        has_items = len(elem_list) > 0 if hasattr(elem_list, "__len__") else elem_list.Count > 0
        if has_items:
            uidoc.ShowElements(elem_list)
    except Exception:
        pass


def _build_color_ogs(rgb, solid_pid, transparent_dim=False, transparency=60):
    ogs = OverrideGraphicSettings()
    if rgb is not None and Color is not None:
        r, g, b = int(rgb[0]), int(rgb[1]), int(rgb[2])
        revit_color = Color(r, g, b)
        if solid_pid is not None:
            ogs.SetSurfaceBackgroundPatternId(solid_pid)
            ogs.SetSurfaceBackgroundPatternColor(revit_color)
            ogs.SetCutBackgroundPatternId(solid_pid)
            ogs.SetCutBackgroundPatternColor(revit_color)
    if transparent_dim:
        ogs.SetSurfaceTransparency(int(transparency))
        ogs.SetHalftone(True)
    return ogs


def apply_dim_background(doc, uidoc, focus_ids_int, persistent_rgb_map, transparency=60):
    """Dim all visible elements in ActiveView not in focus_ids_int, preserving persistent colors."""
    if doc is None or Transaction is None or OverrideGraphicSettings is None or FilteredElementCollector is None:
        return []
    active_view = getattr(uidoc, "ActiveView", None) or getattr(doc, "ActiveView", None)
    if active_view is None:
        return []
    if hasattr(active_view, "AreGraphicsOverridesAllowed") and not active_view.AreGraphicsOverridesAllowed():
        return []

    focus_set = set([element_id_int(i) for i in (focus_ids_int or [])])
    bg_ids_int = []
    for el in FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType():
        if getattr(el, "Category", None) is None:
            continue
        eid_int = element_id_int(el.Id)
        if eid_int >= 0 and eid_int not in focus_set:
            bg_ids_int.append(eid_int)

    if not bg_ids_int:
        return []

    rgb_map = persistent_rgb_map or {}
    applied_ids_int = []
    t = Transaction(doc, "Quantify: Dim Background")
    t.Start()
    try:
        solid_pid = get_solid_pattern_id(doc)
        default_dim_ogs = _build_color_ogs(None, None, transparent_dim=True, transparency=transparency)

        for eid_int in bg_ids_int:
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=True, transparency=transparency)
            else:
                ogs = default_dim_ogs
            try:
                active_view.SetElementOverrides(eid, ogs)
                applied_ids_int.append(eid_int)
            except Exception:
                pass

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)
    return applied_ids_int


def highlight_and_dim_selection(doc, uidoc, focus_ids_int, prev_overridden_ids_int, persistent_rgb_map, dim_background=True, transparency=60):
    """Atomically restore previous overrides and dim background elements outside focus_ids_int."""
    if doc is None or Transaction is None or OverrideGraphicSettings is None or FilteredElementCollector is None:
        return []
    active_view = getattr(uidoc, "ActiveView", None) or getattr(doc, "ActiveView", None)
    if active_view is None:
        return []
    if hasattr(active_view, "AreGraphicsOverridesAllowed") and not active_view.AreGraphicsOverridesAllowed():
        return []

    focus_set = set([element_id_int(i) for i in (focus_ids_int or []) if element_id_int(i) >= 0])
    prev_set = set([element_id_int(i) for i in (prev_overridden_ids_int or []) if element_id_int(i) >= 0])

    if dim_background and focus_set:
        bg_set = set()
        for el in FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType():
            if getattr(el, "Category", None) is None:
                continue
            eid_int = element_id_int(el.Id)
            if eid_int >= 0 and eid_int not in focus_set:
                bg_set.add(eid_int)
        restore_set = prev_set - bg_set
    else:
        bg_set = set()
        restore_set = prev_set

    if not bg_set and not restore_set:
        return []

    rgb_map = persistent_rgb_map or {}
    applied_ids_int = []
    t = Transaction(doc, "Quantify: Highlight Selection")
    t.Start()
    try:
        solid_pid = get_solid_pattern_id(doc)
        clear_ogs = OverrideGraphicSettings()
        default_dim_ogs = _build_color_ogs(None, None, transparent_dim=True, transparency=transparency)

        for eid_int in restore_set:
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=False)
            else:
                ogs = clear_ogs
            try:
                active_view.SetElementOverrides(eid, ogs)
            except Exception:
                pass

        for eid_int in bg_set:
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=True, transparency=transparency)
            else:
                ogs = default_dim_ogs
            try:
                active_view.SetElementOverrides(eid, ogs)
                applied_ids_int.append(eid_int)
            except Exception:
                pass

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)
    return applied_ids_int


def restore_dim_background(doc, uidoc, dimmed_ids_int, persistent_rgb_map):
    """Restore persistent colors or clear overrides for previously dimmed elements."""
    if doc is None or Transaction is None or OverrideGraphicSettings is None:
        return
    if not dimmed_ids_int:
        return
    active_view = getattr(uidoc, "ActiveView", None) or getattr(doc, "ActiveView", None)
    if active_view is None:
        return
    if hasattr(active_view, "AreGraphicsOverridesAllowed") and not active_view.AreGraphicsOverridesAllowed():
        return

    rgb_map = persistent_rgb_map or {}
    t = Transaction(doc, "Quantify: Restore Highlight")
    t.Start()
    try:
        solid_pid = get_solid_pattern_id(doc)
        clear_ogs = OverrideGraphicSettings()

        for raw_id in dimmed_ids_int:
            eid_int = element_id_int(raw_id)
            if eid_int < 0:
                continue
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=False)
            else:
                ogs = clear_ogs
            try:
                active_view.SetElementOverrides(eid, ogs)
            except Exception:
                pass

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)


def check_visible_view_filters(doc):
    """Return list of visible view filter ElementId ints in doc.ActiveView."""
    if doc is None:
        return []
    active_view = getattr(doc, "ActiveView", None)
    if active_view is None:
        return []
    visible = []
    try:
        for fid in active_view.GetFilters():
            if active_view.GetFilterVisibility(fid):
                visible.append(element_id_int(fid))
    except Exception:
        pass
    return visible


def colorize_elements(doc, uidoc, rgb_by_id, hide_filter_ids=None):
    """Apply solid surface & cut background colors for {eid_int: (r, g, b)} and optionally hide filters."""
    if doc is None or Transaction is None or OverrideGraphicSettings is None:
        return 0
    active_view = getattr(uidoc, "ActiveView", None) or getattr(doc, "ActiveView", None)
    if active_view is None:
        return 0
    if hasattr(active_view, "AreGraphicsOverridesAllowed") and not active_view.AreGraphicsOverridesAllowed():
        return 0
    if not rgb_by_id and not hide_filter_ids:
        return 0

    count = 0
    t = Transaction(doc, "Quantify: Colorize Elements")
    t.Start()
    try:
        if hide_filter_ids:
            for fid in hide_filter_ids:
                fid_elem = _normalize_filter_id(fid)
                if active_view.IsFilterApplied(fid_elem):
                    active_view.SetFilterVisibility(fid_elem, False)

        solid_pid = get_solid_pattern_id(doc)
        for raw_id, rgb in (rgb_by_id or {}).items():
            eid_int = element_id_int(raw_id)
            if eid_int < 0 or rgb is None:
                continue
            eid = make_element_id(eid_int)
            ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=False)
            try:
                active_view.SetElementOverrides(eid, ogs)
                count += 1
            except Exception:
                pass

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    if uidoc is not None:
        try:
            uidoc.Selection.SetElementIds(_to_element_id_list([]))
        except Exception:
            pass
    _refresh_views(uidoc, update_all=True)
    return count


def reset_element_colors(doc, uidoc, ids_int, restore_filter_ids=None):
    """Reset overrides for ids_int and restore visibility of any previously disabled filters."""
    if doc is None or Transaction is None or OverrideGraphicSettings is None:
        return
    active_view = getattr(uidoc, "ActiveView", None) or getattr(doc, "ActiveView", None)
    if active_view is None:
        return
    if hasattr(active_view, "AreGraphicsOverridesAllowed") and not active_view.AreGraphicsOverridesAllowed():
        return
    if not ids_int and not restore_filter_ids:
        return

    t = Transaction(doc, "Quantify: Reset Visuals")
    t.Start()
    try:
        clear_ogs = OverrideGraphicSettings()
        for raw_id in (ids_int or []):
            eid_int = element_id_int(raw_id)
            if eid_int < 0:
                continue
            try:
                active_view.SetElementOverrides(make_element_id(eid_int), clear_ogs)
            except Exception:
                pass

        if restore_filter_ids:
            for fid in restore_filter_ids:
                fid_elem = _normalize_filter_id(fid)
                if active_view.IsFilterApplied(fid_elem):
                    active_view.SetFilterVisibility(fid_elem, True)

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=True)


def isolate_elements(doc, uidoc, ids_int):
    """Temporarily isolate ids_int in doc.ActiveView."""
    if doc is None or Transaction is None:
        return False
    active_view = getattr(doc, "ActiveView", None)
    if active_view is None:
        return False

    elem_list = _to_element_id_list(ids_int)
    has_items = len(elem_list) > 0 if hasattr(elem_list, "__len__") else elem_list.Count > 0
    if not has_items:
        return False

    t = Transaction(doc, "Quantify: Isolate Elements")
    t.Start()
    try:
        active_view.IsolateElementsTemporary(elem_list)
        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)
    return True


def unisolate_elements(doc, uidoc):
    """Disable TemporaryHideIsolate mode in doc.ActiveView."""
    if doc is None or Transaction is None or TemporaryViewMode is None:
        return False
    active_view = getattr(doc, "ActiveView", None)
    if active_view is None:
        return False

    t = Transaction(doc, "Quantify: Unisolate Elements")
    t.Start()
    try:
        active_view.DisableTemporaryViewMode(TemporaryViewMode.TemporaryHideIsolate)
        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)
    return True
