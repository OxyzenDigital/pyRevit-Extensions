# -*- coding: utf-8 -*-
"""
Revit API Read/Write Boundary for Manage Pipe Systems.

IronPython 2.7 + CPython 3 compatible.
Zero WPF imports; all Revit DB/UI/System imports are guarded so CPython unit
tests can import this module cleanly outside Revit.
"""

import hashlib
import math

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
        BuiltInCategory,
        ElementMulticategoryFilter,
        StorageType,
        Transaction,
        OverrideGraphicSettings,
        Color,
        FillPatternElement,
        TemporaryViewMode,
        ParameterFilterElement,
        Line,
    )
    _HAS_REVIT = True
except ImportError:
    FilteredElementCollector = None
    ElementId = None
    BuiltInParameter = None
    BuiltInCategory = None
    ElementMulticategoryFilter = None
    StorageType = None
    Transaction = None
    OverrideGraphicSettings = None
    Color = None
    FillPatternElement = None
    TemporaryViewMode = None
    ParameterFilterElement = None
    Line = None
    _HAS_REVIT = False

try:
    from Autodesk.Revit.UI import UIThemeManager, UITheme
    _HAS_THEME = True
except ImportError:
    UIThemeManager = None
    UITheme = None
    _HAS_THEME = False


if BuiltInCategory is not None:
    VALID_PIPE_CATEGORIES = (
        BuiltInCategory.OST_PipeCurves,
        BuiltInCategory.OST_PipeFitting,
        BuiltInCategory.OST_PipeAccessory,
        BuiltInCategory.OST_PlumbingFixtures,
        BuiltInCategory.OST_MechanicalEquipment,
        BuiltInCategory.OST_Sprinklers,
    )
    TERMINAL_CATEGORIES = (
        BuiltInCategory.OST_PlumbingFixtures,
        BuiltInCategory.OST_MechanicalEquipment,
        BuiltInCategory.OST_Sprinklers,
    )
    STRAY_NOISE_CATEGORIES = (
        BuiltInCategory.OST_PipeCurves,
        BuiltInCategory.OST_PipeFitting,
        BuiltInCategory.OST_PipeAccessory,
    )
else:
    VALID_PIPE_CATEGORIES = (
        "OST_PipeCurves",
        "OST_PipeFitting",
        "OST_PipeAccessory",
        "OST_PlumbingFixtures",
        "OST_MechanicalEquipment",
        "OST_Sprinklers",
    )
    TERMINAL_CATEGORIES = (
        "OST_PlumbingFixtures",
        "OST_MechanicalEquipment",
        "OST_Sprinklers",
    )
    STRAY_NOISE_CATEGORIES = (
        "OST_PipeCurves",
        "OST_PipeFitting",
        "OST_PipeAccessory",
    )

TERMINAL_CATEGORY_KEYS = set(["fixture", "equipment", "sprinkler"])
STRAY_NOISE_CATEGORY_KEYS = set(["pipe", "fitting", "accessory"])

_BIC_KEY_BY_NAME = {
    "OST_PipeCurves": "pipe",
    "OST_PipeFitting": "fitting",
    "OST_PipeAccessory": "accessory",
    "OST_PlumbingFixtures": "fixture",
    "OST_MechanicalEquipment": "equipment",
    "OST_Sprinklers": "sprinkler",
}

_CAT_KEY_BY_LABEL = {
    "pipes": "pipe",
    "pipe": "pipe",
    "pipe fittings": "fitting",
    "pipe fitting": "fitting",
    "pipe accessories": "accessory",
    "pipe accessory": "accessory",
    "plumbing fixtures": "fixture",
    "plumbing fixture": "fixture",
    "mechanical equipment": "equipment",
    "sprinklers": "sprinkler",
    "sprinkler": "sprinkler",
}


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


def _get_bic_int_map():
    """Build {int(BuiltInCategory): category_key} dynamically when Revit API is present."""
    if BuiltInCategory is None:
        return {}
    mapping = {}
    for bic_name, cat_key in _BIC_KEY_BY_NAME.items():
        bic = getattr(BuiltInCategory, bic_name, None)
        if bic is not None:
            try:
                mapping[int(bic)] = cat_key
            except Exception:
                pass
    return mapping


def _resolve_category_key(cat):
    """Resolve a Revit Category object (or mock) to one of the 6 category keys, or None."""
    if cat is None:
        return None

    bic_int_map = _get_bic_int_map()
    if bic_int_map:
        cid_val = element_id_int(getattr(cat, "Id", None))
        if cid_val in bic_int_map:
            return bic_int_map[cid_val]

    bic_attr = getattr(cat, "BuiltInCategory", None)
    if bic_attr is not None:
        bic_name = _to_str(bic_attr)
        if bic_name in _BIC_KEY_BY_NAME:
            return _BIC_KEY_BY_NAME[bic_name]
        for k, v in _BIC_KEY_BY_NAME.items():
            if bic_name.endswith(k):
                return v

    cat_name = _to_str(getattr(cat, "Name", u"")).strip().lower()
    if cat_name in _CAT_KEY_BY_LABEL:
        return _CAT_KEY_BY_LABEL[cat_name]

    return None


def _get_connector_manager(element):
    """Safely return ConnectorManager from element or element.MEPModel."""
    if element is None:
        return None
    try:
        mgr = getattr(element, "ConnectorManager", None)
        if mgr is not None:
            return mgr
    except Exception:
        pass
    try:
        mep_model = getattr(element, "MEPModel", None)
        if mep_model is not None:
            return getattr(mep_model, "ConnectorManager", None)
    except Exception:
        pass
    return None


def get_connected_ids(element):
    """Return list of unique connected element int IDs via ConnectorManager."""
    if element is None:
        return []
    ids = []
    seen = set()
    el_id_int = element_id_int(getattr(element, "Id", None))
    mgr = _get_connector_manager(element)
    if mgr is not None:
        try:
            connectors = getattr(mgr, "Connectors", None) or []
            for c in connectors:
                try:
                    if getattr(c, "IsConnected", False):
                        for ref in (getattr(c, "AllRefs", None) or []):
                            owner = getattr(ref, "Owner", None)
                            if owner is None:
                                continue
                            owner_id_int = element_id_int(getattr(owner, "Id", None))
                            if owner_id_int >= 0 and owner_id_int != el_id_int and owner_id_int not in seen:
                                seen.add(owner_id_int)
                                ids.append(owner_id_int)
                except Exception:
                    pass
        except Exception:
            pass
    return ids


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


def _is_valid_sys_str(s):
    return bool(s and s != u"Undefined" and s != u"Unassigned")


def _get_param_double(obj, bip):
    """Read a BuiltInParameter double value safely, returning 0.0 when unavailable."""
    if obj is None or bip is None:
        return 0.0
    try:
        p = obj.get_Parameter(bip)
        if p is not None and getattr(p, "HasValue", True):
            return float(p.AsDouble())
    except Exception:
        pass
    return 0.0


def _resolve_mep_system_info(doc, el):
    """3-step MEPSystem resolution matching legacy Manage Pipe Systems logic."""
    sys_name = None
    sys_type = None
    sys_class = None
    sys_abbr = None
    mep_sys_obj = None

    # Step 1: Direct el.MEPSystem
    try:
        direct_sys = getattr(el, "MEPSystem", None)
        if direct_sys is not None:
            mep_sys_obj = direct_sys
            cand_name = _to_str(getattr(mep_sys_obj, "Name", u""))
            if _is_valid_sys_str(cand_name):
                sys_name = cand_name
    except Exception:
        pass

    # Step 2: Fallback to RBS_SYSTEM_NAME_PARAM
    if not _is_valid_sys_str(sys_name) and BuiltInParameter is not None:
        try:
            p = el.get_Parameter(BuiltInParameter.RBS_SYSTEM_NAME_PARAM)
            if p is not None:
                cand_name = _to_str(p.AsString())
                if _is_valid_sys_str(cand_name):
                    sys_name = cand_name
        except Exception:
            pass

    # Step 3: Fallback to ConnectorManager / MEPModel.ConnectorManager (crucial for fittings)
    if not _is_valid_sys_str(sys_name) or mep_sys_obj is None:
        mgr = _get_connector_manager(el)
        if mgr is not None:
            try:
                for c in (getattr(mgr, "Connectors", None) or []):
                    c_sys = getattr(c, "MEPSystem", None)
                    if c_sys is not None:
                        cand_name = _to_str(getattr(c_sys, "Name", u""))
                        if _is_valid_sys_str(cand_name):
                            mep_sys_obj = c_sys
                            sys_name = cand_name
                            break
            except Exception:
                pass

    # Extract Type / Classification / Abbreviation from MEPSystem Type element
    if mep_sys_obj is not None:
        try:
            type_id = mep_sys_obj.GetTypeId()
            is_valid_tid = (
                type_id is not None
                and (ElementId is None or type_id != ElementId.InvalidElementId)
                and element_id_int(type_id) >= 0
            )
            if is_valid_tid:
                t_elem = doc.GetElement(type_id)
                if t_elem is not None:
                    if BuiltInParameter is not None:
                        p_name = t_elem.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
                        cand_type = _to_str(p_name.AsString()) if p_name is not None else u""
                        if _is_valid_sys_str(cand_type):
                            sys_type = cand_type
                        else:
                            sys_type = _to_str(getattr(t_elem, "Name", u"Unassigned"))

                        p_class = t_elem.get_Parameter(BuiltInParameter.RBS_SYSTEM_CLASSIFICATION_PARAM)
                        cand_class = _to_str(p_class.AsString()) if p_class is not None else u""
                        if _is_valid_sys_str(cand_class):
                            sys_class = cand_class

                        p_abbr = t_elem.get_Parameter(BuiltInParameter.RBS_SYSTEM_ABBREVIATION_PARAM)
                        cand_abbr = _to_str(p_abbr.AsString()) if p_abbr is not None else u""
                        if _is_valid_sys_str(cand_abbr):
                            sys_abbr = cand_abbr
                    else:
                        sys_type = _to_str(getattr(t_elem, "Name", u"Unassigned"))
        except Exception:
            pass

    if not _is_valid_sys_str(sys_name):
        sys_name = u"Unassigned"
    if not _is_valid_sys_str(sys_type):
        sys_type = u"Unassigned"
    if not _is_valid_sys_str(sys_class):
        sys_class = u"Unassigned"
    if not _is_valid_sys_str(sys_abbr):
        sys_abbr = u""

    return mep_sys_obj, sys_class, sys_type, sys_name, sys_abbr


def _extract_pipe_element_record(doc, el, category_key, active_view, filter_data, cat_color_cache):
    """Build a plain Python dict record for a single validated pipe/MEP element."""
    eid_int = element_id_int(getattr(el, "Id", None))

    try:
        sym = getattr(el, "Symbol", None)
    except Exception:
        sym = None
    try:
        el_name = _to_str(getattr(el, "Name", u""))
    except Exception:
        el_name = u""

    if sym is not None:
        try:
            fam_name = _to_str(getattr(sym, "FamilyName", u""))
        except Exception:
            fam_name = u""
        if fam_name:
            name = u"{} : {}".format(fam_name, el_name)
        else:
            name = el_name
    else:
        name = el_name

    cat = getattr(el, "Category", None)
    if cat is not None and getattr(cat, "Name", None):
        category_name = _to_str(cat.Name)
    else:
        category_name = u"Uncategorized"

    mep_sys_obj, sys_class, sys_type, sys_name, sys_abbr = _resolve_mep_system_info(doc, el)
    mep_sys_id_int = element_id_int(getattr(mep_sys_obj, "Id", None)) if mep_sys_obj is not None else -1

    bip_fu = BuiltInParameter.RBS_PIPE_FIXTURE_UNITS_PARAM if BuiltInParameter is not None else None
    bip_len = BuiltInParameter.CURVE_ELEM_LENGTH if BuiltInParameter is not None else None
    bip_diam = BuiltInParameter.RBS_PIPE_INNER_DIAM_PARAM if BuiltInParameter is not None else None

    mep_sys_fu = _get_param_double(mep_sys_obj, bip_fu)
    fixture_units = _get_param_double(el, bip_fu)
    length_ft = _get_param_double(el, bip_len)
    inner_diam_ft = _get_param_double(el, bip_diam)

    volume_cf = 0.0
    if length_ft > 0.0 and inner_diam_ft > 0.0:
        radius = inner_diam_ft / 2.0
        volume_cf = math.pi * (radius ** 2) * length_ft

    color_rgb = None
    if active_view is not None:
        try:
            color_rgb = get_element_color_rgb(el, active_view, filter_data, cat_color_cache)
        except Exception:
            color_rgb = None

    return {
        "id": eid_int,
        "name": name,
        "category_name": category_name,
        "category_key": category_key,
        "is_terminal": bool(category_key in TERMINAL_CATEGORY_KEYS),
        "is_stray_noise_cat": bool(category_key in STRAY_NOISE_CATEGORY_KEYS),
        "sys_class": sys_class,
        "sys_type": sys_type,
        "sys_name": sys_name,
        "sys_abbr": sys_abbr,
        "mep_sys_id_int": mep_sys_id_int,
        "mep_sys_fu": float(mep_sys_fu),
        "fixture_units": float(fixture_units),
        "length_ft": float(length_ft),
        "volume_cf": float(volume_cf),
        "neighbors": get_connected_ids(el),
        "color_rgb": color_rgb,
    }


def harvest_pipe_elements(doc, uidoc, mode="view", element_ids_int=None):
    """Read-only collector returning pipe/MEP element metadata, connectivity, and colors."""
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

    candidates = []
    if element_ids_int is not None:
        for raw_id in element_ids_int:
            iv = element_id_int(raw_id)
            if iv < 0:
                continue
            el = doc.GetElement(make_element_id(iv))
            if el is not None:
                candidates.append(el)
    elif mode == "selection":
        for iv in selected_ids_int:
            el = doc.GetElement(make_element_id(iv))
            if el is not None:
                candidates.append(el)
    elif mode == "view" and active_view is not None and FilteredElementCollector is not None:
        if ElementMulticategoryFilter is not None and DotNetList is not None and BuiltInCategory is not None:
            cat_net_list = DotNetList[BuiltInCategory]()
            for bic in VALID_PIPE_CATEGORIES:
                cat_net_list.Add(bic)
            cat_filter = ElementMulticategoryFilter(cat_net_list)
            collector = (
                FilteredElementCollector(doc, active_view.Id)
                .WherePasses(cat_filter)
                .WhereElementIsNotElementType()
            )
        else:
            collector = FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType()

        for el in collector:
            try:
                if hasattr(el, "IsHidden") and el.IsHidden(active_view):
                    continue
            except Exception:
                pass
            candidates.append(el)

    raw_elements = []
    seen_ids = set()
    for el in candidates:
        eid_int = element_id_int(getattr(el, "Id", None))
        if eid_int < 0 or eid_int in seen_ids:
            continue
        cat_key = _resolve_category_key(getattr(el, "Category", None))
        if cat_key is None:
            continue
        seen_ids.add(eid_int)
        raw_elements.append((el, cat_key))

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
    for el, cat_key in raw_elements:
        elements_out.append(
            _extract_pipe_element_record(doc, el, cat_key, active_view, filter_data, cat_color_cache)
        )

    return {
        "doc_title": doc_title,
        "doc_key": doc_key,
        "view_name": view_name,
        "view_id_int": view_id_int,
        "source_mode": mode,
        "selected_ids_int": selected_ids_int,
        "elements": elements_out,
    }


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


def _build_color_ogs(rgb, solid_pid, transparent_dim=False, transparency=90, focus_highlight=False):
    ogs = OverrideGraphicSettings()
    if rgb is not None and Color is not None:
        r, g, b = int(rgb[0]), int(rgb[1]), int(rgb[2])
        revit_color = Color(r, g, b)
        if solid_pid is not None:
            ogs.SetSurfaceForegroundPatternId(solid_pid)
            ogs.SetSurfaceForegroundPatternColor(revit_color)
            ogs.SetCutForegroundPatternId(solid_pid)
            ogs.SetCutForegroundPatternColor(revit_color)
    if transparent_dim:
        ogs.SetSurfaceTransparency(int(transparency))
        ogs.SetHalftone(True)
    if focus_highlight:
        ogs.SetHalftone(False)
        ogs.SetSurfaceTransparency(0)
        if Color is not None:
            ogs.SetProjectionLineColor(Color(0, 128, 255))
            ogs.SetProjectionLineWeight(12)
    return ogs


def apply_dim_background(doc, uidoc, focus_ids_int, persistent_rgb_map, transparency=90):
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
    t = Transaction(doc, "Manage Pipe Systems: Dim Background")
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


def highlight_and_dim_selection(doc, uidoc, focus_ids_int, prev_overridden_ids_int, persistent_rgb_map, dim_background=True, transparency=90):
    """Atomically restore previous overrides and apply focus highlight + background dimming."""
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
        all_view_ids = set()
        for el in FilteredElementCollector(doc, active_view.Id).WhereElementIsNotElementType():
            if getattr(el, "Category", None) is None:
                continue
            eid_int = element_id_int(el.Id)
            if eid_int >= 0:
                all_view_ids.add(eid_int)
        bg_set = all_view_ids - focus_set
        focus_set_to_apply = focus_set
        active_set = focus_set | bg_set
        restore_set = prev_set - active_set
    else:
        bg_set = set()
        focus_set_to_apply = set()
        active_set = set()
        restore_set = prev_set

    if not active_set and not restore_set:
        return []

    rgb_map = persistent_rgb_map or {}
    applied_ids_int = []
    t = Transaction(doc, "Manage Pipe Systems: Highlight Selection")
    t.Start()
    try:
        solid_pid = get_solid_pattern_id(doc)
        clear_ogs = OverrideGraphicSettings()
        default_focus_ogs = _build_color_ogs(None, None, transparent_dim=False, focus_highlight=True)
        default_dim_ogs = _build_color_ogs(None, None, transparent_dim=True, transparency=transparency, focus_highlight=False)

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

        for eid_int in focus_set_to_apply:
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=False, focus_highlight=True)
            else:
                ogs = default_focus_ogs
            try:
                active_view.SetElementOverrides(eid, ogs)
                applied_ids_int.append(eid_int)
            except Exception:
                pass

        for eid_int in bg_set:
            eid = make_element_id(eid_int)
            rgb = rgb_map.get(eid_int)
            if rgb is not None:
                ogs = _build_color_ogs(rgb, solid_pid, transparent_dim=True, transparency=transparency, focus_highlight=False)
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
    t = Transaction(doc, "Manage Pipe Systems: Restore Highlight")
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
    """Apply solid surface & cut foreground colors for {eid_int: (r, g, b)} and optionally hide filters."""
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
    t = Transaction(doc, "Manage Pipe Systems: Colorize Elements")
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

    t = Transaction(doc, "Manage Pipe Systems: Reset Visuals")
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

    t = Transaction(doc, "Manage Pipe Systems: Isolate Elements")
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

    t = Transaction(doc, "Manage Pipe Systems: Unisolate Elements")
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


def _resolve_mep_system_for_rename(doc, system_id_int, element_ids_int):
    """Locate MEPSystem object by system_id_int or by scanning element_ids_int."""
    sys_iv = element_id_int(system_id_int)
    if sys_iv >= 0:
        cand = doc.GetElement(make_element_id(sys_iv))
        if cand is not None and hasattr(cand, "Name"):
            return cand

    for raw_id in (element_ids_int or []):
        eid_int = element_id_int(raw_id)
        if eid_int < 0:
            continue
        el = doc.GetElement(make_element_id(eid_int))
        if el is None:
            continue
        direct_sys = getattr(el, "MEPSystem", None)
        if direct_sys is not None:
            return direct_sys
        mgr = _get_connector_manager(el)
        if mgr is not None:
            try:
                for c in (getattr(mgr, "Connectors", None) or []):
                    c_sys = getattr(c, "MEPSystem", None)
                    if c_sys is not None:
                        return c_sys
            except Exception:
                pass
    return None


def rename_mep_system(doc, system_id_int, element_ids_int, new_name):
    """Rename the MEPSystem resolved by system_id_int or element_ids_int; returns (ok, message)."""
    if doc is None or Transaction is None:
        return False, u"Revit document not available."

    clean_name = _to_str(new_name).strip()
    if not clean_name:
        return False, u"New system name cannot be empty."

    mep_sys = _resolve_mep_system_for_rename(doc, system_id_int, element_ids_int)
    if mep_sys is None:
        return False, u"Could not find a valid Revit System to rename in this network."

    t = Transaction(doc, "Manage Pipe Systems: Rename System")
    t.Start()
    try:
        mep_sys.Name = clean_name
        t.Commit()
    except Exception as ex:
        if t.HasStarted():
            t.RollBack()
        return False, _to_str(ex)

    return True, u"Renamed system to '{}'".format(clean_name)


def get_writable_string_parameters(doc, element_ids_int):
    """Return sorted list of writable StorageType.String parameter names from first valid element."""
    if doc is None:
        return []

    sample_el = None
    for raw_id in (element_ids_int or []):
        eid_int = element_id_int(raw_id)
        if eid_int < 0:
            continue
        el = doc.GetElement(make_element_id(eid_int))
        if el is not None:
            sample_el = el
            break

    if sample_el is None:
        return []

    param_names = set()
    for p in (getattr(sample_el, "Parameters", None) or []):
        try:
            if getattr(p, "IsReadOnly", True):
                continue
            if StorageType is not None and p.StorageType != StorageType.String:
                continue
            defn = getattr(p, "Definition", None)
            p_name = _to_str(getattr(defn, "Name", u"")).strip()
            if p_name:
                param_names.add(p_name)
        except Exception:
            pass

    return sorted(list(param_names))


def write_parameter_values(doc, param_name, id_to_value_map):
    """Write string values from {eid_int: value} into param_name; returns count updated."""
    if doc is None or Transaction is None or not param_name or not id_to_value_map:
        return 0

    target_param = _to_str(param_name)
    count = 0
    t = Transaction(doc, "Manage Pipe Systems: Write Network Names")
    t.Start()
    try:
        for raw_id, val in (id_to_value_map or {}).items():
            eid_int = element_id_int(raw_id)
            if eid_int < 0:
                continue
            el = doc.GetElement(make_element_id(eid_int))
            if el is None:
                continue
            p = el.LookupParameter(target_param)
            if p is not None and not getattr(p, "IsReadOnly", True):
                if StorageType is None or p.StorageType == StorageType.String:
                    p.Set(_to_str(val))
                    count += 1
        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    return count


def _disconnect_and_gap_pipe(pipe):
    """Disconnect pipe from terminal categories and shorten Line curve by 0.1 ft."""
    disconnected = False
    mgr = getattr(pipe, "ConnectorManager", None)
    if mgr is None:
        return False

    for c in (getattr(mgr, "Connectors", None) or []):
        if not getattr(c, "IsConnected", False):
            continue
        refs = list(getattr(c, "AllRefs", None) or [])
        for ref in refs:
            ref_owner = getattr(ref, "Owner", None)
            if ref_owner is None:
                continue
            ref_cat = getattr(ref_owner, "Category", None)
            if ref_cat is None:
                continue
            if _resolve_category_key(ref_cat) in TERMINAL_CATEGORY_KEYS:
                try:
                    c.DisconnectFrom(ref)
                    disconnected = True

                    loc = getattr(pipe, "Location", None)
                    curve = getattr(loc, "Curve", None) if loc is not None else None
                    if curve is not None and Line is not None and isinstance(curve, Line):
                        p0 = curve.GetEndPoint(0)
                        p1 = curve.GetEndPoint(1)
                        con_origin = c.Origin

                        dist0 = p0.DistanceTo(con_origin)
                        dist1 = p1.DistanceTo(con_origin)

                        gap = 0.1  # 0.1 ft gap (~1.2 inches)
                        direction = (p1 - p0).Normalize()

                        new_p0, new_p1 = p0, p1
                        if dist0 < dist1:
                            new_p0 = p0 + direction * gap
                        else:
                            new_p1 = p1 - direction * gap

                        if new_p0.DistanceTo(new_p1) > 0.01:
                            new_curve = Line.CreateBound(new_p0, new_p1)
                            loc.Curve = new_curve
                except Exception:
                    pass

    return disconnected


def disconnect_and_gap_elements(doc, uidoc, element_ids_int):
    """Disconnect pipes from terminals in element_ids_int and shorten Line pipes by 0.1 ft."""
    if doc is None or Transaction is None or not element_ids_int:
        return 0

    disconnect_count = 0
    t = Transaction(doc, "Manage Pipe Systems: Disconnect & Gap")
    t.Start()
    try:
        processed_pipes = set()

        for raw_id in element_ids_int:
            eid_int = element_id_int(raw_id)
            if eid_int < 0:
                continue
            el = doc.GetElement(make_element_id(eid_int))
            if el is None:
                continue
            cat = getattr(el, "Category", None)
            if cat is None:
                continue
            cat_key = _resolve_category_key(cat)

            # Case A: Element is a Pipe
            if cat_key == "pipe":
                if eid_int in processed_pipes:
                    continue
                if _disconnect_and_gap_pipe(el):
                    disconnect_count += 1
                processed_pipes.add(eid_int)

            # Case B: Element is a Terminal (Fixture / Equipment / Sprinkler)
            elif cat_key in TERMINAL_CATEGORY_KEYS:
                mgr = _get_connector_manager(el)
                if mgr is not None:
                    for c in (getattr(mgr, "Connectors", None) or []):
                        if not getattr(c, "IsConnected", False):
                            continue
                        for ref in (getattr(c, "AllRefs", None) or []):
                            pipe = getattr(ref, "Owner", None)
                            if pipe is None:
                                continue
                            pipe_cat = getattr(pipe, "Category", None)
                            if pipe_cat is not None and _resolve_category_key(pipe_cat) == "pipe":
                                pid = element_id_int(getattr(pipe, "Id", None))
                                if pid < 0 or pid in processed_pipes:
                                    continue
                                if _disconnect_and_gap_pipe(pipe):
                                    disconnect_count += 1
                                processed_pipes.add(pid)

        t.Commit()
    except Exception:
        if t.HasStarted():
            t.RollBack()
        raise

    _refresh_views(uidoc, update_all=False)
    return disconnect_count
