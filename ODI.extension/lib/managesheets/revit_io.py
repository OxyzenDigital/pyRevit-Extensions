# -*- coding: utf-8 -*-
"""
Revit API Read/Write Boundary for Manage Sheets v5.0.

IronPython 2.7 + CPython 3 compatible.
All Revit API calls are isolated in this module.
"""

import hashlib

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    from .ncs_engine import SHARED_VIEW_TYPES
except Exception:
    try:
        from managesheets.ncs_engine import SHARED_VIEW_TYPES
    except Exception:
        from ncs_engine import SHARED_VIEW_TYPES

try:
    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        ElementId,
        ViewSheet,
        View,
        ViewType,
        Viewport,
        ScheduleSheetInstance,
        Level,
        BuiltInParameter,
        ParameterTypeId,
        StorageType,
        Transaction,
        TransactionGroup,
    )
    _HAS_REVIT = True
except ImportError:
    FilteredElementCollector = None
    ElementId = None
    ViewSheet = None
    View = None
    ViewType = None
    Viewport = None
    ScheduleSheetInstance = None
    Level = None
    BuiltInParameter = None
    ParameterTypeId = None
    StorageType = None
    Transaction = None
    TransactionGroup = None
    _HAS_REVIT = False


SCALE_MAP_INT_TO_STR = {
    1: u'12" = 1\'-0"',
    2: u'6" = 1\'-0"',
    4: u'3" = 1\'-0"',
    8: u'1 1/2" = 1\'-0"',
    12: u'1" = 1\'-0"',
    16: u'3/4" = 1\'-0"',
    24: u'1/2" = 1\'-0"',
    32: u'3/8" = 1\'-0"',
    48: u'1/4" = 1\'-0"',
    64: u'3/16" = 1\'-0"',
    96: u'1/8" = 1\'-0"',
    120: u'1" = 10\'-0"',
    128: u'3/32" = 1\'-0"',
    192: u'1/16" = 1\'-0"',
    240: u'1" = 20\'-0"',
    256: u'3/64" = 1\'-0"',
    360: u'1" = 30\'-0"',
    384: u'1/32" = 1\'-0"',
    480: u'1" = 40\'-0"',
    600: u'1" = 50\'-0"',
    720: u'1" = 60\'-0"',
    768: u'1/64" = 1\'-0"',
    960: u'1" = 80\'-0"',
    1200: u'1" = 100\'-0"',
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
    """Safely convert a Revit ElementId (Revit <=2023 IntegerValue or 2024+ Value) to int."""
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
    return int(eid)


def make_element_id(int_val):
    """Create a Revit ElementId from an integer across Revit 2020-2026+."""
    if ElementId is None:
        return int(int_val) if int_val is not None else -1
    if int_val is None or int(int_val) < 0:
        return ElementId.InvalidElementId
    iv = int(int_val)
    try:
        import System
        if hasattr(ElementId, "Value"):
            return ElementId(System.Int64(iv))
    except Exception:
        pass
    return ElementId(iv)


def get_sheet_collection_name(doc, sheet):
    """Read Revit Sheet Collection name (Revit 2025+ ParameterTypeId or parameter fallback)."""
    if sheet is None:
        return u"Default"
    try:
        if ParameterTypeId is not None and hasattr(ParameterTypeId, "SheetCollection"):
            param = sheet.GetParameter(ParameterTypeId.SheetCollection)
            if param is not None:
                eid = param.AsElementId()
                if eid is not None and (ElementId is None or eid != ElementId.InvalidElementId):
                    col_elem = doc.GetElement(eid)
                    if col_elem is not None and getattr(col_elem, "Name", None):
                        return _to_str(col_elem.Name)
    except Exception:
        pass

    for param_name in ("Sheet Collection", " Sheet Collection"):
        try:
            param = sheet.LookupParameter(param_name)
            if param is not None and param.HasValue:
                if StorageType is not None and param.StorageType == StorageType.ElementId:
                    eid = param.AsElementId()
                    if eid is not None and (ElementId is None or eid != ElementId.InvalidElementId):
                        col_elem = doc.GetElement(eid)
                        if col_elem is not None and getattr(col_elem, "Name", None):
                            return _to_str(col_elem.Name)
                else:
                    s_val = param.AsString()
                    if s_val:
                        return _to_str(s_val)
        except Exception:
            pass

    return u"Default"


def format_revit_scale(scale_int):
    """Convert Revit integer View.Scale to architectural imperial string or '1 : N'."""
    if scale_int is None:
        return u"NTS"
    try:
        s_int = int(scale_int)
    except Exception:
        return _to_str(scale_int)
    if s_int <= 0:
        return u"NTS"
    if s_int in SCALE_MAP_INT_TO_STR:
        return SCALE_MAP_INT_TO_STR[s_int]
    return u"1 : {}".format(s_int)


def _compute_doc_key(doc_title, doc_path):
    seed = _to_str(doc_path or doc_title or "Untitled")
    try:
        raw_bytes = seed.encode("utf-8")
    except Exception:
        raw_bytes = str(seed).encode("ascii", "ignore")
    return hashlib.md5(raw_bytes).hexdigest()[:12]


def harvest_model(doc, uidoc=None):
    """Single-pass read-only collector harvesting levels, views, viewports, schedules, and sheets.

    Returns plain Python dicts/lists with zero nested collectors.
    """
    if doc is None or FilteredElementCollector is None:
        return {
            "doc_title": u"",
            "doc_key": "",
            "levels": [],
            "selected_sheet_ids": [],
            "sheets": [],
            "all_view_names": [],
        }

    # 1. Levels (ordered by elevation ascending)
    level_records = []
    level_name_by_id = {}
    for lvl in FilteredElementCollector(doc).OfClass(Level):
        lid = element_id_int(lvl.Id)
        lname = _to_str(getattr(lvl, "Name", ""))
        elev = float(getattr(lvl, "Elevation", 0.0))
        level_records.append((elev, lname, lid))
        if lname:
            level_name_by_id[lid] = lname

    level_records.sort(key=lambda r: (r[0], r[1]))
    ordered_levels = [r[1] for r in level_records if r[1]]

    # 2. Viewports (map sheet_id_int -> list of viewport infos)
    viewports_by_sheet = {}
    for vp in FilteredElementCollector(doc).OfClass(Viewport):
        sid = element_id_int(getattr(vp, "SheetId", None))
        vid = element_id_int(getattr(vp, "ViewId", None))
        if sid < 0 or vid < 0:
            continue
        det_num = u""
        try:
            p_det = vp.get_Parameter(BuiltInParameter.VIEWPORT_DETAIL_NUMBER)
            if p_det and p_det.HasValue:
                det_num = _to_str(p_det.AsString()).strip()
        except Exception:
            pass
        if sid not in viewports_by_sheet:
            viewports_by_sheet[sid] = []
        viewports_by_sheet[sid].append({
            "view_id_int": vid,
            "detail_number": det_num,
        })

    # 3. ScheduleSheetInstances (map sheet_id_int -> list of schedule view_id_int)
    schedules_by_sheet = {}
    for ssi in FilteredElementCollector(doc).OfClass(ScheduleSheetInstance):
        if getattr(ssi, "IsTitleblockRevisionSchedule", False):
            continue
        sid = element_id_int(getattr(ssi, "OwnerViewId", None))
        vid = element_id_int(getattr(ssi, "ScheduleId", None))
        if sid < 0 or vid < 0:
            continue
        if sid not in schedules_by_sheet:
            schedules_by_sheet[sid] = []
        schedules_by_sheet[sid].append(vid)

    # 4. Views (single pass, skip templates and DrawingSheets)
    view_by_id = {}
    all_view_names = []
    for v in FilteredElementCollector(doc).OfClass(View):
        if getattr(v, "IsTemplate", False):
            continue
        vtype = getattr(v, "ViewType", None)
        if ViewType is not None and vtype == ViewType.DrawingSheet:
            continue

        vid = element_id_int(v.Id)
        vname = _to_str(getattr(v, "Name", ""))
        vtype_str = _to_str(vtype)
        if vname:
            all_view_names.append(vname)

        vtitle = u""
        try:
            p_title = v.get_Parameter(BuiltInParameter.VIEW_DESCRIPTION)
            if p_title and p_title.HasValue:
                vtitle = _to_str(p_title.AsString())
        except Exception:
            pass

        lvl_name = u""
        try:
            gen_lvl = getattr(v, "GenLevel", None)
            if gen_lvl is not None:
                lvl_name = _to_str(getattr(gen_lvl, "Name", ""))
                if not lvl_name:
                    lvl_name = level_name_by_id.get(element_id_int(gen_lvl.Id), u"")
        except Exception:
            pass

        scale_int = 0
        try:
            scale_int = int(getattr(v, "Scale", 0) or 0)
        except Exception:
            scale_int = 0

        is_shared = (vtype_str in SHARED_VIEW_TYPES)

        view_by_id[vid] = {
            "view_id_int": vid,
            "name": vname,
            "title": vtitle,
            "view_type": vtype_str,
            "level_name": lvl_name,
            "scale_int": scale_int,
            "scale_str": format_revit_scale(scale_int),
            "is_shared": is_shared,
        }

    # 5. ViewSheets (single pass)
    sheets = []
    sheet_id_set = set()
    for sh in FilteredElementCollector(doc).OfClass(ViewSheet):
        sid = element_id_int(sh.Id)
        sheet_id_set.add(sid)
        s_num = _to_str(getattr(sh, "SheetNumber", ""))
        s_name = _to_str(getattr(sh, "Name", ""))
        s_coll = get_sheet_collection_name(doc, sh)
        is_ph = bool(getattr(sh, "IsPlaceholder", False))

        placed_views = []
        seen_vids = set()

        for vp_info in viewports_by_sheet.get(sid, []):
            vid = vp_info["view_id_int"]
            if vid in seen_vids:
                continue
            seen_vids.add(vid)
            vdata = dict(view_by_id.get(vid, {
                "view_id_int": vid,
                "name": u"",
                "title": u"",
                "view_type": u"",
                "level_name": u"",
                "scale_int": 0,
                "scale_str": u"NTS",
                "is_shared": False,
            }))
            vdata["detail_number"] = vp_info["detail_number"]
            placed_views.append(vdata)

        for vid in schedules_by_sheet.get(sid, []):
            if vid in seen_vids:
                continue
            seen_vids.add(vid)
            vdata = dict(view_by_id.get(vid, {
                "view_id_int": vid,
                "name": u"",
                "title": u"",
                "view_type": u"Schedule",
                "level_name": u"",
                "scale_int": 0,
                "scale_str": u"NTS",
                "is_shared": True,
            }))
            vdata["detail_number"] = u""
            placed_views.append(vdata)

        # Fallback for any placed views not captured via Viewport/ScheduleSheetInstance
        try:
            for placed_eid in sh.GetAllPlacedViews():
                vid = element_id_int(placed_eid)
                if vid in seen_vids:
                    continue
                seen_vids.add(vid)
                vdata = dict(view_by_id.get(vid, {
                    "view_id_int": vid,
                    "name": u"",
                    "title": u"",
                    "view_type": u"",
                    "level_name": u"",
                    "scale_int": 0,
                    "scale_str": u"NTS",
                    "is_shared": False,
                }))
                vdata["detail_number"] = u""
                placed_views.append(vdata)
        except Exception:
            pass

        sheets.append({
            "sheet_id_int": sid,
            "sheet_number": s_num,
            "sheet_name": s_name,
            "sheet_collection": s_coll,
            "is_placeholder": is_ph,
            "views": placed_views,
        })

    # 6. Selected Sheet IDs from UIDocument selection
    selected_sheet_ids = []
    if uidoc is not None:
        try:
            sel_ids = uidoc.Selection.GetElementIds()
            for eid in sel_ids:
                int_id = element_id_int(eid)
                if int_id in sheet_id_set:
                    selected_sheet_ids.append(int_id)
        except Exception:
            pass

    doc_title = _to_str(getattr(doc, "Title", u"Untitled") or u"Untitled")
    doc_path = _to_str(getattr(doc, "PathName", u""))
    doc_key = _compute_doc_key(doc_title, doc_path)

    return {
        "doc_title": doc_title,
        "doc_key": doc_key,
        "levels": ordered_levels,
        "selected_sheet_ids": selected_sheet_ids,
        "sheets": sheets,
        "all_view_names": all_view_names,
    }


def open_sheet_in_revit(uidoc, doc, sheet_id_int):
    """Activate the specified ViewSheet in Revit's active UI."""
    if uidoc is None or doc is None:
        return False
    try:
        sheet = doc.GetElement(make_element_id(sheet_id_int))
        if sheet is not None and (ViewSheet is None or isinstance(sheet, ViewSheet)):
            uidoc.ActiveView = sheet
            return True
    except Exception:
        pass
    return False


def _set_existing_sheet_param(sheet, param_name, value):
    if not value:
        return
    try:
        param = sheet.LookupParameter(param_name)
        if param is not None and not param.IsReadOnly:
            if StorageType is None or param.StorageType == StorageType.String:
                param.Set(_to_str(value))
    except Exception:
        pass


def apply_changes(doc, staged_sheet_ops):
    """Apply staged sheet and view updates in a two-phase TransactionGroup.

    Phase 1 parks renaming sheets/views and auto-parks blocking unselected sheets.
    Phase 2 applies final NCS numbers, names, optional existing parameters, and view titles/names.
    """
    result = {
        "sheets_updated": 0,
        "views_updated": 0,
        "auto_parked": [],
        "details": [],
        "errors": [],
    }

    if doc is None or not staged_sheet_ops:
        return result

    if TransactionGroup is None or Transaction is None:
        result["errors"].append(u"Revit Transaction API is unavailable.")
        return result

    # Pre-index live sheets and views in single read passes
    live_sheets_by_id = {}
    live_sheets_by_coll_num = {}
    live_nums_by_coll = {}

    for sh in FilteredElementCollector(doc).OfClass(ViewSheet):
        sid = element_id_int(sh.Id)
        coll = get_sheet_collection_name(doc, sh)
        s_num = _to_str(getattr(sh, "SheetNumber", ""))
        live_sheets_by_id[sid] = (sh, coll, s_num)
        if s_num:
            live_sheets_by_coll_num[(coll, s_num.lower())] = (sid, sh, s_num)
            if coll not in live_nums_by_coll:
                live_nums_by_coll[coll] = set()
            live_nums_by_coll[coll].add(s_num.lower())

    live_views_by_id = {}
    live_view_names_lower = set()
    for v in FilteredElementCollector(doc).OfClass(View):
        if getattr(v, "IsTemplate", False):
            continue
        if ViewType is not None and getattr(v, "ViewType", None) == ViewType.DrawingSheet:
            continue
        vid = element_id_int(v.Id)
        vname = _to_str(getattr(v, "Name", ""))
        live_views_by_id[vid] = v
        if vname:
            live_view_names_lower.add(vname.lower())

    batch_sheet_ids = set(int(op.get("sheet_id_int", -1)) for op in staged_sheet_ops)

    # Gather all target view names in batch to detect swap collisions
    all_target_view_names_lower = set()
    for op in staged_sheet_ops:
        for vop in (op.get("view_ops") or []):
            if vop.get("is_shared"):
                continue
            t_vname = _to_str(vop.get("target_view_name", "")).strip()
            if t_vname:
                all_target_view_names_lower.add(t_vname.lower())

    tg = TransactionGroup(doc, "Manage Sheets - NCS Alignment")
    tg.Start()

    try:
        # ------------------------------------------------------------------
        # Phase 1: Park Sheet & View Names (break cycles & auto-park blockers)
        # ------------------------------------------------------------------
        t1 = Transaction(doc, "Park Sheet & View Names")
        t1.Start()
        try:
            parked_sheet_ids = set()

            # 1a. Auto-park any blocking unselected native sheet in the same Sheet Collection
            for op in staged_sheet_ops:
                sid = int(op.get("sheet_id_int", -1))
                coll = _to_str(op.get("sheet_collection", u"Default")) or u"Default"
                target_num = _to_str(op.get("target_number", "")).strip()
                sh_entry = live_sheets_by_id.get(sid)
                if sh_entry is None or not target_num:
                    continue
                sh_elem, live_coll, live_num = sh_entry
                if target_num == live_num:
                    continue

                blocker = live_sheets_by_coll_num.get((live_coll, target_num.lower()))
                if blocker is not None:
                    b_sid, b_elem, b_num = blocker
                    if b_sid not in batch_sheet_ids and b_sid not in parked_sheet_ids:
                        coll_set = live_nums_by_coll.setdefault(live_coll, set())
                        park_num = u"{}_OLD_{}".format(b_num, b_sid)
                        suffix_idx = 2
                        while park_num.lower() in coll_set:
                            park_num = u"{}_OLD_{}_{}".format(b_num, b_sid, suffix_idx)
                            suffix_idx += 1
                        b_elem.SheetNumber = park_num
                        coll_set.add(park_num.lower())
                        parked_sheet_ids.add(b_sid)
                        result["auto_parked"].append(u"{} -> {}".format(b_num, park_num))
                        result["details"].append(
                            u"Auto-parked blocking sheet '{}' in '{}' to '{}'".format(b_num, live_coll, park_num)
                        )

            # 1b. Park renaming sheets in the batch
            for op in staged_sheet_ops:
                sid = int(op.get("sheet_id_int", -1))
                target_num = _to_str(op.get("target_number", "")).strip()
                sh_entry = live_sheets_by_id.get(sid)
                if sh_entry is None or not target_num:
                    continue
                sh_elem, live_coll, live_num = sh_entry
                if target_num != live_num and sid not in parked_sheet_ids:
                    coll_set = live_nums_by_coll.setdefault(live_coll, set())
                    park_num = u"ZZ~{}".format(sid)
                    suffix_idx = 2
                    while park_num.lower() in coll_set:
                        park_num = u"ZZ~{}_{}".format(sid, suffix_idx)
                        suffix_idx += 1
                    sh_elem.SheetNumber = park_num
                    coll_set.add(park_num.lower())
                    parked_sheet_ids.add(sid)

            # 1c. Park renaming non-shared views that collide with live or batch view names
            parked_view_ids = set()
            for op in staged_sheet_ops:
                for vop in (op.get("view_ops") or []):
                    if vop.get("is_shared"):
                        continue
                    vid = int(vop.get("view_id_int", -1))
                    v_elem = live_views_by_id.get(vid)
                    if v_elem is None:
                        continue
                    cur_vname = _to_str(getattr(v_elem, "Name", ""))
                    target_vname = _to_str(vop.get("target_view_name", "")).strip()
                    if not target_vname or target_vname == cur_vname:
                        continue

                    needs_park = (
                        target_vname.lower() in live_view_names_lower
                        or cur_vname.lower() in all_target_view_names_lower
                    )
                    if needs_park and vid not in parked_view_ids:
                        park_vname = u"ZZ~V{}".format(vid)
                        suffix_idx = 2
                        while park_vname.lower() in live_view_names_lower:
                            park_vname = u"ZZ~V{}_{}".format(vid, suffix_idx)
                            suffix_idx += 1
                        v_elem.Name = park_vname
                        live_view_names_lower.add(park_vname.lower())
                        parked_view_ids.add(vid)

            t1.Commit()
        except Exception as ex1:
            if t1.HasStarted():
                t1.RollBack()
            raise ex1

        # ------------------------------------------------------------------
        # Phase 2: Apply NCS Sheet & View Names
        # ------------------------------------------------------------------
        t2 = Transaction(doc, "Apply NCS Sheet & View Names")
        t2.Start()
        try:
            for op in staged_sheet_ops:
                sid = int(op.get("sheet_id_int", -1))
                sh_entry = live_sheets_by_id.get(sid)
                if sh_entry is None:
                    result["errors"].append(u"Sheet ElementId {} not found.".format(sid))
                    continue
                sh_elem, _live_coll, orig_live_num = sh_entry

                target_num = _to_str(op.get("target_number", "")).strip()
                target_name = _to_str(op.get("target_name", "")).strip()
                sheet_modified = False

                if target_num and _to_str(getattr(sh_elem, "SheetNumber", "")) != target_num:
                    sh_elem.SheetNumber = target_num
                    sheet_modified = True

                if target_name and _to_str(getattr(sh_elem, "Name", "")) != target_name:
                    sh_elem.Name = target_name
                    sheet_modified = True

                # Optional existing parameters (only set if present & writable)
                if op.get("discipline_option"):
                    _set_existing_sheet_param(sh_elem, "Discipline", op.get("discipline_option"))
                if op.get("sheet_series_option"):
                    _set_existing_sheet_param(sh_elem, "Sheet Series", op.get("sheet_series_option"))
                if op.get("content_group"):
                    _set_existing_sheet_param(sh_elem, "Content Group", op.get("content_group"))

                if sheet_modified:
                    result["sheets_updated"] += 1
                    result["details"].append(
                        u"Sheet '{}' -> '{} | {}'".format(orig_live_num, target_num, target_name)
                    )

                for vop in (op.get("view_ops") or []):
                    vid = int(vop.get("view_id_int", -1))
                    v_elem = live_views_by_id.get(vid)
                    if v_elem is None:
                        continue

                    is_shared = bool(vop.get("is_shared", False))
                    if not is_shared:
                        vtype_str = _to_str(getattr(v_elem, "ViewType", ""))
                        is_shared = (vtype_str in SHARED_VIEW_TYPES)

                    v_modified = False
                    target_title = _to_str(vop.get("target_title", ""))
                    orig_title = _to_str(vop.get("original_title", ""))
                    if target_title != orig_title:
                        try:
                            p_title = v_elem.get_Parameter(BuiltInParameter.VIEW_DESCRIPTION)
                            if p_title is not None and not p_title.IsReadOnly:
                                cur_p = _to_str(p_title.AsString())
                                if cur_p != target_title:
                                    p_title.Set(target_title)
                                    v_modified = True
                        except Exception as ex_title:
                            result["errors"].append(
                                u"View {} title update failed: {}".format(vid, _to_str(ex_title))
                            )

                    if not is_shared:
                        target_vname = _to_str(vop.get("target_view_name", "")).strip()
                        if target_vname and _to_str(getattr(v_elem, "Name", "")) != target_vname:
                            try:
                                v_elem.Name = target_vname
                                v_modified = True
                            except Exception as ex_vname:
                                result["errors"].append(
                                    u"View {} rename to '{}' failed: {}".format(vid, target_vname, _to_str(ex_vname))
                                )

                    if v_modified:
                        result["views_updated"] += 1

            t2.Commit()
        except Exception as ex2:
            if t2.HasStarted():
                t2.RollBack()
            raise ex2

        tg.Assimilate()
    except Exception as ex:
        try:
            tg.RollBack()
        except Exception:
            pass
        result["errors"].append(_to_str(ex))

    return result
