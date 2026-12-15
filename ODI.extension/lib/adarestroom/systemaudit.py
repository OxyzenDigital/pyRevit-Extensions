# -*- coding: utf-8 -*-
"""Existing MEP system audit for an ADA restroom (pure-Python core + Revit scanner).

Scans existing DWV, domestic water, HVAC ductwork, and electrical circuits/conduit
within an enlarged room bounding box and decides whether each discipline can be
kept and tied into, connected at exact matching open ends, proposed for rebuild
(with an explicit deficiency reason), newly modeled, or skipped.

Pure Python at module import time: all Autodesk.Revit imports live inside
scan_room_systems() and its private Revit helpers so CPython 3 can verify the
decision logic offline.
"""

from adarestroom.catalog import fmt_pipe

ACTION_KEEP_TIEIN = "keep_tiein"
ACTION_CONNECT_EXACT = "connect_exact"
ACTION_PROPOSE_REBUILD = "rebuild"
ACTION_ADD_NEW = "add_new"
ACTION_SKIP = "skip"

DISCIPLINES = ("dwv", "water", "hvac", "elec")
DISCIPLINE_LABELS = {
    "dwv": u"DWV drainage & vent",
    "water": u"Domestic water (CW/HW)",
    "hvac": u"Ventilation ductwork",
    "elec": u"Electrical circuits & conduit",
}

DEFAULT_CEILING_IN = 108.0
BOX_PAD_XY_FT = 1.0
BOX_PAD_BELOW_FT = 1.0
BOX_PAD_ABOVE_CEILING_FT = 3.0
CONNECT_TOL_FT = 0.02
SIZE_TOL_IN = 1e-4

DEFAULT_REQUIRED = {
    "dwv": {"drain_in": 3.0, "vent_in": 2.0},
    "water": {"cw_in": 0.75, "hw_in": 0.5},
    "hvac": {"exhaust_in": 6.0, "supply_in": None, "need_supply": False},
    "elec": {"need_circuits": True, "need_conduit": False},
}

_SIZE_SPECS = {
    "dwv": (
        ("drain_in", u"drain", u"DWV main"),
        ("vent_in", u"vent", u"DWV vent"),
    ),
    "water": (
        ("cw_in", u"CW", u"CW main"),
        ("hw_in", u"HW", u"HW main"),
    ),
    "hvac": (
        ("exhaust_in", u"exhaust", u"exhaust duct"),
        ("supply_in", u"supply", u"supply duct"),
    ),
}


class AuditDecision(object):
    """Audit decision and summary for one MEP discipline."""

    def __init__(self, discipline, label, action, reason,
                 existing_summary=u"", required_summary=u"",
                 can_tiein=False, element_ids=None, proposed_action=None):
        self.discipline = discipline
        self.label = label
        self.action = action
        self.reason = reason
        self.existing_summary = existing_summary
        self.required_summary = required_summary
        self.can_tiein = bool(can_tiein)
        self.element_ids = list(element_ids or [])
        self.proposed_action = proposed_action if proposed_action is not None else action

    def to_dict(self):
        return {
            "discipline": self.discipline,
            "label": self.label,
            "action": self.action,
            "reason": self.reason,
            "existing_summary": self.existing_summary,
            "required_summary": self.required_summary,
            "can_tiein": self.can_tiein,
            "element_ids": list(self.element_ids),
            "proposed_action": self.proposed_action,
        }

    def summary(self):
        return u"{0} [{1}]: {2}".format(self.label, self.action, self.reason)

    def __repr__(self):
        return "AuditDecision(discipline={0!r}, action={1!r}, can_tiein={2!r})".format(
            self.discipline, self.action, self.can_tiein)


def rect_equiv_diameter_in(width_in, height_in):
    """Huebscher equivalent circular duct diameter (inches) for rectangular duct."""
    w = float(width_in or 0.0)
    h = float(height_in or 0.0)
    if w <= 0.0 or h <= 0.0:
        return 0.0
    return 1.30 * ((w * h) ** 0.625) / ((w + h) ** 0.25)


def _opt_val(obj, key, default=None):
    if obj is None:
        return default
    if isinstance(obj, dict):
        return obj.get(key, default)
    return getattr(obj, key, default)


def _merge_required(required):
    src = required or {}
    out = {}
    for disc in DISCIPLINES:
        base = dict(DEFAULT_REQUIRED[disc])
        given = src.get(disc)
        if isinstance(given, dict):
            base.update(given)
        out[disc] = base
    return out


def required_from_calc(calc=None, opts=None):
    """Build required discipline minimums from plumbing calc and build options."""
    need_supply = bool(_opt_val(calc, "need_supply", False) or _opt_val(opts, "need_supply", False))
    need_conduit = bool(_opt_val(calc, "need_conduit", False) or _opt_val(opts, "need_conduit", False))
    need_circuits = bool(_opt_val(calc, "need_circuits", True))

    drain_in = _opt_val(calc, "sanitary_branch", None)
    if drain_in is None:
        drain_in = _opt_val(calc, "drain_in", DEFAULT_REQUIRED["dwv"]["drain_in"])
    vent_in = _opt_val(calc, "vent_branch", None)
    if vent_in is None:
        vent_in = _opt_val(calc, "vent_in", DEFAULT_REQUIRED["dwv"]["vent_in"])

    cw_in = _opt_val(calc, "cw_main", None)
    if cw_in is None:
        cw_in = _opt_val(calc, "cw_in", DEFAULT_REQUIRED["water"]["cw_in"])

    if isinstance(calc, dict) and "hw_main" in calc:
        hw_in = calc["hw_main"]
    elif isinstance(calc, dict) and "hw_in" in calc:
        hw_in = calc["hw_in"]
    else:
        hw_in = _opt_val(calc, "hw_main", _opt_val(calc, "hw_in", DEFAULT_REQUIRED["water"]["hw_in"]))

    exhaust_in = _opt_val(calc, "exhaust_in", DEFAULT_REQUIRED["hvac"]["exhaust_in"])
    supply_in = _opt_val(calc, "supply_in", None)
    if supply_in is None and need_supply:
        supply_in = 6.0

    return {
        "dwv": {"drain_in": float(drain_in), "vent_in": float(vent_in)},
        "water": {"cw_in": float(cw_in), "hw_in": float(hw_in) if hw_in is not None else None},
        "hvac": {
            "exhaust_in": float(exhaust_in),
            "supply_in": float(supply_in) if supply_in is not None else None,
            "need_supply": need_supply,
        },
        "elec": {"need_circuits": need_circuits, "need_conduit": need_conduit},
    }


def _fmt_size(inches):
    text = fmt_pipe(inches)
    return text if isinstance(text, type(u"")) else text.decode("utf-8")


def _format_sizes(data, specs, include_none=False):
    parts = []
    for key, short_name, _ in specs:
        val = data.get(key)
        if val is not None and (include_none or val > 0):
            parts.append(u"{0} {1}".format(_fmt_size(val), short_name))
    return u", ".join(parts)


def _summarize_existing(disc, ex):
    if not ex.get("present"):
        return u"none"
    if disc in ("dwv", "water"):
        text = _format_sizes(ex, _SIZE_SPECS[disc])
        return text or u"present (size unknown)"
    if disc == "hvac":
        bits = []
        size_text = _format_sizes(ex, _SIZE_SPECS["hvac"])
        if size_text:
            bits.append(size_text)
        if ex.get("has_fan"):
            bits.append(u"exhaust fan")
        if ex.get("has_grille"):
            bits.append(u"air terminal")
        return u", ".join(bits) or u"present"
    circuits = ex.get("circuits") or []
    bits = []
    if circuits:
        bits.append(u"{0} circuit(s)".format(len(circuits)))
        if ex.get("overloaded"):
            bits.append(u"overloaded")
        if ex.get("unassigned") or ex.get("has_panel") is False:
            bits.append(u"no panel")
        elif ex.get("has_panel"):
            bits.append(u"panel assigned")
    if ex.get("has_conduit"):
        bits.append(u"conduit")
    return u", ".join(bits) or u"present"


def _summarize_required(disc, req):
    if disc == "hvac":
        specs = [_SIZE_SPECS["hvac"][0]]
        if req.get("need_supply") and req.get("supply_in"):
            specs.append(_SIZE_SPECS["hvac"][1])
        return _format_sizes(req, specs) or u"6\" exhaust"
    if disc in ("dwv", "water"):
        return _format_sizes(req, _SIZE_SPECS[disc]) or u"standard"
    bits = []
    if req.get("need_circuits", True):
        bits.append(u"power circuit(s) with panel")
    if req.get("need_conduit"):
        bits.append(u"conduit")
    return u", ".join(bits) or u"none"


def _check_min_sizes(ex, req, specs):
    issues = []
    for key, _short_name, item_label in specs:
        req_val = req.get(key)
        ex_val = ex.get(key)
        if req_val is None or req_val <= 0 or ex_val is None:
            continue
        if float(ex_val) < float(req_val) - SIZE_TOL_IN:
            issues.append(u"Existing {0} is {1} ({2} required)".format(
                item_label, _fmt_size(ex_val), _fmt_size(req_val)))
    return issues


def _check_elec(ex, req):
    circuits = ex.get("circuits") or []
    overloaded = bool(ex.get("overloaded"))
    if not overloaded and circuits:
        overloaded = any(
            float(c.get("rating") or 0.0) > 0.0 and float(c.get("current") or 0.0) > float(c.get("rating") or 0.0) + 1e-6
            for c in circuits if isinstance(c, dict)
        )

    missing_panel = bool(ex.get("unassigned"))
    if not missing_panel and circuits:
        if ex.get("has_panel") is False:
            missing_panel = True
        elif any(isinstance(c, dict) and "panel" in c and not c.get("panel") for c in circuits):
            missing_panel = True
    elif not missing_panel and req.get("need_circuits", True):
        if ex.get("has_panel") is False and not ex.get("has_conduit"):
            missing_panel = True

    if overloaded and missing_panel:
        return [u"Existing circuit exceeds rating and lacks panel"]
    if overloaded:
        return [u"Existing circuit exceeds rating"]
    if missing_panel:
        return [u"Existing circuit lacks assigned panel"]
    return []


def _discipline_deficiencies(disc, ex, req):
    if disc in ("dwv", "water"):
        return _check_min_sizes(ex, req, _SIZE_SPECS[disc])
    if disc == "hvac":
        specs = [_SIZE_SPECS["hvac"][0]]
        if req.get("need_supply"):
            specs.append(_SIZE_SPECS["hvac"][1])
        return _check_min_sizes(ex, req, specs)
    return _check_elec(ex, req)


def decide_actions(existing, required, enabled=None):
    """Pure-Python decision engine returning {discipline: AuditDecision}."""
    existing_map = existing or {}
    req_map = _merge_required(required)
    decisions = {}

    for disc in DISCIPLINES:
        label = DISCIPLINE_LABELS[disc]
        ex = existing_map.get(disc) or {}
        req = req_map[disc]
        ids = list(ex.get("ids") or [])
        ex_sum = _summarize_existing(disc, ex)
        req_sum = _summarize_required(disc, req)

        if enabled is not None and not enabled.get(disc, True):
            decisions[disc] = AuditDecision(
                disc, label, ACTION_SKIP,
                u"{0} skipped by user option.".format(label),
                ex_sum, req_sum, can_tiein=False, element_ids=ids,
            )
            continue

        if not ex.get("present"):
            decisions[disc] = AuditDecision(
                disc, label, ACTION_ADD_NEW,
                u"No existing {0} found; new MVP system will be modeled.".format(label),
                ex_sum, req_sum, can_tiein=False, element_ids=ids,
            )
            continue

        clash = ex.get("clash")
        if clash:
            decisions[disc] = AuditDecision(
                disc, label, ACTION_PROPOSE_REBUILD,
                u"Blocking clash on existing {0}: {1}".format(label, clash),
                ex_sum, req_sum, can_tiein=False, element_ids=ids,
            )
            continue

        issues = _discipline_deficiencies(disc, ex, req)
        if issues:
            decisions[disc] = AuditDecision(
                disc, label, ACTION_PROPOSE_REBUILD,
                u"; ".join(issues),
                ex_sum, req_sum, can_tiein=False, element_ids=ids,
            )
            continue

        exact_matches = int(ex.get("exact_matches") or 0)
        unconnected = int(ex.get("unconnected") or 0)
        if disc in ("dwv", "water") and exact_matches > 0 and unconnected > 0:
            decisions[disc] = AuditDecision(
                disc, label, ACTION_CONNECT_EXACT,
                u"Exact matching open ends ({0} match(es), {1} unconnected) ready to connect; "
                u"keep existing sized mains ({2}).".format(exact_matches, unconnected, ex_sum),
                ex_sum, req_sum, can_tiein=True, element_ids=ids,
            )
            continue

        if disc == "elec":
            reason = u"Keep existing {0} (meets {1}) and tie in.".format(ex_sum, req_sum)
        else:
            reason = u"Keep existing {0} (>= {1} required) and tie in.".format(ex_sum, req_sum)
        decisions[disc] = AuditDecision(
            disc, label, ACTION_KEEP_TIEIN, reason,
            ex_sum, req_sum, can_tiein=True, element_ids=ids,
        )

    return decisions


# ---------------------------------------------------------------------------
# Revit scanning (all Revit imports kept inside functions for CPython offline use)
# ---------------------------------------------------------------------------
def _elem_connectors(elem):
    try:
        cm = elem.MEPModel.ConnectorManager
    except Exception:
        cm = getattr(elem, "ConnectorManager", None)
    if cm is None:
        return []
    try:
        return list(cm.Connectors)
    except Exception:
        return []


def _pipe_system_key(elem):
    from Autodesk.Revit.DB import BuiltInParameter

    mapping = {
        "Sanitary": ("dwv", "drain_in"),
        "Vent": ("dwv", "vent_in"),
        "DomesticColdWater": ("water", "cw_in"),
        "DomesticHotWater": ("water", "hw_in"),
    }
    for conn in _elem_connectors(elem):
        try:
            key = mapping.get(str(conn.PipeSystemType))
            if key is not None:
                return key
        except Exception:
            pass
    try:
        prm = elem.get_Parameter(BuiltInParameter.RBS_SYSTEM_CLASSIFICATION_PARAM)
        text = (prm.AsString() or "").lower() if prm is not None and prm.HasValue else ""
        if "sanitary" in text or "waste" in text:
            return ("dwv", "drain_in")
        if "vent" in text:
            return ("dwv", "vent_in")
        if "cold" in text:
            return ("water", "cw_in")
        if "hot" in text:
            return ("water", "hw_in")
    except Exception:
        pass
    return None


def _pipe_diameter_in(elem):
    from Autodesk.Revit.DB import BuiltInParameter

    try:
        prm = elem.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
        if prm is not None and prm.HasValue and prm.AsDouble() > 0:
            return round(prm.AsDouble() * 12.0, 3)
    except Exception:
        pass
    try:
        dia = getattr(elem, "Diameter", 0.0)
        if dia and dia > 0:
            return round(dia * 12.0, 3)
    except Exception:
        pass
    return None


def _duct_system_key(elem):
    from Autodesk.Revit.DB import BuiltInParameter

    for conn in _elem_connectors(elem):
        try:
            st = str(conn.DuctSystemType)
            if st == "ExhaustAir":
                return "exhaust_in"
            if st == "SupplyAir":
                return "supply_in"
        except Exception:
            pass
    try:
        prm = elem.get_Parameter(BuiltInParameter.RBS_SYSTEM_CLASSIFICATION_PARAM)
        text = (prm.AsString() or "").lower() if prm is not None and prm.HasValue else ""
        if "exhaust" in text:
            return "exhaust_in"
        if "supply" in text:
            return "supply_in"
    except Exception:
        pass
    return None


def _duct_diameter_in(elem):
    from Autodesk.Revit.DB import BuiltInParameter

    try:
        prm = elem.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
        if prm is not None and prm.HasValue and prm.AsDouble() > 0:
            return round(prm.AsDouble() * 12.0, 3)
    except Exception:
        pass
    try:
        wp = elem.get_Parameter(BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
        hp = elem.get_Parameter(BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
        if wp is not None and hp is not None and wp.HasValue and hp.HasValue:
            eq = rect_equiv_diameter_in(wp.AsDouble() * 12.0, hp.AsDouble() * 12.0)
            return round(eq, 3) if eq > 0 else None
    except Exception:
        pass
    return None


def _count_exact_matches(open_conns):
    """Count distinct pairs of unconnected connectors sharing origin and system."""
    if len(open_conns) < 2:
        return 0
    matched = set()
    tol2 = CONNECT_TOL_FT * CONNECT_TOL_FT
    for i, (eid_a, sys_a, pt_a) in enumerate(open_conns):
        if i in matched:
            continue
        for j in range(i + 1, len(open_conns)):
            if j in matched:
                continue
            eid_b, sys_b, pt_b = open_conns[j]
            if eid_a == eid_b:
                continue
            if sys_a and sys_b and sys_a != sys_b:
                continue
            dx = pt_a[0] - pt_b[0]
            dy = pt_a[1] - pt_b[1]
            dz = pt_a[2] - pt_b[2]
            if dx * dx + dy * dy + dz * dz <= tol2:
                matched.add(i)
                matched.add(j)
                break
    return len(matched) // 2


def scan_room_systems(doc, room, calc=None, opts=None):
    """Collect existing room MEP systems within the expanded bounding box and decide actions."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import (
        BoundingBoxIntersectsFilter,
        BuiltInCategory,
        ConnectorType,
        Domain,
        ElementMulticategoryFilter,
        FamilyInstance,
        FilteredElementCollector,
        Outline,
        XYZ,
    )
    from Autodesk.Revit.DB.Electrical import ElectricalSystemType
    from adarestroom import builder as B
    from adarestroom import track as TR

    box = room.get_BoundingBox(None)
    if box is None:
        raise ValueError(u"The room has no bounding box; existing systems cannot be audited.")

    ceiling_h = _opt_val(opts, "ceiling_h", DEFAULT_CEILING_IN)
    ceiling_h = float(DEFAULT_CEILING_IN if ceiling_h is None else ceiling_h)
    max_z = max(box.Max.Z, box.Min.Z + ceiling_h / 12.0) + BOX_PAD_ABOVE_CEILING_FT
    outline = Outline(
        XYZ(box.Min.X - BOX_PAD_XY_FT, box.Min.Y - BOX_PAD_XY_FT, box.Min.Z - BOX_PAD_BELOW_FT),
        XYZ(box.Max.X + BOX_PAD_XY_FT, box.Max.Y + BOX_PAD_XY_FT, max_z),
    )
    bbox_filter = BoundingBoxIntersectsFilter(outline)
    phase = TR.phase_of(room)

    dwv = {"present": False, "drain_in": None, "vent_in": None,
           "unconnected": 0, "exact_matches": 0, "clash": None, "ids": []}
    water = {"present": False, "cw_in": None, "hw_in": None,
             "unconnected": 0, "exact_matches": 0, "clash": None, "ids": []}
    hvac = {"present": False, "exhaust_in": None, "supply_in": None,
            "has_fan": False, "has_grille": False, "clash": None, "ids": []}
    elec = {"present": False, "circuits": [], "has_conduit": False,
            "has_panel": False, "overloaded": False, "unassigned": False,
            "clash": None, "ids": []}

    open_pipes = {"dwv": [], "water": []}

    # 1. Pipes & pipe fittings
    pipe_cats = List[BuiltInCategory]([
        BuiltInCategory.OST_PipeCurves,
        BuiltInCategory.OST_FlexPipeCurves,
        BuiltInCategory.OST_PipeFitting,
    ])
    for elem in (FilteredElementCollector(doc)
                 .WherePasses(ElementMulticategoryFilter(pipe_cats))
                 .WhereElementIsNotElementType()
                 .WherePasses(bbox_filter)):
        if not TR.stands(elem, phase):
            continue
        sys_info = _pipe_system_key(elem)
        if sys_info is None:
            continue
        disc, field = sys_info
        target = dwv if disc == "dwv" else water
        eid = B.eid_val(elem.Id)
        target["present"] = True
        target["ids"].append(eid)

        dia = _pipe_diameter_in(elem)
        if dia is not None and dia > 0:
            cur = target[field]
            target[field] = dia if cur is None else max(cur, dia)

        for conn in _elem_connectors(elem):
            try:
                if conn.Domain != Domain.DomainPiping or conn.ConnectorType == ConnectorType.Logical:
                    continue
                if not conn.IsConnected:
                    target["unconnected"] += 1
                    pt = conn.Origin
                    open_pipes[disc].append((eid, str(conn.PipeSystemType), (pt.X, pt.Y, pt.Z)))
            except Exception:
                pass

    # Include open piping connectors on plumbing fixtures inside the room for exact-match detection
    fixture_cats = List[BuiltInCategory]([BuiltInCategory.OST_PlumbingFixtures])
    for elem in (FilteredElementCollector(doc).OfClass(FamilyInstance)
                 .WherePasses(ElementMulticategoryFilter(fixture_cats))
                 .WherePasses(bbox_filter)):
        if not TR.stands(elem, phase):
            continue
        eid = B.eid_val(elem.Id)
        for conn in _elem_connectors(elem):
            try:
                if conn.Domain != Domain.DomainPiping or conn.ConnectorType == ConnectorType.Logical:
                    continue
                if conn.IsConnected:
                    continue
                pst = str(conn.PipeSystemType)
                pt = conn.Origin
                if pst in ("Sanitary", "Vent"):
                    open_pipes["dwv"].append((eid, pst, (pt.X, pt.Y, pt.Z)))
                elif pst in ("DomesticColdWater", "DomesticHotWater"):
                    open_pipes["water"].append((eid, pst, (pt.X, pt.Y, pt.Z)))
            except Exception:
                pass

    dwv["exact_matches"] = _count_exact_matches(open_pipes["dwv"])
    water["exact_matches"] = _count_exact_matches(open_pipes["water"])

    # 2. Ducts & HVAC terminals / fans
    duct_cats = List[BuiltInCategory]([
        BuiltInCategory.OST_DuctCurves,
        BuiltInCategory.OST_FlexDuctCurves,
        BuiltInCategory.OST_DuctTerminal,
    ])
    for elem in (FilteredElementCollector(doc)
                 .WherePasses(ElementMulticategoryFilter(duct_cats))
                 .WhereElementIsNotElementType()
                 .WherePasses(bbox_filter)):
        if not TR.stands(elem, phase):
            continue
        cat_id = B.eid_val(elem.Category.Id)
        eid = B.eid_val(elem.Id)
        if cat_id == int(BuiltInCategory.OST_DuctTerminal):
            hvac["has_grille"] = True
            hvac["present"] = True
            hvac["ids"].append(eid)
            continue
        field = _duct_system_key(elem)
        if field is None:
            continue
        hvac["present"] = True
        hvac["ids"].append(eid)
        dia = _duct_diameter_in(elem)
        if dia is not None and dia > 0:
            cur = hvac[field]
            hvac[field] = dia if cur is None else max(cur, dia)

    # 3. Conduits
    conduit_cats = List[BuiltInCategory]([
        BuiltInCategory.OST_Conduit,
        BuiltInCategory.OST_ConduitFitting,
    ])
    for elem in (FilteredElementCollector(doc)
                 .WherePasses(ElementMulticategoryFilter(conduit_cats))
                 .WhereElementIsNotElementType()
                 .WherePasses(bbox_filter)):
        if not TR.stands(elem, phase):
            continue
        elec["has_conduit"] = True
        elec["present"] = True
        elec["ids"].append(B.eid_val(elem.Id))

    # 4. Electrical circuits & mechanical fans inside the room
    mep_fam_cats = List[BuiltInCategory]([
        BuiltInCategory.OST_ElectricalFixtures,
        BuiltInCategory.OST_LightingFixtures,
        BuiltInCategory.OST_MechanicalEquipment,
        BuiltInCategory.OST_SpecialityEquipment,
    ])
    seen_circuits = set()
    for elem in (FilteredElementCollector(doc).OfClass(FamilyInstance)
                 .WherePasses(ElementMulticategoryFilter(mep_fam_cats))
                 .WherePasses(bbox_filter)):
        if elem.SuperComponent is not None or not TR.stands(elem, phase):
            continue
        eb = elem.get_BoundingBox(None)
        if eb is None:
            continue
        pt = XYZ((eb.Min.X + eb.Max.X) / 2.0, (eb.Min.Y + eb.Max.Y) / 2.0,
                 (box.Min.Z + box.Max.Z) / 2.0)
        if not room.IsPointInRoom(pt):
            continue

        eid = B.eid_val(elem.Id)
        cat_id = B.eid_val(elem.Category.Id)
        sym = elem.Symbol
        fam_name = u"{0}: {1}".format(sym.FamilyName, B.elem_name(sym)).lower()
        if cat_id == int(BuiltInCategory.OST_MechanicalEquipment) and any(
                w in fam_name for w in ("exhaust", "ventilator", "fan")):
            hvac["has_fan"] = True
            hvac["present"] = True
            hvac["ids"].append(eid)

        try:
            model = elem.MEPModel
            if model is not None:
                for system in model.GetElectricalSystems():
                    if system.SystemType != ElectricalSystemType.PowerCircuit:
                        continue
                    cid = B.eid_val(system.Id)
                    elec["present"] = True
                    if eid not in elec["ids"]:
                        elec["ids"].append(eid)
                    if cid in seen_circuits:
                        continue
                    seen_circuits.add(cid)
                    if cid not in elec["ids"]:
                        elec["ids"].append(cid)
                    has_panel = system.BaseEquipment is not None
                    rating = float(system.Rating or 0.0)
                    current = float(system.ApparentCurrent or 0.0)
                    number = system.CircuitNumber or u""
                    if system.PanelName:
                        number = u"{0} / {1}".format(system.PanelName, number or u"unnumbered")
                    elec["circuits"].append({
                        "id": cid,
                        "number": number,
                        "panel": has_panel,
                        "rating": rating,
                        "current": current,
                    })
        except Exception:
            pass

    if elec["circuits"]:
        elec["has_panel"] = all(c["panel"] for c in elec["circuits"])
        elec["unassigned"] = any(not c["panel"] for c in elec["circuits"])
        elec["overloaded"] = any(
            c["rating"] > 0.0 and c["current"] > c["rating"] + 1e-6 for c in elec["circuits"]
        )

    existing = {"dwv": dwv, "water": water, "hvac": hvac, "elec": elec}
    required = required_from_calc(calc, opts)
    enabled = _opt_val(opts, "enabled", None)
    return decide_actions(existing, required, enabled)
