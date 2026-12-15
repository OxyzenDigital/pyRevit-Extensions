# -*- coding: utf-8 -*-
"""Conservative 3D clearance checks and bounded elevation trials for MEP networks.

Checks newly created Pipe, Duct, Conduit, fitting, and ceiling MEP housing
elements against host and loaded-link MEP and structural obstacles, and
provides a reusable SubTransaction trial runner for elevation retries.
"""

import math

from System.Collections.Generic import List
from Autodesk.Revit.DB import (
    Arc,
    BuiltInCategory,
    BuiltInParameter,
    Color,
    CurveLoop,
    DirectShape,
    ElementId,
    FillPatternElement,
    FilteredElementCollector,
    Frame,
    GeometryCreationUtilities,
    GeometryObject,
    InsulationLiningBase,
    Line,
    OverrideGraphicSettings,
    RevitLinkInstance,
    SubTransaction,
    TransactionStatus,
    Transform,
    XYZ,
)
from Autodesk.Revit.DB.Electrical import Conduit
from Autodesk.Revit.DB.Mechanical import Duct
from Autodesk.Revit.DB.Plumbing import Pipe

from odishared import mepbudget as MB
from odishared import params as P

GAP = MB.GAP_IN / 12.0
WATER_INSULATION = MB.WATER_INSULATION / 12.0

OBSTACLES = (
    BuiltInCategory.OST_PipeFitting,
    BuiltInCategory.OST_PipeAccessory,
    BuiltInCategory.OST_FlexPipeCurves,
    BuiltInCategory.OST_DuctCurves,
    BuiltInCategory.OST_FlexDuctCurves,
    BuiltInCategory.OST_DuctFitting,
    BuiltInCategory.OST_DuctAccessory,
    BuiltInCategory.OST_DuctInsulations,
    BuiltInCategory.OST_Conduit,
    BuiltInCategory.OST_ConduitFitting,
    BuiltInCategory.OST_CableTray,
    BuiltInCategory.OST_CableTrayFitting,
    BuiltInCategory.OST_StructuralFraming,
    BuiltInCategory.OST_StructuralColumns,
    BuiltInCategory.OST_StructuralFoundation,
)

HOUSING_CATEGORIES = (
    BuiltInCategory.OST_LightingFixtures,
    BuiltInCategory.OST_MechanicalEquipment,
    BuiltInCategory.OST_DuctTerminal,
)

_CURVE_OBSTACLE_CATS = (
    BuiltInCategory.OST_DuctCurves,
    BuiltInCategory.OST_Conduit,
)

_INSULATED_OBSTACLE_CATS = (
    BuiltInCategory.OST_PipeFitting,
    BuiltInCategory.OST_PipeAccessory,
    BuiltInCategory.OST_DuctFitting,
    BuiltInCategory.OST_DuctAccessory,
)

_FITTING_CAT_IDS = set([
    int(BuiltInCategory.OST_PipeFitting),
    int(BuiltInCategory.OST_DuctFitting),
    int(BuiltInCategory.OST_ConduitFitting),
])

_HOUSING_CAT_IDS = set([int(c) for c in HOUSING_CATEGORIES])

_CONNECTED_FITTING_CAT_IDS = set([
    int(BuiltInCategory.OST_PipeFitting),
    int(BuiltInCategory.OST_PipeAccessory),
    int(BuiltInCategory.OST_DuctFitting),
    int(BuiltInCategory.OST_DuctAccessory),
    int(BuiltInCategory.OST_ConduitFitting),
    int(BuiltInCategory.OST_CableTrayFitting),
])

_WATER_SYSTEM_NAMES = ("DomesticColdWater", "DomesticHotWater")
_DWV_SYSTEM_NAMES = ("Sanitary", "Vent")


def _eid_val(eid):
    """Return integer ElementId value compatible with Revit 2024+ (.Value) and older (.IntegerValue)."""
    return eid.Value if hasattr(eid, "Value") else eid.IntegerValue


def _connectors(element):
    """Return list of Connector objects on an MEP element."""
    try:
        cm = element.MEPModel.ConnectorManager
    except Exception:
        cm = getattr(element, "ConnectorManager", None)
    return list(cm.Connectors) if cm is not None else []


def _elem_name(e):
    """Return a display name for a Revit element or symbol."""
    try:
        p = e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if p and p.HasValue:
            return p.AsString() or u""
    except Exception:
        pass
    try:
        return e.Name or u""
    except Exception:
        return u""


def _point(p):
    return (p.X, p.Y, p.Z)


def _cat_id(element):
    return _eid_val(element.Category.Id) if element.Category is not None else None


def _cat_name(element):
    if element.Category is not None and element.Category.Name:
        return element.Category.Name
    return u"element"


def _double_param(element, bip):
    try:
        p = element.get_Parameter(bip)
        if p is not None and p.HasValue:
            val = p.AsDouble()
            if val > 0.0:
                return val
    except Exception:
        pass
    return None


def _pipe_role(pipe):
    role = P.get_text(pipe, P.ITEM_KEY)
    if role:
        return role
    try:
        p = pipe.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        txt = (p.AsString() if p is not None and p.HasValue else None) or u""
        for part in txt.split("|"):
            if part.startswith("ROLE="):
                return part.split("=", 1)[1]
    except Exception:
        pass
    return u""


def _is_water_pipe(doc, pipe):
    """Return True when pipe belongs to Domestic Cold/Hot Water (never DWV)."""
    if not isinstance(pipe, Pipe):
        return False
    role = _pipe_role(pipe)
    if role.startswith("sup_"):
        return True
    if role.startswith("dwv_"):
        return False
    ms = getattr(pipe, "MEPSystem", None)
    if ms is not None:
        st = doc.GetElement(ms.GetTypeId()) if hasattr(ms, "GetTypeId") else None
        cls_name = str(getattr(st, "SystemClassification", ""))
        if cls_name in _WATER_SYSTEM_NAMES:
            return True
        if cls_name in _DWV_SYSTEM_NAMES:
            return False
        sys_type = str(getattr(ms, "SystemType", ""))
        if sys_type in _WATER_SYSTEM_NAMES:
            return True
        if sys_type in _DWV_SYSTEM_NAMES:
            return False
    for c in _connectors(pipe):
        try:
            pst = str(c.PipeSystemType)
            if pst in _WATER_SYSTEM_NAMES:
                return True
            if pst in _DWV_SYSTEM_NAMES:
                return False
        except Exception:
            pass
    try:
        p = pipe.get_Parameter(BuiltInParameter.RBS_PIPING_SYSTEM_TYPE_PARAM)
        if p is not None and p.HasValue:
            st = doc.GetElement(p.AsElementId())
            cls_name = str(getattr(st, "SystemClassification", ""))
            if cls_name in _WATER_SYSTEM_NAMES:
                return True
            if cls_name in _DWV_SYSTEM_NAMES:
                return False
    except Exception:
        pass
    try:
        p = pipe.get_Parameter(BuiltInParameter.RBS_SYSTEM_CLASSIFICATION_PARAM)
        if p is not None and p.HasValue:
            txt = (p.AsString() or "").lower()
            if "domestic cold water" in txt or "domestic hot water" in txt:
                return True
    except Exception:
        pass
    return False


def _insulation(doc, element):
    if element is None or isinstance(element, Conduit):
        return 0.0
    if hasattr(InsulationLiningBase, "IsValidHostForInsulation"):
        try:
            if not InsulationLiningBase.IsValidHostForInsulation(doc, element.Id):
                return 0.0
        except Exception as ex:
            if (type(ex).__name__ == "ArgumentException"
                    or u"valid host for insulation" in u"{0}".format(ex).lower()):
                return 0.0
            raise
    try:
        insul_ids = InsulationLiningBase.GetInsulationIds(doc, element.Id)
    except Exception as ex:
        if u"valid host for insulation" in u"{0}".format(ex).lower():
            return 0.0
        raise
    insulation = [doc.GetElement(i) for i in insul_ids]
    if any(x is None for x in insulation):
        raise ValueError(u"Element {0} has inaccessible insulation.".format(_eid_val(element.Id)))
    return max([x.Thickness for x in insulation] or [0.0])


def _is_round_duct(duct):
    if _double_param(duct, BuiltInParameter.RBS_CURVE_DIAMETER_PARAM) is not None:
        return True
    try:
        return getattr(duct, "Diameter", 0.0) > 0.0
    except Exception:
        return False


def _pipe_radius(doc, pipe, minimum_insulation=0.0):
    segment = pipe.PipeSegment
    sizes = [] if segment is None else [s for s in segment.GetSizes() if abs(s.NominalDiameter - pipe.Diameter) < 1e-5]
    if not sizes or sizes[0].OuterDiameter <= 0:
        raise ValueError(u"Pipe {0} has no reliable outside diameter.".format(_eid_val(pipe.Id)))
    return sizes[0].OuterDiameter / 2.0 + max(minimum_insulation, _insulation(doc, pipe))


def _duct_radius(doc, duct):
    dia = _double_param(duct, BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
    if dia is None:
        try:
            d = getattr(duct, "Diameter", 0.0)
            if d > 0.0:
                dia = d
        except Exception:
            dia = None
    if dia is not None:
        base = dia / 2.0
    else:
        w = _double_param(duct, BuiltInParameter.RBS_CURVE_WIDTH_PARAM)
        h = _double_param(duct, BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)
        if w is None or h is None:
            try:
                w = w or getattr(duct, "Width", 0.0)
                h = h or getattr(duct, "Height", 0.0)
            except Exception:
                w, h = 0.0, 0.0
        if not w or not h or w <= 0.0 or h <= 0.0:
            raise ValueError(u"Duct {0} has no reliable dimensions.".format(_eid_val(duct.Id)))
        base = 0.5 * min(w, h)
    return base + _insulation(doc, duct)


def _conduit_radius(conduit):
    for bip in (BuiltInParameter.RBS_CONDUIT_OUTER_DIAM_PARAM, BuiltInParameter.RBS_CONDUIT_DIAMETER_PARAM):
        dia = _double_param(conduit, bip)
        if dia is not None:
            return dia / 2.0
    try:
        d = getattr(conduit, "Diameter", 0.0)
        if d > 0.0:
            return d / 2.0
    except Exception:
        pass
    raise ValueError(u"Conduit {0} has no reliable outside diameter.".format(_eid_val(conduit.Id)))


def _radius(doc, element, minimum_insulation=0.0):
    if isinstance(element, Pipe):
        return _pipe_radius(doc, element, minimum_insulation)
    if isinstance(element, Duct):
        return _duct_radius(doc, element)
    if isinstance(element, Conduit):
        return _conduit_radius(element)
    raise ValueError(u"Element {0} is not a linear MEP curve.".format(_eid_val(element.Id)))


def _ends(element, transform):
    location = element.Location
    curve = location.Curve if location is not None else None
    if not isinstance(curve, Line):
        return None
    return tuple(_point(transform.OfPoint(curve.GetEndPoint(i))) for i in (0, 1))


def _box(element, transform):
    box = element.get_BoundingBox(None)
    if box is None:
        return None
    tr = transform.Multiply(box.Transform)
    points = [_point(tr.OfPoint(XYZ(x, y, z))) for x in (box.Min.X, box.Max.X)
              for y in (box.Min.Y, box.Max.Y) for z in (box.Min.Z, box.Max.Z)]
    return tuple(min(p[i] for p in points) for i in range(3)), tuple(max(p[i] for p in points) for i in range(3))


def _boxes_near(first, second, padding):
    return all(first[1][i] + padding >= second[0][i] and
               second[1][i] + padding >= first[0][i] for i in range(3))


def _box_gap(first, second):
    return max([max(second[0][i] - first[1][i], first[0][i] - second[1][i], 0.0) for i in range(3)])


def _boxes_midpoint(box_a, box_b):
    """Return midpoint between two axis-aligned boxes (intersection or closest-gap center)."""
    return tuple(
        0.5 * (max(box_a[0][i], box_b[0][i]) + min(box_a[1][i], box_b[1][i]))
        for i in range(3)
    )


def _possibly_near(ends, radius, box, padding):
    lo, hi = box
    return all(max(ends[0][i], ends[1][i]) + radius + GAP + padding >= lo[i] and
               min(ends[0][i], ends[1][i]) - radius - GAP - padding <= hi[i] for i in range(3))


def _connected_ids(element):
    out, fittings = {}, {}
    for c in _connectors(element):
        for ref in c.AllRefs:
            if ref.Owner is not None and ref.Owner.Id != element.Id and c.IsConnectedTo(ref):
                owner = ref.Owner
                oid = _eid_val(owner.Id)
                out.setdefault(oid, []).append(_point(c.Origin))
                if owner.Category is not None and _eid_val(owner.Category.Id) in _CONNECTED_FITTING_CAT_IDS:
                    fittings.setdefault(oid, []).append(_point(c.Origin))
    return out, fittings


def _sources(doc, transform, chain):
    yield doc, transform, u"host" if not chain else doc.Title
    for link in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
        linked = link.GetLinkDocument()
        if linked is None:
            raise ValueError(u"An unloaded Revit link prevents MEP clearance checking.")
        if linked in chain or linked == doc:
            raise ValueError(u"A circular Revit link prevents MEP clearance checking.")
        for source in _sources(linked, transform.Multiply(link.GetTotalTransform()), chain + [doc]):
            yield source


def _curve_kind(element):
    if isinstance(element, Pipe):
        return u"pipe"
    if isinstance(element, Duct):
        return u"duct"
    if isinstance(element, Conduit):
        return u"conduit"
    return u"element"


def _new_label(element):
    if isinstance(element, (Pipe, Duct, Conduit)):
        return _curve_kind(element)
    if _cat_id(element) in _FITTING_CAT_IDS:
        return u"fitting"
    return _cat_name(element).lower()


def _issue(elem_id, other_cat, other_id, source, clearance_in, required_in, message, pt=None):
    return {
        "elem_id": elem_id,
        "other_cat": other_cat,
        "other_id": other_id,
        "source": source,
        "clearance_in": clearance_in,
        "required_in": required_in,
        "message": message,
        "pt": pt,
    }


def _shares_fitting(mine_refs, other_refs):
    return bool(set(mine_refs[1]) & set(other_refs[1]))


def _curve_pad(doc, element, is_new_host, minimum_water_insulation):
    if isinstance(element, Conduit):
        return 0.0
    insul = _insulation(doc, element)
    if isinstance(element, Pipe) and is_new_host and _is_water_pipe(doc, element):
        return max(insul, minimum_water_insulation)
    return insul


def _check_curve_pairs(doc, new_curves, new_ids, sources, minimum_water_insulation):
    issues = []
    reported = set()
    for source, transform, label in sources:
        host = source == doc
        for cls in (Pipe, Duct, Conduit):
            for other in FilteredElementCollector(source).OfClass(cls):
                if getattr(other, "IsPlaceholder", False):
                    continue
                other_id = _eid_val(other.Id)
                box = _box(other, transform)
                if box is None:
                    continue
                is_new_host = host and other_id in new_ids
                other_water = isinstance(other, Pipe) and _is_water_pipe(source, other)
                min_insul = minimum_water_insulation if (is_new_host and other_water) else 0.0
                pad = _curve_pad(source, other, is_new_host, minimum_water_insulation)
                nearby = [
                    item for item in new_curves
                    if (not is_new_host or item["id"] < other_id)
                    and _possibly_near(item["ends"], item["radius"], box, pad)
                ]
                if not nearby:
                    continue
                ends = _ends(other, transform)
                if ends is None:
                    raise ValueError(
                        u"Curved {0} {1} in {2} is near the new MEP network; review its clearance."
                        .format(_curve_kind(other), other_id, label)
                    )
                other_radius = _radius(source, other, min_insul)
                other_refs = _connected_ids(other) if host else ({}, {})
                other_kind = _curve_kind(other)
                other_cat = _cat_name(other)
                for item in nearby:
                    mine = item["ends"]
                    both_water_pipes = item["is_water"] and other_water
                    extra_gap = 0.0 if both_water_pipes else GAP
                    required = item["radius"] + other_radius + extra_gap
                    direct, mine_fittings = item["refs"]
                    other_direct, other_fittings = other_refs
                    connections = []
                    if host:
                        if other_id in direct and item["id"] in other_direct:
                            connections.append((direct[other_id], other_direct[item["id"]]))
                        for fitting in set(mine_fittings) & set(other_fittings):
                            connections.append((mine_fittings[fitting], other_fittings[fitting]))
                    if any(MB.joint_clearance_ok(mine, ends, a, b, required) for a, b in connections):
                        continue
                    distance, p1, p2 = MB.segment_closest(mine[0], mine[1], ends[0], ends[1])
                    if distance < required - 1e-6:
                        pt = ((p1[0] + p2[0]) / 2.0, (p1[1] + p2[1]) / 2.0, (p1[2] + p2[2]) / 2.0)
                        msg = u'New {0} {1} and {2} {3} in {4}: {5:.3f}" centre spacing; {6:.3f}" required.'.format(
                            item["kind"], item["id"], other_kind, other_id, label,
                            distance * 12.0, required * 12.0
                        )
                        issues.append(_issue(
                            item["id"], other_cat, other_id, label,
                            distance * 12.0, required * 12.0, msg, pt=pt
                        ))
                        reported.add((item["id"], other_id, label))
    return issues, reported


def _obstacle_checks(doc, box_items, new_ids, new_curve_ids, sources, minimum_water_insulation, reported_pairs=()):
    issues = []
    reported_pairs = set(reported_pairs)
    for source, transform, label in sources:
        host = source == doc
        for category in OBSTACLES:
            if category in _CURVE_OBSTACLE_CATS:
                continue
            for other in FilteredElementCollector(source).OfCategory(category).WhereElementIsNotElementType():
                if getattr(other, "IsPlaceholder", False):
                    continue
                oid = _eid_val(other.Id)
                other_box = _box(other, transform)
                if other_box is None:
                    continue
                other_pad = _insulation(source, other) if category in _INSULATED_OBSTACLE_CATS else 0.0
                host_eid = getattr(other, "HostElementId", None) if category == BuiltInCategory.OST_DuctInsulations else None
                host_eid_val = _eid_val(host_eid) if host_eid is not None else None
                other_cat = _cat_name(other)
                for item in box_items:
                    mid = item["id"]
                    if host and (oid in new_ids or oid in item["direct"]):
                        continue
                    if host and host_eid_val is not None and (
                            host_eid_val == mid or host_eid_val in item["direct"] or host_eid_val in new_curve_ids):
                        continue
                    padding = GAP + item["pad"] + other_pad
                    if _boxes_near(item["box"], other_box, padding):
                        gap_in = _box_gap(item["box"], other_box) * 12.0
                        msg = (u'Possible clearance conflict: new {0} {1} and {2} {3} in {4}; '
                               u'bounding boxes overlap within 1/4". Review before routing.'
                               .format(item["label"], mid, other_cat, oid, label))
                        issues.append(_issue(
                            mid, other_cat, oid, label, gap_in, padding * 12.0, msg,
                            pt=_boxes_midpoint(item["box"], other_box)
                        ))
        for cls in (Pipe, Duct, Conduit):
            for other in FilteredElementCollector(source).OfClass(cls):
                if getattr(other, "IsPlaceholder", False):
                    continue
                oid = _eid_val(other.Id)
                other_box = _box(other, transform)
                if other_box is None:
                    continue
                is_new_host = host and oid in new_ids
                pad = _curve_pad(source, other, is_new_host, minimum_water_insulation)
                other_refs = _connected_ids(other) if host else ({}, {})
                other_cat = _cat_name(other)
                other_kind = _curve_kind(other)
                other_is_round = not isinstance(other, Duct) or _is_round_duct(other)
                for item in box_items:
                    if item["is_round_curve"] and other_is_round:
                        continue
                    mid = item["id"]
                    if (mid, oid, label) in reported_pairs or (oid, mid, label) in reported_pairs:
                        continue
                    if host and (oid in new_ids or oid in item["direct"]):
                        continue
                    if host and _shares_fitting(item["refs"], other_refs):
                        continue
                    padding = GAP + item["pad"] + pad
                    if _boxes_near(item["box"], other_box, padding):
                        gap_in = _box_gap(item["box"], other_box) * 12.0
                        msg = (u'Possible clearance conflict: new {0} {1} and {2} {3} in {4}; '
                               u'bounding boxes overlap within 1/4". Review before routing.'
                               .format(item["label"], mid, other_kind, oid, label))
                        issues.append(_issue(
                            mid, other_cat, oid, label, gap_in, padding * 12.0, msg,
                            pt=_boxes_midpoint(item["box"], other_box)
                        ))
        for category in HOUSING_CATEGORIES:
            for other in FilteredElementCollector(source).OfCategory(category).WhereElementIsNotElementType():
                oid = _eid_val(other.Id)
                other_box = _box(other, transform)
                if other_box is None:
                    continue
                other_cat = _cat_name(other)
                for item in box_items:
                    mid = item["id"]
                    if host and (oid in new_ids or oid in item["direct"]):
                        continue
                    padding = GAP + item["pad"]
                    if _boxes_near(item["box"], other_box, padding):
                        gap_in = _box_gap(item["box"], other_box) * 12.0
                        msg = (u'Possible clearance conflict: new {0} {1} and {2} {3} in {4}; '
                               u'bounding boxes overlap within 1/4". Review before routing.'
                               .format(item["label"], mid, other_cat, oid, label))
                        issues.append(_issue(
                            mid, other_cat, oid, label, gap_in, padding * 12.0, msg,
                            pt=_boxes_midpoint(item["box"], other_box)
                        ))
    return issues


def check_detailed(doc, ids, minimum_water_insulation=WATER_INSULATION):
    """Return structured clearance conflict dicts for newly created MEP elements."""
    elements = [doc.GetElement(i) for i in ids]
    new_curves, box_items = [], []
    new_ids, new_curve_ids = set(), set()

    for element in elements:
        if element is None or getattr(element, "IsPlaceholder", False):
            continue
        cid = _cat_id(element)
        is_curve = isinstance(element, (Pipe, Duct, Conduit))
        is_fitting = cid in _FITTING_CAT_IDS
        is_housing = cid in _HOUSING_CAT_IDS
        if not (is_curve or is_fitting or is_housing):
            continue
        eid = _eid_val(element.Id)
        new_ids.add(eid)
        refs = _connected_ids(element)
        box = _box(element, Transform.Identity)

        if is_curve:
            new_curve_ids.add(eid)
            ends = _ends(element, Transform.Identity)
            if ends is None:
                raise ValueError(
                    u"New {0} {1} is not straight; clearance cannot be verified."
                    .format(_curve_kind(element), eid)
                )
            is_water = isinstance(element, Pipe) and _is_water_pipe(doc, element)
            min_insul = minimum_water_insulation if is_water else 0.0
            radius = _radius(doc, element, min_insul)
            pad = _curve_pad(doc, element, True, minimum_water_insulation)
            is_round = not isinstance(element, Duct) or _is_round_duct(element)
            new_curves.append({
                "elem": element,
                "id": eid,
                "kind": _curve_kind(element),
                "ends": ends,
                "radius": radius,
                "refs": refs,
                "is_water": is_water,
            })
            if box is not None:
                box_items.append({
                    "elem": element,
                    "id": eid,
                    "label": _new_label(element),
                    "box": box,
                    "pad": pad,
                    "refs": refs,
                    "direct": refs[0],
                    "is_round_curve": is_round,
                })
        else:
            if box is None:
                continue
            pad = _insulation(doc, element) if is_fitting else 0.0
            box_items.append({
                "elem": element,
                "id": eid,
                "label": _new_label(element),
                "box": box,
                "pad": pad,
                "refs": refs,
                "direct": refs[0],
                "is_round_curve": False,
            })

    if not new_ids:
        raise ValueError(u"No new MEP elements are available for clearance checking.")

    sources = list(_sources(doc, Transform.Identity, []))
    issues, reported_pairs = ([], set())
    if new_curves:
        issues, reported_pairs = _check_curve_pairs(doc, new_curves, new_ids, sources, minimum_water_insulation)
    issues.extend(_obstacle_checks(doc, box_items, new_ids, new_curve_ids, sources,
                                   minimum_water_insulation, reported_pairs))
    return issues


def check(doc, ids, minimum_water_insulation=WATER_INSULATION):
    """Return clearance conflict messages between new MEP elements and host/loaded-linked obstacles."""
    return [d["message"] for d in check_detailed(doc, ids, minimum_water_insulation=minimum_water_insulation)]


def run_elevation_trials(doc, offsets, build_fn, label=u"MEP routing"):
    """Try bounded elevation offsets in rollbackable SubTransactions; commit the first clash-free build.

    build_fn(offset) must return a dict (optionally containing 'clashes' as a
    list of conflict messages) or raise on fatal build failure. If 'clashes' is
    non-empty, the trial rolls back and the next offset is attempted.
    """
    attempts = []
    for offset in offsets:
        trial = SubTransaction(doc)
        if trial.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start a {0} trial.".format(label))
        try:
            result = build_fn(offset)
            clashes = (result.get("clashes") or []) if isinstance(result, dict) else []
            if clashes:
                attempts.append(u'{0:g}" offset: {1}'.format(offset, u"; ".join(clashes)))
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back a conflicting {0} trial.".format(label))
                continue
            if trial.Commit() != TransactionStatus.Committed:
                raise RuntimeError(u"Could not commit the {0} trial.".format(label))
            if isinstance(result, dict):
                result.setdefault("offset", offset)
            return result
        except Exception as ex:
            if trial.GetStatus() == TransactionStatus.Started:
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back {0} trial after: {1}".format(label, ex))
            raise
    raise ValueError(
        u"{0} not built: no tested elevation cleared the reported conflicts. {1}"
        .format(label, u" | ".join(attempts))
    )


dedupe_issues = MB.dedupe_issues


def _solid_fill_pattern_id(doc):
    """Return the ElementId of the Solid Fill pattern in doc, or None."""
    try:
        for fpe in FilteredElementCollector(doc).OfClass(FillPatternElement):
            fp = fpe.GetFillPattern()
            if fp is not None and getattr(fp, "IsSolidFill", False):
                return fpe.Id
    except Exception:
        pass
    return None


def _issue_marker_ogs(doc):
    """Build red OverrideGraphicSettings for MEP issue marker spheres."""
    try:
        red = Color(220, 38, 38)
        ogs = OverrideGraphicSettings()
        ogs.SetProjectionLineColor(red)
        ogs.SetCutLineColor(red)
        solid_id = _solid_fill_pattern_id(doc)
        if solid_id is not None:
            ogs.SetSurfaceForegroundPatternId(solid_id)
            ogs.SetSurfaceForegroundPatternColor(red)
            ogs.SetCutForegroundPatternId(solid_id)
            ogs.SetCutForegroundPatternColor(red)
        return ogs
    except Exception:
        return None


def clear_issue_markers(doc, rids=None):
    """Delete DirectShape MEP issue markers (optionally filtered by restroom IDs) in caller's transaction."""
    rid_filter = set(r for r in rids if r) if rids is not None else None
    ids = []
    col = (
        FilteredElementCollector(doc)
        .OfCategory(BuiltInCategory.OST_GenericModel)
        .OfClass(DirectShape)
    )
    for ds in col:
        is_marker = (
            getattr(ds, "ApplicationDataId", None) == "mep_issue"
            or P.get_text(ds, P.ITEM_KEY) == "mep_issue"
        )
        if not is_marker:
            continue
        if rid_filter is not None and P.get_text(ds, P.RESTROOM_ID) not in rid_filter:
            continue
        ids.append(ds.Id)
    if not ids:
        return 0
    doc.Delete(List[ElementId](ids))
    return len(ids)


def place_issue_markers(doc, issues, rid=None, radius_in=2.5, unit_id=None, unit_name=None):
    """Place 3D red DirectShape sphere markers for deduped MEP clash issues in caller's transaction."""
    groups = MB.dedupe_issues(issues)
    if not groups:
        return []
    r = float(radius_in) / 12.0
    cat_id = ElementId(BuiltInCategory.OST_GenericModel)
    active_view = getattr(doc, "ActiveView", None)
    ogs = _issue_marker_ogs(doc) if active_view is not None else None
    created = []
    for g in groups:
        pt = XYZ(*g["pt"])
        p_bot = XYZ(pt.X, pt.Y, pt.Z - r)
        p_top = XYZ(pt.X, pt.Y, pt.Z + r)
        p_mid = XYZ(pt.X + r, pt.Y, pt.Z)
        arc = Arc.Create(p_bot, p_top, p_mid)
        line = Line.CreateBound(p_top, p_bot)
        loop = CurveLoop()
        loop.Append(arc)
        loop.Append(line)
        frame = Frame(pt, XYZ.BasisX, XYZ.BasisY, XYZ.BasisZ)
        solid = GeometryCreationUtilities.CreateRevolvedGeometry(
            frame, List[CurveLoop]([loop]), 0.0, 2.0 * math.pi
        )
        ds = DirectShape.CreateElement(doc, cat_id)
        ds.ApplicationId = "ODI"
        ds.ApplicationDataId = "mep_issue"
        ds.SetShape(List[GeometryObject]([solid]))
        try:
            ds.Name = u"ODI - MEP Issue"
        except Exception:
            pass
        try:
            comment_p = ds.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
            if comment_p is not None and not comment_p.IsReadOnly:
                comment_p.Set(u" | ".join(g["messages"]))
        except Exception:
            pass
        try:
            P.stamp(ds, u"mep_issue", u"ODI MEP")
            if rid:
                P.set_value(ds, P.RESTROOM_ID, rid)
            if unit_id:
                P.stamp_unit(ds, unit_id, unit_name)
        except Exception:
            pass
        if active_view is not None and ogs is not None:
            try:
                active_view.SetElementOverrides(ds.Id, ogs)
            except Exception:
                pass
        created.append(ds.Id)
    return created
