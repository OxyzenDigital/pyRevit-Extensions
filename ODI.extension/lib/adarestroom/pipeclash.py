# -*- coding: utf-8 -*-
"""Backward-compatible wrapper delegating clearance checks to adarestroom.mepclash."""

from Autodesk.Revit.DB import BuiltInCategory, FilteredElementCollector, Transform
from Autodesk.Revit.DB.Plumbing import Pipe

from adarestroom import builder as B
from adarestroom import mepclash as MC

GAP = MC.GAP
WATER_INSULATION = MC.WATER_INSULATION
OBSTACLES = MC.OBSTACLES

_point = MC._point
_radius = MC._radius
_ends = MC._ends
_box = MC._box
_insulation = MC._insulation
_possibly_near = MC._possibly_near
_connected_ids = MC._connected_ids
_sources = MC._sources
check_detailed = MC.check_detailed
check = MC.check
clear_issue_markers = MC.clear_issue_markers
place_issue_markers = MC.place_issue_markers


def _boxes_near(first, second, padding):
    return all(first[1][i] + padding >= second[0][i] and
               second[1][i] + padding >= first[0][i] for i in range(3))


def _obstacle_checks(doc, ids, sources):
    elements = [doc.GetElement(i) for i in ids]
    fitting_category = int(BuiltInCategory.OST_PipeFitting)
    new = [e for e in elements if e is not None and
           (isinstance(e, Pipe) or (e.Category is not None and
                                    B.eid_val(e.Category.Id) == fitting_category))]
    boxes = []
    for element in new:
        pad = _insulation(doc, element)
        if isinstance(element, Pipe):
            pad = max(pad, WATER_INSULATION)
        boxes.append((element, _box(element, Transform.Identity), pad, _connected_ids(element)[0]))
    new_ids = set(B.eid_val(e.Id) for e in new)
    errors = []
    for source, transform, label in sources:
        host = source == doc
        for category in OBSTACLES:
            for other in FilteredElementCollector(source).OfCategory(category).WhereElementIsNotElementType():
                oid = B.eid_val(other.Id)
                other_box = _box(other, transform)
                other_pad = (_insulation(source, other) if category in
                             (BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_PipeAccessory) else 0.0)
                for element, box, pad, connected in boxes:
                    mid = B.eid_val(element.Id)
                    if host and (oid == mid or (oid in new_ids and oid < mid) or oid in connected):
                        continue
                    if _boxes_near(box, other_box, GAP + pad + other_pad):
                        errors.append(u'Possible clearance conflict: new element {0} and {1} {2} in {3}; '
                                      u'bounding boxes overlap within 1/4". Review before routing.'
                                      .format(mid, other.Category.Name, oid, label))
        for other in FilteredElementCollector(source).OfClass(Pipe):
            oid = B.eid_val(other.Id)
            if other.IsPlaceholder:
                continue
            other_box = _box(other, transform)
            pad = _insulation(source, other)
            if host and oid in new_ids:
                pad = max(pad, WATER_INSULATION)
            for element, box, own_pad, connected in boxes:
                if isinstance(element, Pipe):
                    continue
                mid = B.eid_val(element.Id)
                if host and (oid == mid or oid in connected):
                    continue
                if _boxes_near(box, other_box, GAP + own_pad + pad):
                    errors.append(u'Possible clearance conflict: new fitting {0} and pipe {1} in {2}; '
                                  u'bounding boxes overlap within 1/4". Review before routing.'
                                  .format(mid, oid, label))
    return errors
