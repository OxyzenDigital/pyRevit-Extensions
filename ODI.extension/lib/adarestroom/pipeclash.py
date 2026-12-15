# -*- coding: utf-8 -*-
"""Conservative clearance checks for newly built restroom water networks."""

from Autodesk.Revit.DB import BuiltInCategory, FilteredElementCollector, InsulationLiningBase, Line, RevitLinkInstance, Transform, XYZ
from Autodesk.Revit.DB.Plumbing import Pipe

from adarestroom import builder as B
from adarestroom import dwv as D
from adarestroom import pipegraph as G
from adarestroom import supplymath as S

GAP = 0.25 / 12.0
WATER_INSULATION = S.WATER_INSULATION / 12.0
OBSTACLES = (
    BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_PipeAccessory,
    BuiltInCategory.OST_FlexPipeCurves, BuiltInCategory.OST_DuctCurves,
    BuiltInCategory.OST_FlexDuctCurves, BuiltInCategory.OST_DuctFitting,
    BuiltInCategory.OST_DuctAccessory, BuiltInCategory.OST_DuctInsulations,
    BuiltInCategory.OST_Conduit, BuiltInCategory.OST_ConduitFitting,
    BuiltInCategory.OST_CableTray, BuiltInCategory.OST_CableTrayFitting,
    BuiltInCategory.OST_StructuralFraming, BuiltInCategory.OST_StructuralColumns,
)


def _point(p):
    return (p.X, p.Y, p.Z)


def _radius(doc, pipe, minimum_insulation=0.0):
    segment = pipe.PipeSegment
    sizes = [] if segment is None else [s for s in segment.GetSizes() if abs(s.NominalDiameter - pipe.Diameter) < 1e-5]
    if not sizes or sizes[0].OuterDiameter <= 0:
        raise ValueError(u"Pipe {0} has no reliable outside diameter.".format(B.eid_val(pipe.Id)))
    insulation = [doc.GetElement(i) for i in InsulationLiningBase.GetInsulationIds(doc, pipe.Id)]
    if any(x is None for x in insulation):
        raise ValueError(u"Pipe {0} has inaccessible insulation.".format(B.eid_val(pipe.Id)))
    return sizes[0].OuterDiameter / 2.0 + max([minimum_insulation] + [x.Thickness for x in insulation])


def _ends(pipe, transform):
    location = pipe.Location
    curve = location.Curve if location is not None else None
    if not isinstance(curve, Line):
        return None
    return tuple(_point(transform.OfPoint(curve.GetEndPoint(i))) for i in (0, 1))


def _box(element, transform):
    box = element.get_BoundingBox(None)
    if box is None:
        raise ValueError(u"Element {0} has no bounding box for clash checking.".format(B.eid_val(element.Id)))
    tr = transform.Multiply(box.Transform)
    points = [_point(tr.OfPoint(XYZ(x, y, z))) for x in (box.Min.X, box.Max.X)
              for y in (box.Min.Y, box.Max.Y) for z in (box.Min.Z, box.Max.Z)]
    return tuple(min(p[i] for p in points) for i in range(3)), tuple(max(p[i] for p in points) for i in range(3))


def _boxes_near(first, second, padding):
    return all(first[1][i] + padding >= second[0][i] and
               second[1][i] + padding >= first[0][i] for i in range(3))


def _insulation(doc, element):
    insulation = [doc.GetElement(i) for i in InsulationLiningBase.GetInsulationIds(doc, element.Id)]
    if any(x is None for x in insulation):
        raise ValueError(u"Element {0} has inaccessible insulation.".format(B.eid_val(element.Id)))
    return max([x.Thickness for x in insulation] or [0.0])


def _possibly_near(ends, radius, box, padding):
    lo, hi = box
    return all(max(ends[0][i], ends[1][i]) + radius + GAP + padding >= lo[i] and
               min(ends[0][i], ends[1][i]) - radius - GAP - padding <= hi[i] for i in range(3))


def _connected_ids(pipe):
    out, fittings = {}, {}
    for c in D._connectors(pipe):
        for ref in c.AllRefs:
            if ref.Owner is not None and ref.Owner.Id != pipe.Id and c.IsConnectedTo(ref):
                owner = ref.Owner
                oid = B.eid_val(owner.Id)
                out.setdefault(oid, []).append(_point(c.Origin))
                if owner.Category is not None and B.eid_val(owner.Category.Id) in (
                        int(BuiltInCategory.OST_PipeFitting), int(BuiltInCategory.OST_PipeAccessory)):
                    fittings.setdefault(oid, []).append(_point(c.Origin))
    return out, fittings


def _sources(doc, transform, chain):
    yield doc, transform, u"host" if not chain else doc.Title
    for link in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
        linked = link.GetLinkDocument()
        if linked is None:
            raise ValueError(u"An unloaded Revit link prevents water pipe clearance checking.")
        if linked in chain or linked == doc:
            raise ValueError(u"A circular Revit link prevents water pipe clearance checking.")
        for source in _sources(linked, transform.Multiply(link.GetTotalTransform()), chain + [doc]):
            yield source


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


def check(doc, ids):
    """Return clashes between new water pipes and host/loaded-linked pipes. Raises when checking is impossible."""
    pipes = [doc.GetElement(i) for i in ids]
    pipes = [p for p in pipes if isinstance(p, Pipe)]
    if not pipes:
        raise ValueError(u"No new water pipes are available for clearance checking.")
    new = []
    for pipe in pipes:
        ends = _ends(pipe, Transform.Identity)
        if ends is None:
            raise ValueError(u"New pipe {0} is not straight; clearance cannot be verified.".format(B.eid_val(pipe.Id)))
        new.append((pipe, ends, _radius(doc, pipe, WATER_INSULATION), _connected_ids(pipe)))
    new_ids = set(B.eid_val(p.Id) for p in pipes)
    errors = []
    sources = list(_sources(doc, Transform.Identity, []))
    for source, transform, label in sources:
        for other in FilteredElementCollector(source).OfClass(Pipe):
            if other.IsPlaceholder:
                continue
            other_id = B.eid_val(other.Id)
            host = source == doc
            box = _box(other, transform)
            insulation = [source.GetElement(i) for i in InsulationLiningBase.GetInsulationIds(source, other.Id)]
            if any(x is None for x in insulation):
                raise ValueError(u"Pipe {0} in {1} has inaccessible insulation.".format(other_id, label))
            pad = max([x.Thickness for x in insulation] or [0.0])
            if host and other_id in new_ids:
                pad = max(pad, WATER_INSULATION)
            nearby = [item for item in new if (not host or other_id not in new_ids or
                      B.eid_val(item[0].Id) < other_id) and _possibly_near(item[1], item[2], box, pad)]
            if not nearby:
                continue
            ends = _ends(other, transform)
            if ends is None:
                raise ValueError(u"Curved pipe {0} in {1} is near the new water network; review its clearance."
                                 .format(other_id, label))
            radius = _radius(source, other, WATER_INSULATION if host and other_id in new_ids else 0.0)
            other_refs, other_fittings = _connected_ids(other) if host else ({}, {})
            for pipe, mine, mine_radius, mine_refs in nearby:
                mine_id = B.eid_val(pipe.Id)
                direct, mine_fittings = mine_refs
                distance = G.segment_distance(mine[0], mine[1], ends[0], ends[1])
                required = mine_radius + radius
                connections = []
                if host:
                    if other_id in direct and mine_id in other_refs:
                        connections.append((direct[other_id], other_refs[mine_id]))
                    for fitting in set(mine_fittings) & set(other_fittings):
                        connections.append((mine_fittings[fitting], other_fittings[fitting]))
                if any(G.joint_clearance_ok(mine, ends, a, b, required) for a, b in connections):
                    continue
                if distance < required - 1e-6:
                    errors.append(u'New pipe {0} and pipe {1} in {2}: {3:.3f}" centre spacing; {4:.3f}" required.'
                                  .format(mine_id, other_id, label, distance * 12.0, required * 12.0))
    return errors + _obstacle_checks(doc, ids, sources)
