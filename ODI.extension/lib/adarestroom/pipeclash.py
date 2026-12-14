# -*- coding: utf-8 -*-
"""Conservative pipe-to-pipe clearance checks for newly built restroom water pipes."""

from Autodesk.Revit.DB import BuiltInCategory, FilteredElementCollector, InsulationLiningBase, Line, RevitLinkInstance, Transform, XYZ
from Autodesk.Revit.DB.Plumbing import Pipe

from adarestroom import builder as B
from adarestroom import dwv as D
from adarestroom import pipegraph as G

GAP = 0.25 / 12.0


def _point(p):
    return (p.X, p.Y, p.Z)


def _radius(doc, pipe):
    segment = pipe.PipeSegment
    sizes = [] if segment is None else [s for s in segment.GetSizes() if abs(s.NominalDiameter - pipe.Diameter) < 1e-5]
    if not sizes or sizes[0].OuterDiameter <= 0:
        raise ValueError(u"Pipe {0} has no reliable outside diameter.".format(B.eid_val(pipe.Id)))
    insulation = [doc.GetElement(i) for i in InsulationLiningBase.GetInsulationIds(doc, pipe.Id)]
    if any(x is None for x in insulation):
        raise ValueError(u"Pipe {0} has inaccessible insulation.".format(B.eid_val(pipe.Id)))
    return sizes[0].OuterDiameter / 2.0 + max([x.Thickness for x in insulation] or [0.0])


def _ends(pipe, transform):
    location = pipe.Location
    curve = location.Curve if location is not None else None
    if not isinstance(curve, Line):
        return None
    return tuple(_point(transform.OfPoint(curve.GetEndPoint(i))) for i in (0, 1))


def _box(pipe, transform):
    box = pipe.get_BoundingBox(None)
    if box is None:
        raise ValueError(u"Pipe {0} has no bounding box for clash checking.".format(B.eid_val(pipe.Id)))
    tr = transform.Multiply(box.Transform)
    points = [_point(tr.OfPoint(XYZ(x, y, z))) for x in (box.Min.X, box.Max.X)
              for y in (box.Min.Y, box.Max.Y) for z in (box.Min.Z, box.Max.Z)]
    return tuple(min(p[i] for p in points) for i in range(3)), tuple(max(p[i] for p in points) for i in range(3))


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
        new.append((pipe, ends, _radius(doc, pipe), _connected_ids(pipe)))
    new_ids = set(B.eid_val(p.Id) for p in pipes)
    errors = []
    for source, transform, label in _sources(doc, Transform.Identity, []):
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
            nearby = [item for item in new if (not host or other_id not in new_ids or
                      B.eid_val(item[0].Id) < other_id) and _possibly_near(item[1], item[2], box, pad)]
            if not nearby:
                continue
            ends = _ends(other, transform)
            if ends is None:
                raise ValueError(u"Curved pipe {0} in {1} is near the new water network; review its clearance."
                                 .format(other_id, label))
            radius = _radius(source, other)
            other_refs, other_fittings = _connected_ids(other) if host else ({}, {})
            for pipe, mine, mine_radius, mine_refs in nearby:
                mine_id = B.eid_val(pipe.Id)
                direct, mine_fittings = mine_refs
                distance = G.segment_distance(mine[0], mine[1], ends[0], ends[1])
                required = mine_radius + radius + GAP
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
    return errors
