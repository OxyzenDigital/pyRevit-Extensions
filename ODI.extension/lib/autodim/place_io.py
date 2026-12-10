# -*- coding: utf-8 -*-
"""The Revit side of placer: the plan's linework as an ink grid, room outlines, which room an element is in, and
the anchors and obstacles for a set of tags (03_Engine.md section 15)."""

import math

from Autodesk.Revit.DB import (Arc, BuiltInCategory, BuiltInParameter, Curve, FamilyInstance,
                               FilteredElementCollector, GeometryInstance, IndependentTag, Line, Options, PolyLine,
                               SpatialElementBoundaryLocation, SpatialElementBoundaryOptions, Solid, Wall, XYZ)

from autodim import placer as PL
from autodim import revit_io as IO

INK_CATS = (BuiltInCategory.OST_PlumbingFixtures, BuiltInCategory.OST_Furniture,
            BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_Casework, BuiltInCategory.OST_Doors,
            BuiltInCategory.OST_Windows, BuiltInCategory.OST_Stairs, BuiltInCategory.OST_Columns,
            BuiltInCategory.OST_StructuralColumns, BuiltInCategory.OST_GenericModel,
            BuiltInCategory.OST_MechanicalEquipment, BuiltInCategory.OST_ElectricalEquipment,
            BuiltInCategory.OST_StairsRailing)


def _add_curve(ink, c, fr=None):
    try:
        if isinstance(c, Line):
            p, q = c.GetEndPoint(0), c.GetEndPoint(1)
            ink.add_segment(IO.to2d(fr, p), IO.to2d(fr, q))
            return
        pts = list(c.Tessellate())
    except Exception:
        return
    for a, b in zip(pts[:-1], pts[1:]):
        ink.add_segment(IO.to2d(fr, a), IO.to2d(fr, b))


def _add_geom(ink, geom, depth=0, fr=None):
    if geom is None or depth > 4:
        return
    for g in geom:
        if isinstance(g, Curve):
            _add_curve(ink, g, fr)
        elif isinstance(g, PolyLine):
            pts = list(g.GetCoordinates())
            for a, b in zip(pts[:-1], pts[1:]):
                ink.add_segment(IO.to2d(fr, a), IO.to2d(fr, b))
        elif isinstance(g, GeometryInstance):
            try:
                _add_geom(ink, g.GetInstanceGeometry(), depth + 1, fr)
            except Exception:
                pass
        elif isinstance(g, Solid):
            try:
                if g.Volume <= 0 and g.Faces.Size == 0:
                    continue
                for e in g.Edges:
                    c = e.AsCurve()
                    p2, q2 = IO.to2d(fr, c.GetEndPoint(0)), IO.to2d(fr, c.GetEndPoint(1))
                    if abs(p2[0] - q2[0]) < 1e-4 and abs(p2[1] - q2[1]) < 1e-4:
                        continue        # an edge along the view direction draws a point
                    _add_curve(ink, c, fr)
            except Exception:
                pass


def ink(doc, view, cell):
    """The plan's model linework on a grid: walls (both faces of each straight or curved wall) and the drawn lines
    of fixtures, furniture, equipment, doors, windows, stairs, columns and generic models."""
    k = PL.Ink(cell)
    fr = IO.view_frame(view)
    opt = Options()
    opt.View = view
    for w in FilteredElementCollector(doc, view.Id).OfClass(Wall):
        if fr is not None:                  # elevations / sections: the wall's edges as the view draws them
            try:
                _add_geom(k, w.get_Geometry(opt), 0, fr)
            except Exception:
                pass
            continue
        crv = getattr(w.Location, "Curve", None)
        if crv is None:
            continue
        try:
            half = w.Width / 2.0
            for s in (1, -1):
                off = crv.CreateOffset(s * half, XYZ.BasisZ)
                _add_curve(k, off)
        except Exception:
            _add_curve(k, crv)
    for bic in INK_CATS:
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            try:
                _add_geom(k, e.get_Geometry(opt), 0, fr)
            except Exception:
                continue
    return k


def room_loops(doc, view):
    """{room id: [outer loop, holes...]} as point lists, for the placed rooms in the view (finish faces)."""
    if IO.view_frame(view) is not None:
        return {}                       # elevations / sections: no room outlines
    opts = SpatialElementBoundaryOptions()
    opts.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = {}
    for r in FilteredElementCollector(doc, view.Id).OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
        try:
            if r.Area <= 0:
                continue
            loops = []
            for loop in r.GetBoundarySegments(opts):
                pts = []
                for seg in loop:
                    c = seg.GetCurve()
                    tp = [c.GetEndPoint(0)] if isinstance(c, Line) else list(c.Tessellate())[:-1]
                    pts += [(p.X, p.Y) for p in tp]
                if len(pts) >= 3:
                    loops.append(pts)
            if loops:
                loops.sort(key=lambda l: -abs(_area(l)))
                out[IO.eid(r.Id)] = loops
        except Exception:
            continue
    return out


def _area(pts):
    return 0.5 * sum(pts[i][0] * pts[(i + 1) % len(pts)][1] - pts[(i + 1) % len(pts)][0] * pts[i][1]
                     for i in range(len(pts)))


def room_at(loops, p):
    """The room id whose outline holds point p (rooms do not overlap)."""
    for rid, rl in loops.items():
        if PL.in_room(p, rl):
            return rid
    return None


def element_room(e, box, loops):
    """The room an element is in, or faces when it hangs on a wall: its centre, else a foot out of its face."""
    c = ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0)
    r = room_at(loops, c)
    if r is not None:
        return r
    for attr in ("FacingOrientation", "HandOrientation"):
        try:
            f = getattr(e, attr)
        except Exception:
            continue
        for s in (1, -1):
            for d in (0.5, 1.0, 2.0):
                r = room_at(loops, (c[0] + s * f.X * d, c[1] + s * f.Y * d))
                if r is not None:
                    return r
    return None


def box_of(e, view):
    try:
        bb = e.get_BoundingBox(view)
        if bb is not None and IO.view_frame(view) is not None:
            return IO.box2d(IO.view_frame(view), bb)
    except Exception:
        bb = None
    return (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y) if bb is not None else None


def wall_boxes(doc, view):
    """Plan footprints of the straight walls in the view: no tag sits on a wall, and no leader crosses one.
    Walls at an angle are left to the ink grid (their box would cover the floor beside them)."""
    if IO.view_frame(view) is not None:
        return []                       # elevations / sections: walls face on, not footprints
    out = []
    for w in FilteredElementCollector(doc, view.Id).OfClass(Wall):
        crv = getattr(w.Location, "Curve", None)
        if not isinstance(crv, Line):
            continue
        p, q, half = crv.GetEndPoint(0), crv.GetEndPoint(1), w.Width / 2.0
        if abs(p.X - q.X) > 1e-6 and abs(p.Y - q.Y) > 1e-6:
            continue
        out.append((min(p.X, q.X) - half, min(p.Y, q.Y) - half, max(p.X, q.X) + half, max(p.Y, q.Y) + half))
    return out


def obstacles(data, skip):
    """From tidy_io.read: (hard boxes, dimension line boxes). hard: dimension text, text notes and tags not in
    skip (the ones being placed)."""
    hard, lines = [], []
    for st in data["strings"]:
        lines.append(st.line_box())
        hard += [t.box() for t in st.texts]
    for a in data["annots"]:
        if a.id not in skip:
            hard.append(a.box)
    return hard, lines


def read_tags(doc, view, data):
    """What Clean Up needs to place tags: data["place"] = {tag id: (element id, element box, room id, kind)},
    data["typ"] = {tag id: TYP. note id beside it}, data["ink"], data["loops"], data["kinds"], data["region"]."""
    from autodim import rules as R
    from autodim import tags_io as TGI
    sc = data["scale"]
    loops = room_loops(doc, view)
    place, kinds = {}, {}
    notes = [a for a in data["annots"] if a.kind == u"text"]
    texts = dict((a.id, data["tags"][a.id]) for a in notes)
    near = R.paper_to_model(1.0 / 8, sc)
    typ = {}
    for a in data["annots"]:
        e = data["tags"].get(a.id)
        if not isinstance(e, IndependentTag) or not a.movable:
            continue
        try:
            ids = list(e.GetTaggedLocalElementIds())
        except Exception:
            continue
        if len(ids) != 1:
            continue
        el = doc.GetElement(ids[0])
        if el is None:
            continue
        box = box_of(el, view)
        if box is None:
            continue
        try:
            kind = el.Category.Id.Value
        except Exception:
            kind = None
        if kind is not None and kind not in kinds:
            kinds[kind] = [b for b in (box_of(x, view) for x in FilteredElementCollector(doc, view.Id)
                                       .OfCategoryId(el.Category.Id).WhereElementIsNotElementType()) if b]
        in_wall = isinstance(el, FamilyInstance) and kind in (int(BuiltInCategory.OST_Doors),
                                                              int(BuiltInCategory.OST_Windows))
        rid = None if (in_wall or isinstance(el, Wall)) else element_room(el, box, loops)
        place[a.id] = (IO.eid(el.Id), box, rid, kind)
        # a TYP. note just right of the tag moves with it
        for n in notes:
            t = texts[n.id]
            try:
                if t.Text.strip().upper() != u"TYP.":
                    continue
            except Exception:
                continue
            nb = n.box
            beside = abs(nb[0] - a.box[2]) <= near and nb[1] < a.box[3] and a.box[1] < nb[3]
            below = abs(a.box[1] - nb[3]) <= near and nb[0] < a.box[2] and a.box[0] < nb[2]
            if beside or below:
                typ[a.id] = n.id
                break
    data["place"] = place
    data["typ"] = typ
    data["loops"] = loops
    data["kinds"] = kinds
    data["ink"] = ink(doc, view, R.paper_to_model(PL.DEFAULTS["cell_in"], sc))
    data["walls"] = wall_boxes(doc, view)
    data["region"] = TGI.visible_region(view)


def replan(data, res, gap_in=None):
    """Clean Up's tags through placer: each movable tag (and its TYP. note) gets a spot near its element, in its
    room, clear of dimension text, notes and other tags, or keeps the one it has when that is allowed and nearly
    as good. Updates res["annots"] (moves) and sets res["leader"], res["hand"]."""
    from autodim import rules as R
    sc = data["scale"]
    only = data.get("only")
    place, typ = data["place"], data.get("typ", {})
    fixed = set(a.id for a in data["annots"] if not a.movable)      # pinned, or placed by hand
    ids = [i for i in place if (only is None or i in only) and i not in fixed]
    moving = set(ids) | set(typ[i] for i in ids if i in typ)
    boxes = dict((a.id, a.box) for a in data["annots"])
    # obstacles where tidy left them: strings shifted, dimension text at its new place, other annotations moved
    hard, lines = [], []
    for st in data["strings"]:
        d = res["strings"].get(st.id, (0.0, 0.0))
        lb = st.line_box()
        lines.append((lb[0] + d[0], lb[1] + d[1], lb[2] + d[0], lb[3] + d[1]))
        for t in st.texts:
            c = res["texts"].get(t.key)
            b = t.box(c) if c is not None else t.box()
            if c is None:
                b = (b[0] + d[0], b[1] + d[1], b[2] + d[0], b[3] + d[1])
            hard.append(b)
    for a in data["annots"]:
        if a.id in moving:
            continue
        d = res["annots"].get(a.id, (0.0, 0.0))
        hard.append((a.box[0] + d[0], a.box[1] + d[1], a.box[2] + d[0], a.box[3] + d[1]))
    region = data.get("region")
    if region is not None:
        m = R.paper_to_model(1.0 / 16, sc)
        region = (region[0] + m, region[1] + m, region[2] - m, region[3] - m)
    hard += [b for b, k in data.get("marks", ()) if k == "head"]   # section / elevation heads: never under a tag
    extra = R.paper_to_model(gap_in - PL.DEFAULTS["gap_in"], sc) if gap_in and gap_in > PL.DEFAULTS["gap_in"] else 0.0
    if extra > 0:       # tags, notes, dimension text and markers: gap_in apart; walls keep the placer's own gap
        hard = [(b[0] - extra, b[1] - extra, b[2] + extra, b[3] + extra) for b in hard]
    hard += data.get("walls", [])
    pz = PL.Placer(sc, region, hard, data["ink"], data["kinds"], None, lines)
    loops = data["loops"]
    g = R.paper_to_model(1.0 / 32, sc)
    labels, cur = [], {}
    for i in ids:
        eid, ebox, rid, kind = place[i]
        b = boxes[i]
        shapes = None
        if i in typ:
            nb = boxes[typ[i]]
            t = b
            b = (min(b[0], nb[0]), min(b[1], nb[1]), max(b[2], nb[2]), max(b[3], nb[3]))
            shapes = PL.typ_shapes(t[2] - t[0], t[3] - t[1], nb[2] - nb[0], nb[3] - nb[1], g)
        cur[i] = b
        lead = bool([a for a in data["annots"] if a.id == i][0].leader)
        an = PL.Anchor(eid, ebox, None, loops.get(rid) if rid is not None else None, kind)
        labels.append(PL.Label(i, b[2] - b[0], b[3] - b[1], [an], current=(b, lead), shapes=shapes))
    picked, left = pz.place(labels)
    res.setdefault("leader", {})
    res["hand"] = list(left)
    for i, c in picked.items():
        b = cur[i]
        if c.shape == "cur":
            res["annots"].pop(i, None)
            if i in typ:
                res["annots"].pop(typ[i], None)
            continue
        res["leader"][i] = c.leader
        if i in typ:
            t, nb = boxes[i], boxes[typ[i]]
            wt, wn = PL.typ_layout(c.shape, c.box, t[2] - t[0], t[3] - t[1], nb[2] - nb[0], nb[3] - nb[1], g)
            res["annots"][i] = (wt[0] - t[0], wt[1] - t[1])
            res["annots"][typ[i]] = (wn[0] - nb[0], wn[1] - nb[1])
        else:
            res["annots"][i] = (c.box[0] - b[0], c.box[1] - b[1])
    # a "move" of nothing (the pick is where it already is) is no move
    for i in list(res["annots"]):
        d = res["annots"][i]
        if i in moving and abs(d[0]) < 1e-6 and abs(d[1]) < 1e-6:
            res["annots"].pop(i)
            if i in res["leader"] and i in data["tags"] and bool(getattr(data["tags"][i], "HasLeader", False)) == res["leader"][i]:
                res["leader"].pop(i)
    # nowhere allowed: keep tidy's ring move (off text and other tags at least) and list it for a hand
    return res
