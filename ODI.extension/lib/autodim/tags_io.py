# -*- coding: utf-8 -*-
"""Tags, the Revit side: read what the view's elements need and which already have a tag, and place the missing
ones (one transaction, one undo), each then moved clear of dimensions, text and other tags (tidy)."""

from Autodesk.Revit.DB import (BuiltInCategory, ElementId, FamilySymbol, FilteredElementCollector, IndependentTag,
                               LinkElementId, Reference, TagOrientation, Transaction, UV, XYZ)

from autodim import revit_io as IO
from autodim import rules as R
from autodim import tags as TG
from autodim import tidy as TD
from autodim import tidy_io as TI


def _bic(name):
    return getattr(BuiltInCategory, name, None)


def _cat_int(name):
    b = _bic(name)
    return int(b) if b is not None else None


def tag_type(doc, tag_cat):
    """The tag family type to use for a tag category: the project's default, else the first loaded; None."""
    b = _bic(tag_cat)
    if b is None:
        return None
    try:
        t = doc.GetDefaultFamilyTypeId(ElementId(b))
        if t is not None and t != ElementId.InvalidElementId and doc.GetElement(t) is not None:
            return t
    except Exception:
        pass
    for s in FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(b):
        return s.Id
    return None


def tagged_in_view(doc, view):
    """{tag category int: set(element ids)} for the tags in the view, plus "any" for multi-category tags."""
    out = {}

    def put(cat, i):
        out.setdefault(cat, set()).add(i)
    multi = _cat_int("OST_MultiCategoryTags")
    for t in FilteredElementCollector(doc, view.Id).OfClass(IndependentTag):
        try:
            cat = t.Category.Id.Value
            ids = [IO.eid(i) for i in t.GetTaggedLocalElementIds()]
        except Exception:
            continue
        for i in ids:
            put("any" if cat == multi else cat, i)
    for name, attr in (("OST_RoomTags", "Room"), ("OST_MEPSpaceTags", "Space"), ("OST_AreaTags", "Area")):
        b = _bic(name)
        if b is None:
            continue
        for t in FilteredElementCollector(doc, view.Id).OfCategory(b).WhereElementIsNotElementType():
            try:
                e = getattr(t, attr)
                if e is not None:
                    put(int(b), IO.eid(e.Id))
            except Exception:
                continue
    return out


def _phase(doc, view):
    from Autodesk.Revit.DB import BuiltInParameter
    try:
        return doc.GetElement(view.get_Parameter(BuiltInParameter.VIEW_PHASE).AsElementId())
    except Exception:
        return None


def _room_at(doc, phase, x, y, z):
    try:
        r = doc.GetRoomAtPoint(XYZ(x, y, z), phase) if phase is not None else doc.GetRoomAtPoint(XYZ(x, y, z))
    except Exception:
        r = None
    return IO.eid(r.Id) if (r is not None and r.Area > 0) else None


def _label(doc, e):
    from Autodesk.Revit.DB import BuiltInParameter
    name = u""
    try:
        t = doc.GetElement(e.GetTypeId())
        if t is not None:
            p = t.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
            name = (p.AsString() if p else None) or u""
    except Exception:
        pass
    mark = u""
    for bip in ("ALL_MODEL_MARK", "ROOM_NUMBER", "DOOR_NUMBER"):
        try:
            p = e.get_Parameter(getattr(BuiltInParameter, bip))
            if p is not None and p.AsString():
                mark = p.AsString()
                break
        except Exception:
            continue
    try:
        if not name and hasattr(e, "Name"):
            name = e.Name
    except Exception:
        pass
    return u" ".join(x for x in (mark, name) if x) or u"#{0}".format(IO.eid(e.Id))


def _clamp(pt, region):
    if region is None or pt is None:
        return pt
    return (min(max(pt[0], region[0]), region[2]), min(max(pt[1], region[1]), region[3]))


def _inside(pt, region):
    return region is None or (region[0] <= pt[0] <= region[2] and region[1] <= pt[1] <= region[3])


def _room_point(e, box, region, z):
    """A point in the room and inside the visible region, nearest the middle of the part of the room in view;
    None when no part of the room is in view."""
    if box is None:
        return None
    x0, y0 = max(box[0], region[0]), max(box[1], region[1])
    x1, y1 = min(box[2], region[2]), min(box[3], region[3])
    if x0 >= x1 or y0 >= y1:
        return None
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    best, bd = None, None
    n = 10
    for i in range(n + 1):
        for j in range(n + 1):
            q = (x0 + (x1 - x0) * i / float(n), y0 + (y1 - y0) * j / float(n))
            try:
                ok = e.IsPointInRoom(XYZ(q[0], q[1], z)) if hasattr(e, "IsPointInRoom") else                     e.IsPointInSpace(XYZ(q[0], q[1], z))
            except Exception:
                ok = False
            if ok:
                d = (q[0] - cx) ** 2 + (q[1] - cy) ** 2
                if bd is None or d < bd:
                    best, bd = q, d
    return best


def category_hidden(view, cat_name):
    b = _bic(cat_name)
    try:
        return b is not None and view.GetCategoryHidden(ElementId(b))
    except Exception:
        return False


def targets(doc, view, rule, tagged, z0, region=None):
    """region: the part of the view annotations show in, shrunk by a margin (visible_region): a tag starts
    inside it; a room is tagged on its part in view, or not at all."""
    """[tags.Target] for one rule: the rule's elements visible in the view and whether a tag of its category
    (or a multi-category tag) in this view tags each."""
    out = []
    fr = IO.view_frame(view)          # elevations / sections: the view's 2D, no rooms
    tag_int = _cat_int(rule.tag_cat)
    done = tagged.get(tag_int, set()) | tagged.get("any", set())
    phase = _phase(doc, view) if (fr is None and (rule.mode == TG.TYPE_ROOM or rule.typ)) else None
    for cname in rule.cats:
        b = _bic(cname)
        if b is None:
            continue
        vphase = IO.view_phase_id(view)
        for e in FilteredElementCollector(doc, view.Id).OfCategory(b).WhereElementIsNotElementType():
            i = IO.eid(e.Id)
            if rule.room_tag:
                if not IO.room_in_phase(e, vphase):
                    continue                    # another phase's room
            elif not IO.is_new(e, view):
                continue                        # existing to remain / demolished: the view's phase does not tag it
            if rule.room_tag:
                try:
                    if e.Area <= 0 or e.Location is None:
                        continue
                except Exception:
                    continue
            loc = getattr(e, "Location", None)
            pt, along = None, None
            crv = getattr(loc, "Curve", None) if loc is not None else None
            if crv is not None:
                try:
                    m = crv.Evaluate(0.5, True)
                    pt = IO.to2d(fr, m)
                    along = IO.dir2d(fr, crv.GetEndPoint(1) - crv.GetEndPoint(0))
                    if fr is not None and abs(along[0]) + abs(along[1]) < 1e-6:
                        along = None        # a wall seen end on
                except Exception:
                    pt = None
            elif loc is not None and hasattr(loc, "Point"):
                try:
                    pt = IO.to2d(fr, loc.Point)
                except Exception:
                    pt = None
            bb = None
            try:
                bb = e.get_BoundingBox(view)
            except Exception:
                pass
            box = IO.box2d(fr, bb)
            if pt is None:
                if box is None:
                    continue
                pt = ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0)
            if region is not None and not _inside(pt, region):
                if rule.room_tag:
                    pt = _room_point(e, box, region, z0 + 1.0)
                    if pt is None:
                        continue        # the room is not in view
                else:
                    pt = _clamp(pt, region)
            t = TG.Target(i, rule.key, pt, IO.eid(e.GetTypeId()), (), i in done, _label(doc, e), box, along)
            if rule.mode == TG.TYPE_ROOM and fr is not None:
                t.rooms = ()                # an elevation: one per type in the view
            elif rule.mode == TG.TYPE_ROOM:
                rooms = []
                if cname == "OST_Walls" and crv is not None and along is not None:
                    L = (along[0] ** 2 + along[1] ** 2) ** 0.5 or 1.0
                    nx, ny = -along[1] / L, along[0] / L
                    off = getattr(e, "Width", 0.5) / 2.0 + 1.0
                    for f in (0.5, 0.3, 0.7, 0.15, 0.85):      # a probe on a junction finds no room: try others
                        try:
                            m = crv.Evaluate(f, True)
                        except Exception:
                            continue
                        for s in (1, -1):
                            q = (m.X + s * nx * off, m.Y + s * ny * off)
                            r = _room_at(doc, phase, q[0], q[1], z0 + 1.0)
                            if r is not None and r not in rooms and _inside(q, region):
                                rooms.append(r)
                                t.room_pts[r] = q
                    if not rooms:
                        continue            # bounds no room in this view: nothing to say its type to
                else:
                    r = _room_at(doc, phase, pt[0], pt[1], z0 + 1.0)
                    if r is not None:
                        rooms.append(r)
                t.rooms = tuple(rooms)
            if rule.typ and rule.mode == TG.EACH and fr is None:
                r = _room_at(doc, phase, pt[0], pt[1], z0 + 1.0)
                t.rooms = (r,) if r is not None else ()
            out.append(t)
    return out


def snapshot(doc, view, disc, keys=None):
    """What the Tags tab shows: {"purpose", "rows": [(key, label, on, missing, tagged, note)],
    "targets": {rule key: [Target]}, "keys"}. note is empty when the rule can place tags, else why not: no tag
    family loaded, or the tag category is hidden in this view (by the view or its template)."""
    purpose = R.view_purpose(IO.is_ceiling(view), view.Name) if IO.is_plan(view) else TG.ELV

    def note(r):
        if category_hidden(view, r.tag_cat):
            return u"hidden in this view"
        if not r.room_tag and tag_type(doc, r.tag_cat) is None:
            return u"no tag family loaded"
        return u""
    notes = dict((r.key, note(r)) for r in TG.TAG_RULES)
    if keys is None:
        keys = [k for k in TG.default_rules(disc, purpose) if not notes[k]]
    region = visible_region(view)
    if region is not None:
        m = R.paper_to_model(3 / 16.0, view.Scale)
        region = (region[0] + m, region[1] + m, region[2] - m, region[3] - m)
    try:
        z0 = view.GenLevel.Elevation
    except Exception:
        z0 = 0.0
    tagged = tagged_in_view(doc, view)
    rows, tby = [], {}
    for r in TG.TAG_RULES:
        ts = targets(doc, view, r, tagged, z0, region)
        if not ts and r.key not in keys:
            continue                    # nothing of this kind in the view
        tby[r.key] = ts
        todo, miss, done = TG.needed(r, ts)
        # "missing" as tags to place: for a type rule, the fewest tags that cover every room
        rows.append((r.key, r.label, r.key in keys, len(todo), done, notes[r.key]))
    return {"purpose": purpose, "rows": rows, "targets": tby, "keys": list(keys)}


def visible_region(view):
    """(x0, y0, x1, y1) in model feet that annotations must stay inside: the annotation crop if it is on, else
    the crop region; None when the view is not cropped."""
    try:
        if not view.CropBoxActive:
            return None
        m = view.GetCropRegionShapeManager()
        loops = []
        try:
            from Autodesk.Revit.DB import BuiltInParameter
            if view.get_Parameter(BuiltInParameter.VIEWER_ANNOTATION_CROP_ACTIVE).AsInteger():
                loops = [m.GetAnnotationCropShape()]
        except Exception:
            loops = []
        if not loops or loops[0] is None:
            loops = list(m.GetCropShape())
        xs, ys = [], []
        for lp in loops:
            for c in lp:
                for k in (0, 1):
                    q = IO.to2d(IO.view_frame(view), c.GetEndPoint(k))
                    xs.append(q[0])
                    ys.append(q[1])
        return (min(xs), min(ys), max(xs), max(ys)) if xs else None
    except Exception:
        return None


def fit_inside(doc, view, ids, region, margin):
    """Move each tag so its box lies inside the region (less margin): a tag that crosses the annotation crop is
    not shown. Returns how many moved."""
    from Autodesk.Revit.DB import ElementTransformUtils
    if region is None:
        return 0
    x0, y0, x1, y1 = region[0] + margin, region[1] + margin, region[2] - margin, region[3] - margin
    n = 0
    for i in ids:
        e = doc.GetElement(IO.to_id(i))
        bb = e.get_BoundingBox(view) if e is not None else None
        if bb is None and e is not None:
            # crossing the annotation crop: Revit hides it and gives no box. Step it toward the middle of the
            # view, a little at a time, until it shows.
            if _step_in(doc, view, e, region, margin):
                n += 1
            continue
        if bb is None:
            continue
        b = IO.box2d(IO.view_frame(view), bb)
        dx = (x0 - b[0]) if b[0] < x0 else ((x1 - b[2]) if b[2] > x1 else 0.0)
        dy = (y0 - b[1]) if b[1] < y0 else ((y1 - b[3]) if b[3] > y1 else 0.0)
        if dx or dy:
            ElementTransformUtils.MoveElement(doc, e.Id, IO._n3(IO.view_frame(view), (dx, dy)))
            n += 1
    return n


def _head(e):
    try:
        p = e.TagHeadPosition
    except Exception:
        try:
            p = e.Location.Point
        except Exception:
            return None
    return p


def _step_in(doc, view, e, region, margin, tries=24):
    from Autodesk.Revit.DB import ElementTransformUtils
    p = _head(e)
    if p is None:
        return False
    fr = IO.view_frame(view)
    q = IO.to2d(fr, p)
    cx, cy = (region[0] + region[2]) / 2.0, (region[1] + region[3]) / 2.0
    vx, vy = cx - q[0], cy - q[1]
    L = (vx * vx + vy * vy) ** 0.5
    if L < 1e-6:
        return False
    step = max(margin, 0.25)
    sx, sy = vx / L * step, vy / L * step
    for k in range(tries):
        ElementTransformUtils.MoveElement(doc, e.Id, IO._n3(fr, (sx, sy)))
        doc.Regenerate()
        if e.get_BoundingBox(view) is not None:
            return True
    ElementTransformUtils.MoveElement(doc, e.Id, IO._n3(fr, (-sx * tries, -sy * tries)))
    return False


def _create(doc, view, rule, e, t, sym):
    """One tag, at its target's start point. Returns the tag element."""
    p = t.pt
    if rule.mode == TG.TYPE_ROOM and t.room_pts:
        p = t.room_pts.get(t.tag_room) or list(t.room_pts.values())[0]
    if rule.room_tag == "room":
        tag = doc.Create.NewRoomTag(LinkElementId(e.Id), UV(p[0], p[1]), view.Id)
    elif rule.room_tag == "space":
        tag = doc.Create.NewSpaceTag(e, UV(p[0], p[1]), view)
    elif rule.room_tag == "area":
        tag = doc.Create.NewAreaTag(view, e, UV(p[0], p[1]))
    else:
        orient = TagOrientation.Horizontal
        if rule.linear and t.along is not None and abs(t.along[1]) > abs(t.along[0]):
            orient = TagOrientation.Vertical
        tag = IndependentTag.Create(doc, sym, view.Id, Reference(e), False, orient,
                                    IO._pt3(IO.view_frame(view), p, 0.0))
    if tag is not None and sym is not None and rule.room_tag:
        try:
            if tag.GetTypeId() != sym:
                tag.ChangeTypeId(sym)
        except Exception:
            pass
    return tag


def apply(doc, view, disc, keys, skip=(), add=(), opts=None):
    """Place the missing tags for the rules `keys` (less `skip`, plus `add`), then move each new one clear of
    dimensions, text and other tags. One transaction. Returns report lines."""
    snap = snapshot(doc, view, disc, keys)
    blocked = set(k for k, _l, _o, _m, _d, nt in snap["rows"] if nt)
    rules = [TG.RULE_BY_KEY[k] for k in keys if k in TG.RULE_BY_KEY and k not in blocked]
    plan = TG.plan(rules, snap["targets"], set(skip), set(add))
    lines, made, failed, no_type = [], {}, [], []
    t = Transaction(doc, u"ODI Auto Tag")
    t.Start()
    try:
        for r in rules:
            todo = plan.get(r.key, ([], 0, 0))[0]
            if not todo:
                continue
            sym = tag_type(doc, r.tag_cat)
            if sym is None and not r.room_tag:
                no_type.append(r.label)
                continue
            for tg in todo:
                e = doc.GetElement(IO.to_id(tg.eid))
                try:
                    tag = _create(doc, view, r, e, tg, sym)
                    if tag is not None:
                        made[IO.eid(tag.Id)] = tg
                except Exception as ex:
                    failed.append(u"{0} {1}: {2}".format(r.label, tg.label, ex))
        doc.Regenerate()
        moved = 0
        hand = []
        region = visible_region(view)
        margin = R.paper_to_model(1 / 16.0, view.Scale)
        if made:
            fit_inside(doc, view, list(made.keys()), region, margin)
            doc.Regenerate()
            def scored(tg):
                r = TG.RULE_BY_KEY.get(tg.rule)
                return r is not None and not r.linear and (tg.box is not None or tg.room_pts or r.room_tag)
            side = set(i for i, tg in made.items() if scored(tg))
            rest = set(made.keys()) - side
            # 1. rooms, walls, doors, windows, runs: where they start, moved just clear of other annotations
            if rest:
                data = TI.read(doc, view)
                for a in data["annots"]:
                    tg = made.get(a.id)
                    if tg is not None:
                        a.own = tg.box      # a tag may sit on its own element
                data["only"] = rest
                res = TI.plan(data, dict(opts or {}, space=False, text=False, annots=True))
                moved += _write_moves(doc, data, res, opts)["annots"]
                doc.Regenerate()
            # 2. everything else: candidate spots near the element scored, chosen together (placer)
            if side:
                n_moved, hand, stuck = _place_scored(doc, view, made, side, region, margin, snap["targets"])
                moved += n_moved
                doc.Regenerate()
                if stuck:                       # no allowed spot: at least off text and other tags (rings)
                    data = TI.read(doc, view)
                    data["only"] = set(stuck)
                    res = TI.plan(data, dict(opts or {}, space=False, text=False, annots=True, place=False))
                    _write_moves(doc, data, res, opts)
                    doc.Regenerate()
                # 3. a second look, as Clean Up would: each new tag against where the others now are
                data = TI.read(doc, view)
                new = set(i for i in made if i in (data.get("place") or {}))
                new |= set(n for i, n in (data.get("typ") or {}).items() if i in new)
                if new:
                    data["only"] = new
                    res = TI.plan(data, dict(opts or {}, space=False, text=False, annots=True))
                    _write_moves(doc, data, res, opts)
                    doc.Regenerate()
            fit_inside(doc, view, list(made.keys()), region, margin)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    lines.append(u"Placed {0} tag(s).".format(len(made)))
    rows_ = sum(1 for tg in made.values() if len(tg.members or ()) > 1)
    if rows_:
        lines.append(u"Rows of identical items tagged once with TYP.: {0}".format(rows_))
    if moved:
        lines.append(u"Moved clear of dimensions, text and other tags: {0}".format(moved))
    if hand:
        lines.append(u"No clear spot within 1/2\" - left on the element, needs a hand: {0}".format(len(hand)))
        lines += [u"  " + h for h in hand[:12]]
    if no_type:
        lines.append(u"No tag family loaded for: " + u", ".join(no_type))
    lines += failed[:10]
    return lines


def _box(e, view):
    return IO.box2d(IO.view_frame(view), e.get_BoundingBox(view))


def _typ_note(doc, view, at):
    from Autodesk.Revit.DB import ElementTypeGroup, TextNote
    tid = doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType)
    return TextNote.Create(doc, view.Id, IO._pt3(IO.view_frame(view), at, 0.0), u"TYP.", tid)


def _anchors(doc, view, tg, rule, loops):
    """placer.Anchors for one new tag: each member of a TYP. row, or its element; a type tag for a room is
    anchored at its point in that room and kept there."""
    from autodim import place_io as PIO
    from autodim import placer as PL
    if rule.room_tag:
        q = tg.pt
        return [PL.Anchor(tg.eid, (q[0], q[1], q[0], q[1]), q, loops.get(tg.eid), rule.key)]
    if rule.mode == TG.TYPE_ROOM and tg.room_pts:
        q = tg.room_pts.get(tg.tag_room) or list(tg.room_pts.values())[0]
        rid = tg.tag_room if tg.tag_room in loops else PIO.room_at(loops, q)
        return [PL.Anchor(tg.eid, (q[0], q[1], q[0], q[1]), q, loops.get(rid), rule.key)]
    out = []
    in_wall = any(c in ("OST_Doors", "OST_Windows", "OST_CurtainWallPanels") for c in rule.cats)
    for m in (tg.members or [tg]):
        if m.box is None:
            continue
        rid = None
        if not in_wall:
            e = doc.GetElement(IO.to_id(m.eid))
            rid = PIO.element_room(e, m.box, loops) if rule.mode != TG.TYPE_ROOM else tg.tag_room
        out.append(PL.Anchor(m.eid, m.box, None, loops.get(rid) if rid is not None else None, rule.key))
    return out


def _place_scored(doc, view, made, ids, region, margin, targets_by_rule, opts=None):
    """Place the new tags in ids by placer: candidates near each element, scored, chosen together. A TYP. row's
    tag and its note move as one block onto the member with the best spot. Returns (moved, [needs a hand],
    [their tag ids])."""
    from Autodesk.Revit.DB import ElementTransformUtils
    from autodim import place_io as PIO
    from autodim import placer as PL
    sc = view.Scale
    cell = R.paper_to_model(PL.DEFAULTS["cell_in"], sc)
    loops = PIO.room_loops(doc, view)
    ink = PIO.ink(doc, view, cell)
    notes, size = {}, {}
    for i in ids:
        tag = doc.GetElement(IO.to_id(i))
        b = _box(tag, view)
        if b is None:
            continue
        size[i] = b
        if len(made[i].members or ()) > 1:
            notes[i] = _typ_note(doc, view, (b[2], b[3]))
    doc.Regenerate()
    data = TI.read(doc, view)
    skip = set(ids) | set(IO.eid(n.Id) for n in notes.values())
    hard, lines = PIO.obstacles(data, skip)
    hard += PIO.wall_boxes(doc, view)
    kinds = {}
    for key, ts in targets_by_rule.items():
        kinds[key] = [t.box for t in ts if t.box is not None]
    inner = None
    if region is not None:
        inner = (region[0] + margin, region[1] + margin, region[2] - margin, region[3] - margin)
    pz = PL.Placer(sc, inner, hard, ink, kinds, opts, lines)
    vf = IO.view_frame(view)
    ngap = R.paper_to_model(1 / 32.0, sc)
    labels, nbox = [], {}
    for i in ids:
        if i not in size:
            continue
        tg, rule = made[i], TG.RULE_BY_KEY[made[i].rule]
        b = size[i]
        w, h = b[2] - b[0], b[3] - b[1]
        shapes = None
        if i in notes:
            nb = IO._note_box(notes[i], sc) or _box(notes[i], view)
            nbox[i] = nb
            shapes = PL.typ_shapes(w, h, nb[2] - nb[0], nb[3] - nb[1], ngap)
            w, h = shapes[0][0], shapes[0][1]
        anchors = _anchors(doc, view, tg, rule, loops)
        if not anchors:
            continue
        is_wall_type = (rule.mode == TG.TYPE_ROOM and bool(tg.room_pts)) or bool(rule.room_tag)
        labels.append(PL.Label(i, w, h, anchors, leader_ok=not is_wall_type, inside_ok=not is_wall_type,
                               shapes=shapes, on_point=bool(rule.room_tag)))
    picked, left = pz.place(labels)
    moved, hand = 0, []
    for i, c in picked.items():
        tg = made[i]
        tag = doc.GetElement(IO.to_id(i))
        if c.anchor.eid != tg.eid:              # a TYP. row: tag the member with the spot
            rule = TG.RULE_BY_KEY[tg.rule]
            m = [x for x in tg.members if x.eid == c.anchor.eid][0]
            new = _create(doc, view, rule, doc.GetElement(IO.to_id(m.eid)), m, tag.GetTypeId())
            doc.Delete(tag.Id)
            import copy
            m2 = copy.copy(m)
            m2.members = tg.members
            del made[i]
            tag = new
            made[IO.eid(tag.Id)] = m2
            doc.Regenerate()
        tb = _box(tag, view) or size[i]
        if i in notes:
            nb = nbox[i]
            want_t, want_n = PL.typ_layout(c.shape, c.box, tb[2] - tb[0], tb[3] - tb[1], nb[2] - nb[0],
                                           nb[3] - nb[1], ngap)
            ElementTransformUtils.MoveElement(doc, tag.Id, IO._n3(vf, (want_t[0] - tb[0], want_t[1] - tb[1])))
            ElementTransformUtils.MoveElement(doc, notes[i].Id, IO._n3(vf, (want_n[0] - nb[0], want_n[1] - nb[1])))
        else:
            ElementTransformUtils.MoveElement(doc, tag.Id, IO._n3(vf, (c.box[0] - tb[0], c.box[1] - tb[1])))
        if c.leader:
            try:
                tag.HasLeader = True
            except Exception:
                pass
        moved += 1
    for i in left:
        tg = made[i]
        hand.append(u"{0} {1}".format(TG.RULE_BY_KEY[tg.rule].label, tg.label))
        if i in notes:                          # keep the TYP. beside the tag where it is
            tb, nb = size[i], nbox[i]
            ElementTransformUtils.MoveElement(doc, notes[i].Id, IO._n3(vf, (tb[2] + ngap - nb[0],
                                                                          (tb[1] + tb[3]) / 2.0 - (nb[1] + nb[3]) / 2.0)))
    return moved, hand, list(left)


def _write_moves(doc, data, res, opts=None):
    """tidy_io.write without its own transaction (we are inside the tag transaction)."""
    from Autodesk.Revit.DB import ElementTransformUtils, TextNote
    o = dict(TI.DEFAULTS)
    o.update(opts or {})
    lead = TI._ft(o["leader_in"], data["scale"])
    n = {"annots": 0, "leaders": 0}
    for i, (dx, dy) in res["annots"].items():
        e = data["tags"].get(i)
        if e is None:
            continue
        ElementTransformUtils.MoveElement(doc, e.Id, IO._n3(IO.frame_of(e), (dx, dy)))
        n["annots"] += 1
        want = res.get("leader", {}).get(i)
        if want is not None:
            try:
                if bool(e.HasLeader) != want:
                    e.HasLeader = want
            except Exception:
                pass
            continue
        if (dx * dx + dy * dy) ** 0.5 > lead and not isinstance(e, TextNote):
            try:
                if not e.HasLeader:
                    e.HasLeader = True
                    n["leaders"] += 1
            except Exception:
                pass
    return n
