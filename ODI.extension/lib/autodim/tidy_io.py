# -*- coding: utf-8 -*-
"""Clean Up Annotations, the Revit side: read the view's dimensions, tags and notes into tidy's terms, and write
the moves in one transaction (one undo). See autodim.tidy for the logic."""

from Autodesk.Revit.DB import (Dimension, DimensionShape, ElementTransformUtils, FilteredElementCollector,
                               IndependentTag, TextNote, Transaction, XYZ)

from autodim import revit_io as IO
from autodim import tidy as TD

# paper inches; turned into model feet by the view scale
DEFAULTS = {"spacing_in": 0.375, "gap_in": 1.0 / 16, "step_in": 1.0 / 16, "reach_in": 1.0,
            "soft_reach_in": 3.0 / 16, "leader_in": 0.375}
TAG_CATS = ("OST_RoomTags", "OST_AreaTags", "OST_MEPSpaceTags", "OST_GenericAnnotation", "OST_KeynoteTags")


def _ft(inches, scale):
    return inches / 12.0 * scale


def _side(doc, view, d, n, pos, h):
    """+1 / -1: the side of the line (along n) the dimension's references lie on; 0 when it can't be told."""
    vote = 0.0
    try:
        refs = d.References
    except Exception:
        return 0
    for r in refs:
        e = doc.GetElement(r.ElementId)
        if e is None:
            continue
        try:
            bb = e.get_BoundingBox(view)
        except Exception:
            bb = None
        if bb is None:
            continue
        c = ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0)
        k = c[0] * n[0] + c[1] * n[1] - pos
        if abs(k) > h:
            vote += 1.0 if k > 0 else -1.0
    return 1 if vote > 0 else (-1 if vote < 0 else 0)


def _tag_box(doc, view, tag):
    """A tag's head box: with a leader its bounding box covers the leader too, so the leader is switched off in a
    throw-away transaction to measure the head. None when that can't be done here."""
    bb = tag.get_BoundingBox(view)
    if bb is None:
        return None, False, False
    box = (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y)
    lead = False
    try:
        lead = bool(tag.HasLeader)
    except Exception:
        pass
    if not lead:
        return box, False, True
    from Autodesk.Revit.DB import SubTransaction
    t = SubTransaction(doc) if doc.IsModifiable else Transaction(doc, "measure tag")
    try:
        t.Start()
        tag.HasLeader = False
        doc.Regenerate()
        bb2 = tag.get_BoundingBox(view)
        if bb2 is not None:
            box = (bb2.Min.X, bb2.Min.Y, bb2.Max.X, bb2.Max.Y)
        t.RollBack()
        return box, True, True
    except Exception:
        try:
            if t.HasStarted() and not t.HasEnded():
                t.RollBack()
        except Exception:
            pass
        return box, True, False    # with its leader, and not measurable here: an obstacle, left where it is


def read(doc, view, selection=None):
    """The view in tidy's terms: {"strings", "annots", "soft", "scale", "dims" {id: Dimension}, "tags" {id: el},
    "frames" {(id, seg): (segment, up, h, z)}, "only"}. selection: element ids to move (None = all)."""
    scale = view.Scale
    strings, dims, frames = [], {}, {}
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            if d.DimensionShape != DimensionShape.Linear:
                continue
        except Exception:
            continue
        got = IO.dim_texts(d, scale)
        if got is None or not got[0]:
            continue
        crv = d.Curve
        u = crv.Direction.Normalize()
        n = (-u.Y, u.X)
        o = crv.Origin
        pos = o.X * n[0] + o.Y * n[1]
        along = []
        for t, s, up, h, z in got[0]:
            c = s.Origin
            k = c.X * u.X + c.Y * u.Y
            along += [k - (s.Value or 0.0) / 2.0, k + (s.Value or 0.0) / 2.0]
            frames[t.key] = (s, up, h, z)
        h = got[0][0][3]
        i = IO.eid(d.Id)
        st = TD.Str(i, (u.X, u.Y), pos, min(along), max(along), _side(doc, view, d, n, pos, h),
                    [t for t, _s, _u, _h, _z in got[0]], not d.Pinned, h)
        st.texts_fixed = not all(s.IsTextPositionAdjustable() for _t, s, _u, _h, _z in got[0])
        strings.append(st)
        dims[i] = d
    annots, tags = [], {}
    seen = set()

    def add(e, kind):
        i = IO.eid(e.Id)
        if i in seen:
            return
        seen.add(i)
        if kind == u"text":
            box, lead, ok = IO._note_box(e, scale), False, True
        else:
            box, lead, ok = _tag_box(doc, view, e)
        if box is None:
            return
        annots.append(TD.Annot(i, box, kind, ok and not e.Pinned, lead))
        tags[i] = e

    for e in FilteredElementCollector(doc, view.Id).OfClass(TextNote):
        add(e, u"text")
    for e in FilteredElementCollector(doc, view.Id).OfClass(IndependentTag):
        add(e, u"tag")
    from Autodesk.Revit.DB import BuiltInCategory as BIC
    for name in TAG_CATS:
        bic = getattr(BIC, name, None)
        if bic is None:
            continue
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            add(e, u"tag")
    only = None
    if selection:
        only = set(selection)
    data = {"strings": strings, "annots": annots, "soft": IO.model_obstacles(doc, view), "scale": scale,
            "dims": dims, "tags": tags, "frames": frames, "only": only}
    try:
        from autodim import place_io as PIO
        PIO.read_tags(doc, view, data)
    except Exception:
        data["place"] = None            # placement by tidy's rings only
    return data


def plan(data, opts=None):
    """tidy.plan on what read() returned, with the options (paper inches and switches) applied."""
    o = dict(DEFAULTS)
    o.update(opts or {})
    sc = data["scale"]
    strings = data["strings"]
    res = TD.plan(strings, data["annots"], data["soft"], spacing=_ft(o["spacing_in"], sc),
                  gap=_ft(o["gap_in"], sc), step=_ft(o["step_in"], sc), reach=_ft(o["reach_in"], sc),
                  soft_reach=_ft(o["soft_reach_in"], sc), do_space=o.get("space", True),
                  do_text=o.get("text", True), do_annots=o.get("annots", True), only=data.get("only"))
    if o.get("annots", True) and o.get("place", True) and data.get("place"):
        from autodim import place_io as PIO
        PIO.replan(data, res)           # tags: near their element, in its room (placer)
    return res


def write(doc, data, res, opts=None, name=u"ODI Clean Up Annotations"):
    """The moves in one transaction. Returns {"strings", "texts", "annots", "leaders"} counts."""
    o = dict(DEFAULTS)
    o.update(opts or {})
    lead = _ft(o["leader_in"], data["scale"])
    n = {"strings": 0, "texts": 0, "annots": 0, "leaders": 0}
    t = Transaction(doc, name)
    t.Start()
    try:
        for i, (dx, dy) in res["strings"].items():
            d = data["dims"].get(i)
            if d is None:
                continue
            ElementTransformUtils.MoveElement(doc, d.Id, XYZ(dx, dy, 0))
            n["strings"] += 1
        doc.Regenerate()
        for key, c in res["texts"].items():
            fr = data["frames"].get(key)
            if fr is None:
                continue
            d = data["dims"].get(key[0])
            seg = (d.Segments.get_Item(key[1]) if d.NumberOfSegments > 1 else d)   # fresh after the move
            up, h, z = fr[1], fr[2], fr[3]
            seg.TextPosition = XYZ(c[0], c[1], z) - up.Multiply(h / 2.0)
            n["texts"] += 1
        for i, (dx, dy) in res["annots"].items():
            e = data["tags"].get(i)
            if e is None:
                continue
            ElementTransformUtils.MoveElement(doc, e.Id, XYZ(dx, dy, 0))
            n["annots"] += 1
            want = res.get("leader", {}).get(i)
            if want is not None:
                try:
                    if bool(e.HasLeader) != want:
                        e.HasLeader = want
                        n["leaders"] += 1 if want else 0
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
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return n
