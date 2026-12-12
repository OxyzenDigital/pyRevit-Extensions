# -*- coding: utf-8 -*-
"""Revit side of the Auto Dimension assistant window.

snapshot(): reads the view and plans the strings inside a transaction that is rolled back, so the preview
writes nothing. The window's pending edits (ODI Dim Clear on rooms, ODI Dim Datum on walls) are set in that
same transaction first, so the preview shows their effect. Returns plain data (no Revit objects).

apply(): the same edits and the same plan, committed in one transaction: one undo takes it all back.
Both must run in Revit's API context (the window calls them through an external event).
"""

from Autodesk.Revit.DB import (BuiltInCategory, BuiltInParameter, Dimension, FamilyInstance,
                               FilteredElementCollector, Line, LocationCurve, LocationPoint, Transaction,
                               SpatialElementBoundaryLocation, SpatialElementBoundaryOptions)

from autodim import app as A
from autodim import check as C
from autodim import coverage as CV
from autodim import planner as PL
from autodim import revit_io as IO
from autodim import rules as R
from autodim import presets_io as PSIO
from autodim import scene as S
from odishared import params as P


def view_profile(doc, view, disc=None):
    """(discipline, ask, tier, kind) for the view; disc forces the discipline."""
    if not IO.is_plan(view):
        return C.profile(doc, view, disc)           # elevations / sections
    d, ask = R.detect_discipline(*IO.view_info(view, R.VIEW_PARAM))
    tier = R.tier(view.Scale, IO.parent_scale(doc, view))
    kind = R.view_kind(IO.is_ceiling(view), view.Name, IO.level_name(view))
    return (disc or d), (ask and not disc), tier, kind


def rule_rows(disc, tier, kind):
    """[(Rule, built)] for the view, in rule-set order."""
    return [(r, r.built) for r in R.RULESETS[disc].for_view(tier, kind)]


def _apply_pending(doc, pending):
    """Set the window's pending parameter edits. Returns report lines."""
    out = []
    clear = pending.get("clear") or {}
    datum = pending.get("datum") or {}
    if not clear and not datum:
        return out
    try:
        added = P.ensure_dim_params(doc, doc.Application)
        if added:
            out.append(u"Parameters added to the project: " + u", ".join(added))
    except Exception as ex:
        out.append(u"Could not add the ODI Dim parameters: {0}".format(ex))
    for name, edits in ((P.DIM_CLEAR, clear), (P.DIM_DATUM, datum)):
        n = 0
        for i, on in edits.items():
            e = doc.GetElement(IO.to_id(i))
            if e is not None and P.set_value(e, name, bool(on)):
                n += 1
        if n:
            out.append(u"{0} set on {1} element(s)".format(name, n))
    return out


def _ref_names(doc, records):
    """Each planned record gets "refs": what its witness lines go to, by name (the window's hover)."""
    cache = {}

    def name(i):
        if i in cache:
            return cache[i]
        e = None
        try:
            e = IO.element(doc, i)
        except Exception:
            pass
        r = IO.real(e) if e is not None else None
        if r is None:
            txt = u"element {0}".format(i)
        elif r.GetType().Name == "Grid":
            txt = u"Grid {0}".format(r.Name)
        elif r.GetType().Name == "Level":
            txt = u"Level {0}".format(r.Name)
        else:
            try:
                tp = r.Document.GetElement(r.GetTypeId())
                fam = getattr(tp, "FamilyName", u"") or (r.Category.Name if r.Category else u"")
                txt = u"{0}: {1}".format(fam, tp.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM).AsString()
                                         if tp is not None else u"") if tp is not None else fam
            except Exception:
                txt = r.Category.Name if r.Category else u"element {0}".format(i)
            if IO.is_linked(e):
                txt += u" (linked)"
        cache[i] = txt
        return txt
    for d in records:
        seen, out = set(), []
        for i in d.get("ids", []):
            if i not in seen:
                seen.add(i)
                out.append(name(i))
        d["refs"] = out
    return records


def _picked(disc, tier, kind, keys):
    return [r for r, built in rule_rows(disc, tier, kind) if built and r.key in keys]


def _wall_records(doc, pwalls):
    out = []
    for w in pwalls:
        ph = getattr(w, "phase", "new")
        if ph == "demolished":
            continue                            # gone in this phase
        e = IO.element(doc, w.id)
        tname = e.WallType.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_NAME).AsString() if e else u""
        out.append({"id": w.id, "poly": S.wall_poly(w), "exterior": w.exterior, "structural": w.structural,
                    "datum": w.datum, "type": tname or u"Wall", "phase": ph})
    return out


def _openings(doc, view, ext_ids):
    out = []
    for bic in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows):
        for inst in (FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType()
                     .OfClass(FamilyInstance)):
            if not isinstance(inst.Location, LocationPoint):
                continue
            p = inst.Location.Point
            width = 0.0
            for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.WINDOW_WIDTH,
                        BuiltInParameter.FAMILY_WIDTH_PARAM):
                prm = inst.Symbol.get_Parameter(bip) or inst.get_Parameter(bip)
                if prm and prm.HasValue and prm.AsDouble() > 0:
                    width = prm.AsDouble()
                    break
            host = inst.Host
            u = (1.0, 0.0)
            if host is not None and isinstance(host.Location, LocationCurve) and isinstance(host.Location.Curve, Line):
                dv = host.Location.Curve.Direction
                u = (dv.X, dv.Y)
            h = width / 2.0
            out.append({"id": IO.eid(inst.Id), "width": width,
                        "exterior": host is not None and IO.eid(host.Id) in ext_ids,
                        "span": [(p.X - u[0] * h, p.Y - u[1] * h), (p.X + u[0] * h, p.Y + u[1] * h)],
                        "name": u"{0}: {1}".format(inst.Symbol.FamilyName, IO._type_name(inst.Symbol))})
    return out


def _rooms(doc, view):
    from Autodesk.Revit.DB.Architecture import Room
    lvl = view.GenLevel
    if lvl is None:
        return []
    opts = SpatialElementBoundaryOptions()
    opts.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = []
    phase = IO.view_phase_id(view)
    for rm in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
        if not isinstance(rm, Room) or rm.Area <= 0 or rm.LevelId != lvl.Id or rm.Location is None:
            continue
        if not IO.room_in_phase(rm, phase):
            continue                            # another phase's room: the view does not show it
        name = rm.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u""
        flagged = IO._yes(rm, R.ROOM_CLEAR_PARAM)
        loops = []
        for loop in rm.GetBoundarySegments(opts) or []:
            pts = []
            for sg in loop:
                for q in list(sg.GetCurve().Tessellate())[:-1]:
                    pts.append((q.X, q.Y))
            loops.append(pts)
        p = rm.Location.Point
        out.append({"id": IO.eid(rm.Id), "name": name, "pt": (p.X, p.Y), "loops": loops, "flagged": flagged,
                    "clear": R.needs_finish_faces(name, flagged)})
    return out


def _existing(doc, view):
    out = []
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv = d.Curve
            if not isinstance(crv, Line):
                continue
            v = crv.Direction
            spans = []
            if d.NumberOfSegments:
                for sg in d.Segments:
                    if sg.Value is not None:
                        spans.append((sg.Origin, sg.Value))
            elif d.Value is not None:
                spans.append((d.Origin, d.Value))
            if not spans:
                continue
            ts = []
            for o, val in spans:
                c = o.X * v.X + o.Y * v.Y
                ts += [c - val / 2.0, c + val / 2.0]
            o0 = spans[0][0]
            c0 = o0.X * v.X + o0.Y * v.Y
            a = (o0.X + v.X * (min(ts) - c0), o0.Y + v.Y * (min(ts) - c0))
            b = (o0.X + v.X * (max(ts) - c0), o0.Y + v.Y * (max(ts) - c0))
            out.append({"id": IO.eid(d.Id), "a": a, "b": b})
        except Exception:
            continue
    return out


def _point_of(doc, i):
    e = IO.element(doc, i)
    if e is None:
        return None
    loc = e.Location
    if isinstance(loc, LocationPoint):
        p = e.point(loc.Point) if IO.is_linked(e) else loc.Point
        return (p.X, p.Y)
    bb = e.get_BoundingBox(None)
    if bb is None:
        return None
    return ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0)


def _coverage(doc, view, disc, tier, kind, r_ft, tol):
    """What scene.coverage needs to work out, without Revit, what is located now and after Apply."""
    try:
        data = C.run_check(doc, view, disc, tier, kind)
    except Exception as ex:
        return None, [u"Coverage check failed: {0}".format(ex)], 0
    items = [x.item for x in data["results"]]
    pts = {}
    for it in items:
        pts[it.id] = _point_of(doc, it.id)
    cov = {"items": items, "dims": IO.dim_records(doc, view), "datums": data["datums"],
           "others": IO.enlarged_dim_records(doc, view), "tol": tol, "pts": pts, "r": r_ft}
    return cov, [], len(data["unsure"])


LEAN_KINDS = {"lean_doors": "interior", "lean_walls": "interior", "lean_columns": "to_grid", "hand": "hand",
              "lean_aisles": "interior"}


def snapshot(doc, view, disc, picked_keys, pending, skip=(), theme=None):
    """Everything the window draws, planned without writing (the transaction is rolled back)."""
    disc, _ask, tier, kind = view_profile(doc, view, disc)
    rs = PSIO.ruleset(doc, disc, pending.get("settings"))
    picked = _picked(disc, tier, kind, set(picked_keys))
    scale = view.Scale
    p2m = R.paper_to_model
    snap = {"view": view.Name, "view_id": IO.eid(view.Id), "disc": disc, "tier": tier, "kind": kind,
            "scale": scale, "notes": []}
    t = Transaction(doc, u"ODI Auto Dimension preview")
    t.Start()
    try:
        snap["notes"] += _apply_pending(doc, pending)
        plan = A.plan_view(doc, view, rs, picked, tier, theme, pending.get("hand") or ())
        rep = plan["rep"]
        pw = plan["pwalls"]
        if not pw:
            pw = IO.read_walls(doc, view, plan["z"], R.WALL_DATUM_PARAM)[0]
        snap["walls"] = _wall_records(doc, pw)
        try:                                    # curved walls: drawn in the backdrop (not set out as straight walls)
            for cw in IO.curved_walls(doc, view):
                snap["walls"].append({"id": cw["id"], "poly": S.arc_wall_poly(cw["centre"], cw["r"], cw["a0"], cw["a1"],
                                                                             cw["width"]),
                                      "exterior": False, "structural": False, "datum": False,
                                      "type": cw["type"] + u", curved", "phase": "new"})
        except Exception:
            pass
        if kind == R.ROOF:
            try:
                snap["roofs"] = IO.roof_outlines(doc, view, R.CRICKET_WORDS)
            except Exception:
                snap["roofs"] = []
        ext_ids = set(w.id for w in pw if w.exterior)
        snap["openings"] = _openings(doc, view, ext_ids)
        try:
            snap["opening_lines"] = IO.opening_graphics(doc, view)     # leaf, swing, frame as Revit draws them
        except Exception:
            snap["opening_lines"] = []
        snap["rooms"] = _rooms(doc, view)
        grids = plan["grids"] or IO.read_grids(doc, view)[0]
        r = p2m(rs.bubble_in / 2.0, scale)
        snap["grids"] = [{"id": g.id, "name": g.name, "p0": g.p0, "p1": g.p1, "b0": g.bubble0, "b1": g.bubble1,
                          "r": r} for g in grids]
        snap["existing"] = _existing(doc, view)
        kinds = dict(LEAN_KINDS)
        kinds.update(dict((x.key, x.kind) for x, _b in rule_rows(disc, tier, kind)))
        snap["planned"] = [S.planned_record(d, kinds, A.dim_id) for d in plan["placed"]]
        snap["alternates"] = [S.planned_record(d, kinds, A.dim_id) for d in plan["alternates"]]
        try:
            _ref_names(doc, snap["planned"] + snap["alternates"])
        except Exception:
            pass
        snap["theme"] = theme
        snap["lean"] = plan["lean"]
        snap["unlocated"] = plan["unlocated"]
        snap["marks"] = [{"id": i, "pt": pt, "kind": k, "label": lab, "r": p2m(0.06, scale)}
                         for i, pt, k, lab in plan["marks"]]
        snap["already"] = rep["already"]
        snap["off_purpose"] = off_purpose(doc, view, p2m(0.09, scale))
        snap["limit"] = plan["limit"]
        snap["crop"] = IO.crop_box_rect(view)
        snap["spacing"] = rep["spacing"]
        snap["bleed"] = rep["bleed"]
        snap["rotated"] = rep["rotated"]
        snap["notes"] += rep["notes"]
        snap["cov"], cnotes, snap["unsure"] = _coverage(doc, view, disc, tier, kind, p2m(0.1, scale), rs.tol_ft)
        snap["notes"] += cnotes
    finally:
        t.RollBack()
    return snap


def off_purpose(doc, view, r_ft=0.5):
    """Dimensions already in the view that are not this plan's (lean.off_purpose), for the window to flag:
    [{"id", "label", "detail", "pt", "r"}]. Plans only; nothing is changed."""
    from autodim import lean as LN
    if not IO.is_plan(view):
        return []
    try:
        recs = IO.dim_kinds(doc, view)
    except Exception:
        return []
    by = dict((r["id"], r) for r in recs)
    purpose = R.view_purpose(IO.is_ceiling(view), view.Name)
    return [{"id": did, "label": u"Dimension {0}".format(by[did]["text"]), "detail": why, "pt": by[did]["pt"],
             "r": r_ft} for did, why in LN.off_purpose([(r["id"], r["kinds"], r["note"]) for r in recs], purpose)]


def remove_dimension(doc, view, dim_id):
    """Delete one dimension of this view the user clicked Remove on (one undo). Returns report lines. Refuses
    anything that is not a dimension owned by the view."""
    d = doc.GetElement(IO.to_id(dim_id))
    if not isinstance(d, Dimension) or IO.eid(d.OwnerViewId) != IO.eid(view.Id):
        return [u"That dimension is no longer in this view."]
    t = Transaction(doc, u"ODI Remove dimension")
    t.Start()
    try:
        doc.Delete(d.Id)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    return [u"Removed 1 dimension (one undo)."]


def apply(doc, view, disc, picked_keys, pending, skip, theme=None, add=()):
    """Commit the pending edits and the planned strings (less skip) in one transaction. Returns report lines."""
    disc, _ask, tier, kind = view_profile(doc, view, disc)
    rs = PSIO.ruleset(doc, disc, pending.get("settings"))
    picked = _picked(disc, tier, kind, set(picked_keys))
    lines = []
    t = Transaction(doc, u"ODI Auto Dimension")
    drop = IO.DropBadDims()
    opts = t.GetFailureHandlingOptions()
    opts.SetFailuresPreprocessor(drop.make())
    t.SetFailureHandlingOptions(opts)
    t.Start()
    try:
        lines += _apply_pending(doc, pending)
        hand = pending.get("hand") or ()
        rep = A.dimension_view(doc, view, rs, picked, tier, skip, theme, add, hand, pending.get("moves"),
                               bool(pending.get("reconcile")))
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    made = sum(rep["made"].values()) - len(drop.dropped)
    lines.insert(0, u"Placed {0} dimension string(s).".format(made))
    if drop.dropped:
        lines.append(u"Revit could not keep {0} string(s) (a reference became invalid); left out".format(
            len(drop.dropped)))
    if skip:
        lines.append(u"Left out: {0}".format(len(skip)))
    if add:
        lines.append(u"Alternatives added: {0}".format(len(add)))
    if hand:
        lines.append(u"Strings picked by hand: {0}".format(len(hand)))
    if rep.get("reconciled") is not None:
        lines.append(u"Reconciled: {0} change(s) to dimensions already in the view".format(len(rep["reconciled"])))
        lines += [u"  " + x for x in rep["reconciled"]]
    if pending.get("moves"):
        lines.append(u"Strings moved to another offset: {0}".format(len(pending["moves"])))
    if rep["grids_moved"]:
        lines.append(u"Grid ends moved out: {0}".format(rep["grids_moved"]))
    if rep["tags_moved"] or rep["tags_stuck"]:
        lines.append(u"Tags moved out of the strings: {0}{1}".format(
            rep["tags_moved"], u", could not clear {0}".format(rep["tags_stuck"]) if rep["tags_stuck"] else u""))
    if rep.get("wrong"):
        lines.append(u"Value check: {0} string(s) read a different length than planned (a family plane not where "
                     u"its box shows it); taken out, listed below".format(rep["wrong"]))
    if rep.get("text_placed"):
        lines.append(u"Tile count notes: {0}".format(rep["text_placed"]))
    if rep["failed"]:
        lines.append(u"Could not place {0}:".format(len(rep["failed"])))
        lines += [u"  " + x for x in rep["failed"]]
    return lines


def dimension_missing(doc, view, disc, only=None):
    """Dimension Check's 'dimension the missing' for the window's coverage list; only: these item ids (the row's
    Dimension it). Returns report lines."""
    disc, _ask, tier, kind = view_profile(doc, view, disc)
    data = C.run_check(doc, view, disc, tier, kind)
    if only is not None:
        data["results"] = [x for x in data["results"] if x.item.id in set(only)]
    t = Transaction(doc, u"ODI Dimension the missing")
    t.Start()
    try:
        made, none, failed = C.dimension_missing(doc, view, disc, data)
        t.Commit()
    except Exception:
        if t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise
    out = [u"Dimensioned the missing: {0} placed.".format(made)]
    if none:
        out.append(u"{0} need one by hand.".format(len(none)))
    if failed:
        out.append(u"Could not place {0}.".format(len(failed)))
    return out


def verify(doc, view, disc, picked_keys, pending, theme=None):
    """Verify only: plan without writing (rolled back), then say what the dimensions already in the view locate
    and what reconcile would change in them - nothing is placed. Returns report lines."""
    disc, _ask, tier, kind = view_profile(doc, view, disc)
    rs = PSIO.ruleset(doc, disc, pending.get("settings"))
    picked = _picked(disc, tier, kind, set(picked_keys))
    lines = []
    t = Transaction(doc, u"ODI Auto Dimension verify")
    t.Start()
    try:
        plan = A.plan_view(doc, view, rs, picked, tier, theme, ())
        recs, flagged = A.reconcile_records(doc, view)
        acts, _drop = PL.reconcile(plan["placed"] + plan.get("already_dims", []), recs,
                                   R.paper_to_model(0.25, view.Scale), A.dim_id)
        cov, _n, _u = _coverage(doc, view, disc, tier, kind, 0.5, rs.tol_ft)
    finally:
        t.RollBack()
    try:
        if cov is None:
            raise Exception(_n[0] if _n else u"no coverage")
        res = CV.check(cov["items"], cov["dims"], cov["datums"], cov["others"], cov["tol"])
        n = {"covered": 0, "partial": 0, "missing": 0}
        for x in res:
            n[x.status] = n.get(x.status, 0) + 1
        lines.append(u"Verify only - nothing placed. Located both ways {0}, one way {1}, not located {2}.".format(
            n["covered"], n["partial"], n["missing"]))
    except Exception as ex:
        lines.append(u"Verify only - nothing placed. (Coverage not read: {0})".format(ex))
    words = {"move": u"off the plan's line", "duplicate": u"copies of another", "rebuild": u"shorter than the "
             u"plan's string", "correct": u"a length typed over the real value"}
    cnt = {}
    for a, _d, _x in acts:
        cnt[a] = cnt.get(a, 0) + 1
    if cnt:
        lines.append(u"Dimensions already in the view: " + u"; ".join(u"{0} {1}".format(v, words[k])
                                                                     for k, v in sorted(cnt.items())))
        lines.append(u"Tick Reconcile existing and Apply to fix them (one undo).")
    else:
        lines.append(u"The dimensions already in the view agree with the plan.")
    if flagged:
        lines.append(u"Reconcile leaves alone {0} dimension(s) flagged as not this plan's: Remove them one by one "
                     u"in the list.".format(flagged))
    lines.append(u"Strings the plan would add: {0}.".format(len(plan["placed"])))
    return lines


def underlay(doc, view, folder):
    """The view as Revit prints it, for the window's raster underlay: (png path, ((x0, y0), (x1, y1)) in plan) or
    raises. Needs the crop on (the image covers the annotation crop when that is on, else the model crop)."""
    import os
    import time
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import (ElementId, ExportRange, ImageExportOptions, ImageFileType, ImageResolution,
                                   ZoomFitType)
    rect = IO.crop_rect(view) or IO.crop_box_rect(view)
    if rect is None:
        raise Exception(u"Turn the view's crop on to show the underlay.")
    stem = os.path.join(folder, u"odi_autodim_underlay_{0}".format(int(time.time())))
    o = ImageExportOptions()
    o.ExportRange = ExportRange.SetOfViews
    o.SetViewsAndSheets(List[ElementId]([view.Id]))
    o.FilePath = stem
    o.HLRandWFViewsFileType = ImageFileType.PNG
    o.ShadowViewsFileType = ImageFileType.PNG
    o.ImageResolution = ImageResolution.DPI_150
    o.ZoomType = ZoomFitType.FitToPage
    o.PixelSize = 2400
    doc.ExportImage(o)
    base = os.path.basename(stem)
    got = [f for f in os.listdir(folder) if f.startswith(base) and f.lower().endswith(u".png")]
    if not got:
        raise Exception(u"Revit made no image.")
    return os.path.join(folder, sorted(got)[0]), rect

