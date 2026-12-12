# -*- coding: utf-8 -*-
"""Dimension Check: what this plan / elevation / section must dimension (rules.REQUIREMENTS for its type), what is
already located - by any dimension, a grid or level it sits on, or an enlarged plan that shows it - and what is
missing. Nothing changes unless an action is picked after the report: dimension what is missing (center items to
the nearest grid, plans), select what is missing, or say which discipline unsure elements belong to.

Elements of shared categories (generic models, specialty equipment, ...) count only once their discipline is known:
ODI Discipline on the element, ODI Family Discipline in the family, or an ODI Item Key only one discipline asks for.
"""

from pyrevit import forms, revit, script

from autodim import coverage as CV
from autodim import planner as PL
from autodim import revit_io as IO
from autodim import rules as R
from autodim import presets_io as PSIO
from odishared import params as P

TITLE = u"Dimension Check"


def profile(doc, view, disc=None):
    """(discipline, ask, tier, kind) for the view."""
    d, ask = R.detect_discipline(*IO.view_info(view, R.VIEW_PARAM))
    if IO.is_plan(view):
        t = R.tier(view.Scale, IO.parent_scale(doc, view))
        k = R.view_kind(IO.is_ceiling(view), view.Name, IO.level_name(view))
    else:
        t = R.tier(view.Scale)
        k = R.view_kind(False, view.Name, u"", IO.section_kind(view))
    return disc or d, ask and not disc, t, k


def run_check(doc, view, disc, tier, kind):
    """Read and check. Returns a dict: reqs, results, unsure, summary, grids (planner datums)."""
    reqs = R.requirements(disc, tier, kind)
    items, unsure = IO.read_required(doc, view, reqs, R, P.ITEM_KEY, P.FAMILY_ITEM)
    req_by = dict((r.key, r) for r in reqs)
    for it in items:                            # walls / doors count only from construction / enlarged plans
        it.kind = getattr(req_by.get(it.req), "kind", None)
    datums = IO.read_datums(doc, view, IO.view_frame(view))
    results = CV.check(items, IO.dim_records(doc, view), datums, IO.enlarged_dim_records(doc, view),
                       R.RULESETS[disc].tol_ft)
    return {"reqs": reqs, "results": results, "unsure": unsure, "summary": CV.summary(results, reqs),
            "datums": datums}


def _by_text(b):
    if b is None:
        return u"missing"
    if b[0] == "dim":
        return u"dimensioned"
    if b[0] == "grid":
        return u"on {0}".format(b[1])
    return u"in {0}".format(b[1])


def report(out, view, disc, tier, kind, data):
    out.print_md(u"## Dimension Check: {0}".format(view.Name))
    out.print_md(u"{0} rules, {1} {2}, {3} scale.".format(disc, kind, u"view" if kind in (R.ELEVATION, R.SECTION)
                                                          else u"plan", tier))
    if not data["reqs"]:
        out.print_md(u"No requirements for this view type yet.")
        return
    rows = []
    for r, c, p, m in data["summary"]:
        rows.append([r.label, u"required" if r.required else u"optional", str(c), str(p), str(m)])
    found = set(x[0].key for x in data["summary"])
    for r in data["reqs"]:
        if r.key not in found:
            rows.append([r.label, u"required" if r.required else u"optional", u"-", u"-", u"none in view"])
    out.print_table(rows, columns=[u"Item", u"", u"Covered", u"One way", u"Missing"])

    req_by = dict((r.key, r) for r in data["reqs"])
    bad = [x for x in data["results"] if x.status != "covered"]
    bad.sort(key=lambda x: (not req_by[x.item.req].required, x.status != "missing", x.item.req))
    if bad:
        out.print_md(u"### To dimension")
        for x in bad:
            need = u", ".join(CV.direction_name(d) if kind not in (R.ELEVATION, R.SECTION)
                              else (u"height" if abs(d[1]) > 0.5 else u"across") for d in x.missing)
            out.print_md(u"- {0} {1}: **{2}** missing{3}".format(
                out.linkify(IO.to_id(x.item.id)), x.item.label, need,
                u"" if req_by[x.item.req].required else u" (optional)"))
    elsewhere = [x for x in data["results"] if any(b and b[0] == "view" for b in x.by)]
    if elsewhere:
        out.print_md(u"### Located in enlarged views")
        for x in elsewhere:
            out.print_md(u"- {0} {1}: {2}".format(out.linkify(IO.to_id(x.item.id)), x.item.label,
                                                 u", ".join(_by_text(b) for b in x.by)))
    if data["unsure"]:
        cand = [u for u in data["unsure"] if u.candidate]
        rest = [u for u in data["unsure"] if not u.candidate]
        out.print_md(u"### Not sure which plans these belong to")
        out.print_md(u"Shared categories (generic models, specialty equipment, ...) need a discipline before they "
                     u"count. Pick *Say which discipline* below; it is asked once per family.")
        for u in cand:
            out.print_md(u"- {0} {1} ({2}), looks like {3}".format(out.linkify(IO.to_id(u.id)), u.label,
                                                                 u.category.replace(u"OST_", u""), u.guess))
        if rest:
            fams = sorted(set(u.family_name for u in rest))
            out.print_md(u"- {0} other element(s) with no discipline: {1}".format(
                len(rest), u", ".join(fams[:12]) + (u", ..." if len(fams) > 12 else u"")))


def dimension_missing(doc, view, disc, data):
    """Dimension the missing directions to the nearest grid (plans): center items from their center, equipment
    (edge items) from the edge nearer the grid. Inside a transaction. Returns (made, none, failed)."""
    rs = PSIO.ruleset(doc, disc)
    if IO.view_frame(view) is not None:
        return _dimension_missing_frame(doc, view, rs, data)
    rule = R.Rule("check_missing", "to_grid", u"Missing (Dimension Check)", paper_offset_in=0.375)
    fams = PL.families([g for g in data["datums"]], rs.tol_ft)
    grids, grid_by_id, _ = IO.read_grids(doc, view)
    z = IO.view_z(view)
    items = {}
    for x in data["results"]:
        e = IO.element(doc, x.item.id)
        if e is not None:
            items[x.item.id] = e
    edge_insts = [items[x.item.id] for x in data["results"]
                  if x.missing and x.item.measure == "edge" and x.item.id in items and
                  isinstance(IO.real(items[x.item.id]), IO.FamilyInstance)]
    eitems, erefs, _notes = IO.read_edge_items(doc, view, edge_insts, fams, grid_by_id, z) if edge_insts         else ({}, {}, [])
    dims, none = CV.suggest(data["results"], fams, rule, view.Scale, R.paper_to_model, rs.min_gap_in, eitems)
    dims = PL.drop_existing(dims, IO.existing_dims(doc, view), R.paper_to_model(0.25, view.Scale))
    dim_type = IO.ruleset_dim_type(doc, rs)
    made, failed, created = 0, [], []
    for d in dims:
        try:
            created.append(IO.create(doc, view, d, grid_by_id, items, dim_type, z, erefs))
        except Exception as ex:
            failed.append(u"{0}".format(ex))
    doc.Regenerate()            # count only what Revit kept
    for e in created:
        if e is not None and e.IsValidObject:
            made += 1
        else:
            failed.append(u"Revit removed a dimension it could not keep")
    return made, none, failed


def _dimension_missing_frame(doc, view, rs, data):
    """Elevations / sections: heights from the level below, locations across from the nearest grid
    (coverage.suggest_frame), written in the view plane. Inside a transaction. Returns (made, none, failed)."""
    datums = data["datums"]
    dims, none = CV.suggest_frame(data["results"], datums, R.paper_to_model(0.375, view.Scale))
    dims = PL.drop_existing(dims, IO.existing_dims(doc, view), R.paper_to_model(0.25, view.Scale))
    datum_el = {}
    for g in datums:
        e = IO.element(doc, g.id)
        if e is not None:
            datum_el[g.id] = e
    items = {}
    for d in dims:
        for r in d.refs:
            if r[0] == "item" and r[1] not in items:
                items[r[1]] = IO.element(doc, r[1])
    dim_type = IO.ruleset_dim_type(doc, rs)
    made, failed, created = 0, [], []
    for d in dims:
        try:
            created.append(IO.create(doc, view, d, datum_el, items, dim_type, 0.0))
        except Exception as ex:
            failed.append(u"{0}".format(ex))
    doc.Regenerate()
    for e in created:
        if e is not None and e.IsValidObject:
            made += 1
        else:
            failed.append(u"Revit removed a dimension it could not keep")
    return made, none, failed


def content_box(doc, view):
    """What the elevation / section shows, in its frame: its walls, floors, roofs, ceilings, doors and windows
    (inside the crop when it is on). The strings go beside this, not at the crop's edge."""
    from Autodesk.Revit.DB import BuiltInCategory as B, FilteredElementCollector
    fr = IO.view_frame(view)
    boxes = []
    for bic in (B.OST_Walls, B.OST_Floors, B.OST_Roofs, B.OST_Ceilings, B.OST_Doors, B.OST_Windows,
                B.OST_StructuralColumns, B.OST_Columns):
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            try:
                b = IO.box2d(fr, e.get_BoundingBox(view))
            except Exception:
                b = None
            if b is not None:
                boxes.append(b)
    if not boxes:
        return None
    box = [min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes)]
    try:
        if view.CropBoxActive:
            cb = view.CropBox
            pts = [IO.to2d(fr, cb.Transform.OfPoint(IO.XYZ(x, y, cb.Min.Z)))
                   for x in (cb.Min.X, cb.Max.X) for y in (cb.Min.Y, cb.Max.Y)]
            box = [max(box[0], min(p[0] for p in pts)), max(box[1], min(p[1] for p in pts)),
                   min(box[2], max(p[0] for p in pts)), min(box[3], max(p[1] for p in pts))]
    except Exception:
        pass
    return tuple(box) if box[2] > box[0] and box[3] > box[1] else None


def _frame_bounds(doc, view, boxes, levels, grids):
    """Where the strings go around: what the view shows (content_box), else the items, grids and levels."""
    got = content_box(doc, view)
    if got is not None:
        return got
    xs = [b[0] for b in boxes] + [b[2] for b in boxes] + [g.p0[0] for g in grids]
    ys = [b[1] for b in boxes] + [b[3] for b in boxes] + [g.p0[1] for g in levels]
    if not xs or not ys:
        return None
    return (min(xs), min(ys), max(xs), max(ys))


def _opening_box(doc, inst, frame):
    """A door / window's opening in the view's frame from its parameters (width, sill and head heights above its
    level), or None. The bounding box takes in the frame and trim; the dimensions go to the opening."""
    from Autodesk.Revit.DB import BuiltInParameter as B

    def val(e, *bips):
        for bip in bips:
            try:
                p = e.get_Parameter(bip)
                if p is not None and p.HasValue and p.AsDouble() > 0:
                    return p.AsDouble()
            except Exception:
                continue
        return None
    try:
        widths = (B.DOOR_WIDTH, B.WINDOW_WIDTH, B.FAMILY_WIDTH_PARAM)
        w = val(inst, *widths) or val(inst.Symbol, *widths)
        sill = val(inst, B.INSTANCE_SILL_HEIGHT_PARAM) or 0.0
        head = val(inst, B.INSTANCE_HEAD_HEIGHT_PARAM)
        lvl = doc.GetElement(inst.LevelId)
        loc = inst.Location.Point
    except Exception:
        return None
    if w is None or head is None or lvl is None or head <= sill:
        return None
    z0 = lvl.Elevation
    c = IO.to2d(frame, loc)
    lo = IO.to2d(frame, IO.XYZ(loc.X, loc.Y, z0 + sill))[1]
    hi = IO.to2d(frame, IO.XYZ(loc.X, loc.Y, z0 + head))[1]
    return (c[0] - w / 2.0, min(lo, hi), c[0] + w / 2.0, max(lo, hi))


def _typ_types(doc, view):
    """Family types a dimension in the view marks TYP. (the note under or over a segment): their heights are given."""
    from Autodesk.Revit.DB import Dimension, FilteredElementCollector, FamilyInstance
    out = set()
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            segs = list(d.Segments) if d.NumberOfSegments > 1 else [d]
            if not any(u"TYP" in ((s.Below or u"") + (s.Above or u"") + (s.Suffix or u"")).upper() for s in segs):
                continue
            for r in d.References:
                e = doc.GetElement(r.ElementId)
                if isinstance(e, FamilyInstance):
                    out.add(IO.eid(e.GetTypeId()))
        except Exception:
            continue
    return out


def elevation_strings(doc, view, disc, data=None, write=False, skip=(), hand=()):
    """Elevations / sections: plan the strings (elev.plan) for what the check finds not yet located, leaving out
    what the view's dimensions already measure. write (inside a transaction): place them. hand: strings the user
    picked in the window (elev.hand_string dicts), placed as they are.
    Returns (dims, report lines)."""
    from autodim import elev as EL
    rs = PSIO.ruleset(doc, disc)
    if data is None:
        _d, _a, tier, kind = profile(doc, view, disc)
        data = run_check(doc, view, disc, tier, kind)
    frame = IO.view_frame(view)
    levels = [g for g in data["datums"] if PL.parallel(g.dir, (1.0, 0.0), 1e-3)]
    grids = [g for g in data["datums"] if PL.parallel(g.dir, (0.0, 1.0), 1e-3)]
    typ = _typ_types(doc, view)
    items, elems = [], {}
    for x in data["results"]:
        if x.status == "covered":
            continue
        e = IO.element(doc, x.item.id)
        if e is None:
            continue
        ed = IO.bbox_edges(e, frame, [(1.0, 0.0), (0.0, 1.0)])
        if not ed:
            continue
        elems[x.item.id] = e
        box = (ed[0][0], ed[1][0], ed[0][1], ed[1][1])
        if x.item.req in CV.BOTH_EDGES:
            box = _opening_box(doc, e, frame) or box      # the opening, not its frame and trim
        items.append({"id": x.item.id, "req": x.item.req, "box": box,
                      "kind": "opening" if x.item.req in CV.BOTH_EDGES else "mount",
                      "type": IO.eid(e.GetTypeId()), "typ": IO.eid(e.GetTypeId()) in typ})
    bounds = _frame_bounds(doc, view, [i["box"] for i in items], levels, grids)
    if bounds is None:
        return [], [u"Nothing to dimension in this view."]
    p2m = R.paper_to_model
    dims, lines = EL.plan(levels, grids, items, bounds, p2m(rs.first_string_in, view.Scale),
                          p2m(rs.string_gap_in, view.Scale))
    # the heights each discipline gives from the level below, and shelves against the reach range (2026-12-11)
    kinds = R.ELEV_HEIGHTS.get(disc, ())
    if kinds:
        rows, shelves, more, jogs = IO.read_elev_heights(doc, view, kinds, frame)
        elems.update(more)
        labels = dict((k, v[0]) for k, v in R.ELEV_HEIGHT_KINDS.items())
        dims += EL.heights(levels, rows, p2m(rs.first_string_in, view.Scale), labels=labels)
        dims += EL.wall_jogs(jogs, bounds[1] - p2m(rs.first_string_in + 2 * rs.string_gap_in, view.Scale))
        for i, why in EL.reach_check(levels, shelves, R.REACH_LO_IN, R.REACH_HI_IN):
            lines.append(u"To look at: shelf {0} - {1} (ADA 308)".format(i, why))
    have = [k for k, _a, _b in IO.existing_dims(doc, view)]
    dims = [d for d in dims if not any(d.key() <= k for k in have)]     # already measured by a dimension there
    if skip:
        from autodim import app as A
        dims = [d for d in dims if A.dim_id(d) not in set(skip)]        # left out in the window
    for rec in hand or ():
        hd = EL.dim_from(rec)
        for r in hd.refs:
            if r[0] in ("item", "face") and r[1] not in elems:
                e = IO.element(doc, r[1])
                if e is not None:
                    elems[r[1]] = e
        dims.append(hd)
    if not write:
        return dims, lines
    datum_el = {}
    for g in data["datums"]:
        e = IO.element(doc, g.id)
        if e is not None:
            datum_el[g.id] = e
    dim_type = IO.ruleset_dim_type(doc, rs)
    created, failed = [], []
    for d in dims:
        try:
            created.append(IO.create(doc, view, d, datum_el, elems, dim_type, 0.0))
        except Exception as ex:
            failed.append(u"{0}: {1}".format(d.rule_key, ex))
    doc.Regenerate()
    made = sum(1 for e in created if e is not None and e.IsValidObject)
    out = [u"Placed {0} dimension string(s).".format(made)] + lines
    if failed:
        out.append(u"Could not place {0}: {1}".format(len(failed), u"; ".join(failed[:3])))
    return dims, out


def copy_from_views(doc, view, sources, item_ids, tags=True):
    """For a drawing that must stand on its own: copy into `view` the dimensions other views locate its items
    with (sources {view id: [dimension ids]}), and - tags=True - those views' tags of anything this view shows
    that is not tagged here yet (doors, rooms, fixtures..., not only the required items). Revit's view-to-view copy (same level, so no transform); call inside a transaction. Returns
    (dimensions copied, tags copied, notes)."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import (CopyPasteOptions, ElementId, ElementTransformUtils, FilteredElementCollector,
                                   IndependentTag, Transform)
    items = set(item_ids)
    items.update(IO.eid(i) for i in FilteredElementCollector(doc, view.Id).WhereElementIsNotElementType()
                 .ToElementIds())
    tagged_here = set()
    for g in FilteredElementCollector(doc, view.Id).OfClass(IndependentTag):
        try:
            tagged_here.update(IO.eid(i) for i in g.GetTaggedLocalElementIds())
        except Exception:
            continue
    n_dim, n_tag, notes = 0, 0, []
    for vid, dids in sorted(sources.items()):
        src = doc.GetElement(IO.to_id(vid))
        if src is None:
            continue
        ids = [IO.to_id(i) for i in sorted(set(dids))]
        tag_ids = []
        if tags:
            for g in FilteredElementCollector(doc, src.Id).OfClass(IndependentTag):
                try:
                    hosts = set(IO.eid(i) for i in g.GetTaggedLocalElementIds())
                except Exception:
                    continue
                if hosts & items and not hosts & tagged_here:
                    tag_ids.append(g.Id)
                    tagged_here.update(hosts)
        for group, is_tag in ((ids, False), (tag_ids, True)):
            if not group:
                continue
            try:
                got = ElementTransformUtils.CopyElements(src, List[ElementId](group), view, Transform.Identity,
                                                         CopyPasteOptions())
            except Exception as ex:
                notes.append(u"{0}: {1} could not be copied ({2})".format(
                    src.Name, u"tags" if is_tag else u"dimensions", ex))
                continue
            if is_tag:
                n_tag += got.Count
            else:
                n_dim += got.Count
    return n_dim, n_tag, notes


ELEV_KINDS = {"elev_levels": "exterior", "elev_overall": "exterior", "elev_openings": "interior",
              "elev_heights": "interior", "elev_across": "grid_chain", "elev_grids": "grid_chain"}


def elevation_snapshot(doc, view, disc, data, planned):
    """What the window draws for an elevation / section, in its frame (scene.build's snapshot shape): walls and
    the required items as outlines, levels and grids, the dimensions there and the planned strings, and each
    required item's status."""
    from autodim import app as A
    from autodim import scene as S
    from autodim import tidy_io as TI
    from Autodesk.Revit.DB import FilteredElementCollector, Wall
    fr = IO.view_frame(view)
    p2m = R.paper_to_model
    walls = []
    for w in FilteredElementCollector(doc, view.Id).OfClass(Wall):
        b = IO.box2d(fr, w.get_BoundingBox(view))
        if b is None:
            continue
        walls.append({"id": IO.eid(w.Id), "poly": [(b[0], b[1]), (b[2], b[1]), (b[2], b[3]), (b[0], b[3])],
                      "exterior": False, "structural": False, "type": IO._type_name(w.WallType)})
    marks, cov = [], []
    for x in data["results"]:
        e = IO.element(doc, x.item.id)
        b = IO.box2d(fr, e.get_BoundingBox(view)) if e is not None else None
        if b is None:
            continue
        c = ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0)
        marks.append({"id": x.item.id, "pt": c, "kind": "item", "label": x.item.label, "box": b,
                      "r": max(min(b[2] - b[0], b[3] - b[1]) / 2.0, p2m(0.03, view.Scale))})
        need = u", ".join(u"height" if abs(v[1]) > 0.5 else u"across" for v in x.missing)
        cov.append({"id": x.item.id, "pt": c, "status": x.status, "label": x.item.label,
                    "text": (need + u" missing") if need else u"located", "r": p2m(0.08, view.Scale)})
    r = p2m(0.25, view.Scale)
    cb = content_box(doc, view)
    grids = []
    for g in data["datums"]:
        p0, p1 = g.p0, g.p1
        if cb is not None:                  # levels and grids trimmed to what the view shows, and a margin
            m = p2m(1.5, view.Scale)
            if abs(p1[1] - p0[1]) < abs(p1[0] - p0[0]):
                p0, p1 = (cb[0] - m, p0[1]), (cb[2] + m, p1[1])
            else:
                p0, p1 = (p0[0], cb[1] - m), (p1[0], cb[3] + m)
        grids.append({"id": g.id, "name": g.name, "p0": p0, "p1": p1, "b0": True, "b1": True, "r": r})
    existing = []
    for st in TI.read(doc, view)["strings"]:
        a = (st.u[0] * st.a + st.n[0] * st.pos, st.u[1] * st.a + st.n[1] * st.pos)
        b = (st.u[0] * st.b + st.n[0] * st.pos, st.u[1] * st.b + st.n[1] * st.pos)
        existing.append({"a": a, "b": b})
    return {"view": view.Name, "view_id": IO.eid(view.Id), "scale": view.Scale, "walls": walls, "openings": [], "rooms": [], "marks": marks, "grids": grids,
            "existing": existing, "coverage": cov, "alternates": [],
            "planned": [S.planned_record(d, ELEV_KINDS, A.dim_id) for d in planned]}


def mark_unsure(doc, unsure):
    """Ask which discipline each unsure family belongs to, then write it into the families or on the elements.
    Returns a list of report lines."""
    from odishared import prepfamily as PF
    fams = {}
    for u in unsure:
        fams.setdefault((u.family_name, u.in_place), []).append(u)
    answers = []
    order = sorted(fams.items(), key=lambda kv: (not kv[1][0].candidate, kv[0]))
    for (fname, in_place), us in order:
        guess = us[0].guess
        pick = forms.CommandSwitchWindow.show(
            list(R.DISCIPLINES) + [u"Skip", u"Skip the rest"],
            message=u"{0} ({1} here){2}: shown on which discipline's plans?".format(
                fname, len(us), u", looks like " + guess if guess else u""), recognize_access_key=False)
        if not pick or pick == u"Skip the rest":
            break
        if pick != u"Skip":
            answers.append((fname, in_place, us, pick))
    if not answers:
        return []
    where = forms.CommandSwitchWindow.show(
        [u"In the families (every placement)", u"Only on these elements"],
        message=u"Where should the discipline be saved?", recognize_access_key=False)
    if not where:
        return []
    lines = []
    in_family = where.startswith(u"In the families")
    on_elements = []
    for fname, in_place, us, d in answers:
        if in_family and not in_place:
            try:
                PF.mark_discipline(doc, doc.Application, doc.GetElement(us[0].family_id), d)
                lines.append(u"{0}: ODI Family Discipline = {1}".format(fname, d))
                continue
            except Exception as ex:
                lines.append(u"{0}: family not changed ({1}); marked on the elements".format(fname, ex))
        on_elements.append((fname, us, d))
    if on_elements:
        with revit.Transaction(u"ODI Discipline"):
            P.ensure_discipline_param(doc, doc.Application)
            for fname, us, d in on_elements:
                n = sum(1 for u in us if P.set_value(doc.GetElement(IO.to_id(u.id)), P.DISCIPLINE, d))
                lines.append(u"{0}: ODI Discipline = {1} on {2} element(s)".format(fname, d, n))
    return lines


def run(shift_click=False):
    doc = revit.doc
    uidoc = revit.uidoc
    view = doc.ActiveView
    if not IO.is_checkable(view):
        forms.alert(u"Open a plan, elevation or section view first.", title=TITLE)
        return
    disc, ask, tier, kind = profile(doc, view)
    if shift_click or ask:
        disc = forms.CommandSwitchWindow.show(list(R.DISCIPLINES), message=u"Check against the rules for:",
                                              recognize_access_key=False)
        if not disc:
            return
    out = script.get_output()
    for _ in range(3):              # report, act, report again after marking disciplines
        data = run_check(doc, view, disc, tier, kind)
        out.freeze()
        report(out, view, disc, tier, kind, data)
        out.unfreeze()
        bad = [x for x in data["results"] if x.status != "covered"]
        acts = []
        if bad and IO.is_plan(view):
            acts.append(u"Dimension the missing (to nearest grid)")
        if bad:
            acts.append(u"Select the missing")
        if data["unsure"]:
            acts.append(u"Say which discipline (unsure elements)")
        if not acts:
            return
        pick = forms.CommandSwitchWindow.show(acts + [u"Done"], message=u"{0} to dimension, {1} unsure.".format(
            len(bad), len(data["unsure"])), recognize_access_key=False)
        if not pick or pick == u"Done":
            return
        if pick.startswith(u"Select"):
            from System.Collections.Generic import List
            from Autodesk.Revit.DB import ElementId
            ids = List[ElementId]([IO.to_id(x.item.id) for x in bad])
            uidoc.Selection.SetElementIds(ids)
            return
        if pick.startswith(u"Dimension"):
            with revit.Transaction(u"ODI Dimension Check: dimension the missing"):
                made, none, failed = dimension_missing(doc, view, disc, data)
            out.print_md(u"**Placed {0} dimension(s).** {1} item(s) need one by hand (partitions, no edge references, "
                         u"too close to a grid, or no grid). {2}".format(made, len(none),
                                                                u"Failed: " + u"; ".join(failed[:5]) if failed else u""))
            continue
        if pick.startswith(u"Say"):
            for line in mark_unsure(doc, data["unsure"]):
                out.print_md(u"- " + line)
            continue
