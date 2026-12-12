# -*- coding: utf-8 -*-
"""Auto Dimension: dimension the active plan view by the rules of its discipline (autodim.rules).

Click: rules of the discipline read from the view. Shift-click: pick the discipline first.
Everything is one transaction, so one undo takes it all back, and dimensions already in the view
are not doubled when the tool runs again.
"""

from pyrevit import forms, revit, script

from autodim import planner as PL
from autodim import lean as LN
from autodim import revit_io as IO
from autodim import rules as R
from autodim import presets_io as PSIO
from odishared import params as P


class _RuleItem(forms.TemplateListItem):
    @property
    def name(self):
        r = self.item
        return r.label if r.built else u"{0}  (planned, not built yet)".format(r.label)


def _pick_discipline(detected):
    return forms.CommandSwitchWindow.show(list(R.DISCIPLINES), message=u"Dimension rules for:",
                                          recognize_access_key=False) or None


def run(shift_click=False):
    doc = revit.doc
    view = doc.ActiveView
    if not IO.is_plan(view):
        forms.alert(u"Open a floor, ceiling or structural plan view first.", title=u"Auto Dimension")
        return

    disc, ask = R.detect_discipline(*IO.view_info(view, R.VIEW_PARAM))
    save_disc = False
    if shift_click or ask:   # coordination views: the user says which rules apply
        disc = _pick_discipline(disc)
        if not disc:
            return
        save_disc = forms.alert(
            u"Use {0} rules for this view from now on?\n\nSaved in the view's ODI Dim Rules parameter, so the "
            u"tool won't ask again (shift-click to change it).".format(disc),
            title=u"Auto Dimension", yes=True, no=True)
    rs = PSIO.ruleset(doc, disc)
    tier = R.tier(view.Scale, IO.parent_scale(doc, view))
    kind = R.view_kind(IO.is_ceiling(view), view.Name, IO.level_name(view))
    rules = rs.for_view(tier, kind)
    if not rules:
        forms.alert(u"No {0} rules apply to a {1} {2} view.".format(disc, tier, kind), title=u"Auto Dimension")
        return

    picked = forms.SelectFromList.show(
        [_RuleItem(r, checked=r.on and r.built) for r in rules],
        title=u"Auto Dimension - {0}, {1} scale, {2} plan  ({3})".format(disc, tier, kind, view.Name),
        button_name=u"Dimension", multiselect=True)
    if not picked:
        return
    planned = [r for r in picked if not r.built]
    picked = [r for r in picked if r.built]

    if not any(r.kind in ("exterior", "interior", "callout") for r in picked) and not IO.read_grids(doc, view)[0]:
        forms.alert(u"No grids are visible in this view, and the rules picked measure from the grids.",
                    title=u"Auto Dimension")
        return
    with revit.Transaction(u"ODI Auto Dimension"):
        try:
            added = P.ensure_dim_params(doc, doc.Application)
        except Exception as ex:
            added = [u"(could not add the ODI Dim parameters: {0})".format(ex)]
        saved = save_disc and P.set_value(view, P.DIM_RULES, disc)
        rep = dimension_view(doc, view, rs, picked, tier)

    lines = [u"{0} plan, {1}, {2} scale.".format(disc, view.Name, tier), u""]
    for r in picked:
        lines.append(u"{0}: {1}".format(r.label, rep["made"].get(r.key, 0)))
    if rep["already"]:
        lines.append(u"Already dimensioned, left alone: {0}".format(rep["already"]))
    if rep["spacing"] < 1.0:
        lines.append(u"String spacing tightened to {0:.0%} to stay inside the title block".format(rep["spacing"]))
    if rep["bleed"]:
        lines.append(u"Still past the title block edge: {0} strings - move the viewport or the crop".format(rep["bleed"]))
    if rep["tags_moved"] or rep["tags_stuck"]:
        lines.append(u"Tags / text moved out of the strings: {0}{1}".format(
            rep["tags_moved"], u", could not clear {0}".format(rep["tags_stuck"]) if rep["tags_stuck"] else u""))
    if rep.get("text_moved"):
        lines.append(u"Dimension text moved outside segments too short to hold it: {0}".format(rep["text_moved"]))
    if rep["grids_moved"]:
        lines.append(u"Grid ends moved out to make room: {0}".format(rep["grids_moved"]))
    if rep["rotated"]:
        lines.append(u"Elements rotated off the grids, not dimensioned: {0}".format(rep["rotated"]))
    if rep["arc_grids"]:
        lines.append(u"Curved grids and walls: {0} string(s)".format(rep.get("curved_made", 0)))
    if saved:
        lines.append(u"Saved {0} as this view's ODI Dim Rules.".format(disc))
    if added:
        lines.append(u"Parameters added to the project: " + u", ".join(added))
    for n in rep["notes"][:10]:
        lines.append(n)
    if planned:
        lines.append(u"Not built yet: " + u", ".join(r.label for r in planned))
    if rep["failed"]:
        lines += [u"", u"Could not place {0}:".format(len(rep["failed"]))] + rep["failed"][:10]
    out = script.get_output()          # the result goes in pyRevit's output, not a dialog (docs/UI_STANDARD.md)
    out.set_title(u"Auto Dimension")
    print(u"\n".join(lines))


def dimension_view(doc, view, rs, picked, tier, skip=(), theme=None, add=(), hand=(), moves=None,
                   reconcile=False):
    """Plan and place the picked rules in the view. Call inside an open transaction. Returns a report dict.
    skip: dim_id()s of planned strings to leave out; add: dim_id()s of alternatives to place as well (the
    assistant window's choices). theme: a lean.THEMES key - the locate-everything engine plans the partitions,
    doors, columns and items instead of the separate partition and item-to-grid rules."""
    return write_plan(doc, view, rs, plan_view(doc, view, rs, picked, tier, theme, hand), skip, add, moves,
                      reconcile)


def dim_id(d):
    """A planned string's identity, stable between two plans of the same view."""
    return u"{0}|{1}".format(d.rule_key, u",".join(u"{0}:{1}".format(r[0], r[1]) + (u":{0}".format(r[2])
                                                                                    if len(r) > 2 else u"")
                                                for r in d.refs))


COLUMN_CATS = ("OST_StructuralColumns", "OST_Columns")
FURNITURE_PLAN_CATS = ((("OST_PlumbingFixtures", "OST_SpecialityEquipment", "OST_Casework"), "item"),
                       (("OST_FurnitureSystems", "OST_Furniture"), "furniture"))
AISLE_RULE = "lean_aisles"      # clear aisle widths (planner.aisle_dims)
FURNITURE_KINDS = ("to_grid",)
RESTROOM_KINDS = ("to_grid", "interior", "callout")   # a restroom plan also sets out its partitions      # rule kinds a furniture plan keeps: its items (the engine places them)


def plan_view(doc, view, rs, picked, tier, theme=None, hand=()):
    """Read the view and plan the strings, writing nothing (the reads make throw-away dimensions, so call it
    inside a transaction; the window rolls that back). Returns a plan dict for write_plan / the preview.

    Order of space (rulebook section 7): the dimension strings are planned first; if the view is on a sheet
    (or has an annotation crop) and the stack would run past the title block, the string spacing is
    tightened (down to rs.min_spacing_ratio); grid ends then move out past the strings; last, tags and text
    in a string's path scoot over across it."""
    scale = view.Scale
    p2m = R.paper_to_model
    z = IO.view_z(view)
    rep = {"made": {}, "failed": [], "notes": [], "already": 0, "grids_moved": 0, "rotated": 0, "arc_grids": 0,
           "spacing": 1.0, "bleed": 0, "tags_moved": 0, "tags_stuck": 0}

    grids, grid_by_id, rep["arc_grids"] = IO.read_grids(doc, view)
    fams = PL.families(grids, rs.tol_ft)
    vp = R.view_purpose(IO.is_ceiling(view), view.Name)
    if vp in (R.FURNITURE, R.RESTROOM):
        # a furniture plan sets out the furniture from its room's walls, a restroom plan its stalls, fixtures and
        # openings: the shell and the grids are dimensioned on the floor plan, not here (03_Engine.md 10, 12)
        keep = FURNITURE_KINDS if vp == R.FURNITURE else RESTROOM_KINDS
        shell = [r for r in picked if r.kind not in keep]
        picked = [r for r in picked if r.kind in keep]
        if shell:
            rep["notes"].append(u"{0} plan: left out the shell and grid rules ({1})".format(
                u"Furniture" if vp == R.FURNITURE else u"Restroom", u", ".join(r.label for r in shell)))

    # read once
    item_by_id, wall_refs, pwalls, fwalls, ops, rooms = {}, {}, [], [], [], []
    ext_rules = dict((r.rank, r) for r in picked if r.kind == "exterior")
    in_rules = [r for r in picked if r.kind in ("interior", "callout")]
    if ext_rules or in_rules or theme:
        pwalls, wall_refs, notes = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
        rep["notes"] += notes
        fwalls = IO.exterior_fwalls(pwalls)
    if ext_rules:
        if fwalls:
            ops, by_id = IO.read_openings(doc, view, set(w.id for w in fwalls))
            item_by_id.update(by_id)
        else:
            rep["notes"].append(u"No exterior walls (wall type Function = Exterior) in this view.")
    if any(r.clear for r in in_rules):
        rooms = IO.read_rooms(doc, view, R.ROOM_CLEAR_PARAM, R.needs_finish_faces)
    bounds = IO.crop_box_rect(view)
    inner_dims, lean_out = [], None
    counted = set()
    cg = [r for r in picked if r.kind == "ceiling_grid"]
    if cg:
        # reflected ceiling plans: each ceiling grid set out from the nearest finish wall face; the lights in it
        # located by tile counts (text), not strings (decided 2026-12-11)
        if not pwalls:
            pwalls, wrefs, notes = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
            wall_refs.update(wrefs)
        ceils = IO.read_tile_floors(doc, view, wall_refs, ceilings=True)
        inner_dims += PL.tile_dims(ceils, pwalls, cg[0].key, bounds, rs.tol_ft, p2m(rs.first_string_in, scale))
        lts, lt_ids = IO.read_items(doc, view, ("OST_LightingFixtures",))
        tnotes, cnt, off = PL.tile_counts(ceils, pwalls, [(it.id, it.pt, IO._names(lt_ids[it.id])) for it in lts])
        counted = set(cnt)
        rep["text_notes"] = tnotes
        if counted:
            rep["notes"].append(u"{0} light(s) in gridded ceilings located by tile count ({1} note(s))".format(
                len(counted), len(tnotes)))
        if off:
            rep["notes"].append(u"To look at: {0} light(s) off the ceiling grid - {1}".format(
                len(off), u", ".join(sorted(set(w for _i, w in off)))))
            rep["off_grid_lights"] = [i for i, _w in off]
    if theme:
        lean_out = _lean(doc, view, rs, picked, theme, pwalls, grids, item_by_id, bounds, skip=counted)
        inner_dims += lean_out["dims"]
        wall_refs.update(lean_out.get("panel_refs", {}))
    for r in in_rules:
        if r.clear:
            inner_dims += PL.clear_dims(rooms, pwalls, r.key, rs.finish_note, p2m(0.5, scale), tol=rs.tol_ft)
        if theme and r.kind == "interior":
            continue                       # the engine locates the partitions
        inner_dims += PL.interior(pwalls, r.key, "callout" if r.kind == "callout" else "corner", fams, bounds,
                                  rs.tol_ft, p2m(rs.first_string_in, scale), r.structural_only)
    if in_rules and not any(r.structural_only for r in in_rules):
        # wall end conditions: where a wall stops short (a stub, a finish wall at an opening) and the edges of the
        # openings in it (doors, windows, curtain wall doors and panels), located along its run
        cws = IO.read_curtain_walls(doc, view, wall_refs)
        wops, wop_by_id = IO.read_wall_openings(doc, view)
        wops = [op for op in wops if not op.curtain]     # curtain wall doors: the total opening, grid to grid
        if theme:
            wops = []                                    # the engine locates the doors and windows in walls
        else:
            wops, typ = _typical_doors(wops, pwalls)
            if typ:
                rep["door_note"] = LN.TYP_DOOR_NOTE
                rep["notes"].append(u"{0} door(s) {1}: no strings, the note covers them".format(
                    len(typ), LN.TYP_DOOR_NOTE))
        item_by_id.update(dict((op.id, wop_by_id[op.id]) for op in wops))
        inner_dims += PL.wall_ends(pwalls + cws, in_rules[0].key, bounds, rs.tol_ft, p2m(rs.first_string_in, scale),
                                   ops=wops)
        if not theme:       # casework to the nearest wall faces (the engine locates items itself)
            cases, case_by_id = IO.read_casework(doc, view)
            item_by_id.update(case_by_id)
            inner_dims += PL.casework_dims(cases, pwalls, in_rules[0].key, bounds, rs.tol_ft,
                                           p2m(rs.first_string_in, scale))
    if vp == R.FINISH and picked:
        # finish plans: tile floors set out from the walls, and floor finish edges that are not under a wall
        if not pwalls:
            pwalls, wall_refs, notes = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
            rep["notes"] += notes
        tfloors = IO.read_tile_floors(doc, view, wall_refs)
        inner_dims += PL.tile_dims(tfloors, pwalls, (in_rules or picked)[0].key, bounds, rs.tol_ft,
                                   p2m(rs.first_string_in, scale))
    items_by_rule = {}
    for r in picked:
        if theme and r.kind == "to_grid":
            continue                       # the engine locates the items
        if r.kind in ("to_grid", "to_edge"):
            # an element marked for another discipline (ODI Discipline / ODI Family Discipline) is not this plan's,
            # nor one the rule does not take (its ODI Item Key / name: curbs, drains)
            items, by_id = IO.rule_items(doc, view, r, rs.discipline, R, P.ITEM_KEY, P.FAMILY_ITEM)
            items = [it for it in items if it.id not in counted]        # lights the tile counts locate
            item_by_id.update(by_id)
            if r.kind == "to_grid":
                items_by_rule[r.key] = items
            else:
                eitems, erefs, notes = IO.read_edge_items(doc, view, list(by_id.values()), fams, grid_by_id, z)
                wall_refs.update(erefs)
                rep["notes"] += notes
                items_by_rule[r.key] = list(eitems.values())
        elif r.kind == "main":
            # pipe / duct mains: centreline to the nearest parallel grid, rule.min_size_in and up
            mains, mrefs, by_id, no_ref = IO.read_mains(doc, view, r, rs.discipline, R)
            if no_ref:
                rep["notes"].append(u"{0}: {1} main(s) left out, Revit gives no centreline to dimension to (mains "
                                    u"in a linked model)".format(r.label, no_ref))
            wall_refs.update(mrefs)
            item_by_id.update(by_id)
            items_by_rule[r.key] = mains
        elif r.kind == "roof_edge":
            roofs, rrefs = IO.read_roofs(doc, view, r.words)
            wall_refs.update(rrefs)
            items_by_rule[r.key] = roofs
        elif r.kind in ("stair", "shaft", "demo"):
            if r.kind == "demo" and vp != R.DEMOLITION:
                continue                                # partial demolition extents: demolition plans only
            if r.kind in ("shaft", "demo") and not pwalls:
                pwalls, wrefs, notes = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
                wall_refs.update(wrefs)
            if r.kind == "stair":
                runs = IO.read_stair_runs(doc, view, wall_refs)
                d, skip = PL.stair_dims(fams, runs, r.key, scale, p2m, rs.min_gap_in, r.paper_offset_in)
                inner_dims += d
                if skip:
                    rep["notes"].append(u"{0} stair run(s) at an angle to every grid: not dimensioned".format(len(skip)))
            elif r.kind == "shaft":
                d, bare = PL.shaft_dims(fams, IO.read_shafts(doc, view), pwalls, r.key, scale, p2m, rs.min_gap_in)
                inner_dims += d
                if bare:
                    rep["notes"].append(u"{0} shaft(s) with no wall faces around them: not dimensioned".format(len(bare)))
            else:
                inner_dims += PL.demo_dims(fams, pwalls, r.key, p2m(r.paper_offset_in, scale))
        elif r.kind == "beam":
            beams, by_id = IO.read_beams(doc, view)
            item_by_id.update(by_id)
            items_by_rule[r.key] = beams
            moment = sum(1 for b in beams if any(b.moment))
            loose = [b for b in beams if b.free and not any(u"CANTILEVER" in (c or u"").upper() for c in b.moment)]
            if moment:
                rep["notes"].append(u"{0} beam(s) with moment / cantilever connections: Revit draws their symbols"
                                    .format(moment))
            if loose:
                rep["notes"].append(u"To look at: {0} cantilevered beam(s) with no Cantilever Moment connection set "
                                    u"(their free end is dimensioned; the symbol is the engineer's to set)"
                                    .format(len(loose)))
        elif r.kind == "slab_edge":
            slabs = IO.read_slabs(doc, view, wall_refs)
            d, bare = PL.slab_dims(fams, slabs, r.key, scale, p2m, rs.min_gap_in)
            inner_dims += d
            if bare:
                rep["notes"].append(u"{0} slab opening(s) with no slab faces found: not dimensioned".format(bare))
        elif r.kind == "parapet":
            if not pwalls:
                pwalls, wrefs, notes = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
                wall_refs.update(wrefs)
            inner_dims += PL.parapet_dims(pwalls, r.key, scale, p2m)

    def plan(k):
        first_ft = p2m(rs.first_string_in, scale) * k
        gap_ft = p2m(rs.string_gap_in, scale) * k
        dims, outline, grid_dims, rotated = [], {}, [], []
        if fwalls:
            dims, outline = PL.exterior(fwalls, ops, tier, ext_rules, scale, p2m, first_ft, gap_ft, R.SMALL,
                                        reach_ft=p2m(rs.reach_in, scale), tol=rs.tol_ft)
        for r in picked:
            if r.kind == "grid_chain":
                grid_dims += PL.grid_chain(fams, r, scale, p2m, outline, first_ft, gap_ft)
            elif r.kind == "grid_overall":
                grid_dims += PL.grid_overall(fams, r, scale, p2m, outline, first_ft, gap_ft)
            elif r.kind == "to_grid" and r.key in items_by_rule:
                d, s = PL.to_grid(fams, items_by_rule[r.key], r, scale, p2m, rs.min_gap_in)
                dims += d
                rotated += s
            elif r.kind == "to_edge":
                d, s, _on, _none = PL.to_edge(fams, items_by_rule[r.key], r, scale, p2m, rs.min_gap_in)
                dims += d
                rotated += s
            elif r.kind == "roof_edge" and r.key in items_by_rule:
                dims += PL.roof_dims(fams, items_by_rule[r.key], r, scale, p2m, rs.min_gap_in)
            elif r.kind == "beam" and r.key in items_by_rule:
                d, s = PL.beam_dims(fams, items_by_rule[r.key], r, scale, p2m, rs.min_gap_in)
                dims += d
                rotated += s
            elif r.kind == "main" and r.key in items_by_rule:
                d, s = PL.mains_to_grid(fams, items_by_rule[r.key], r, scale, p2m, rs.min_gap_in)
                dims += d
                rotated += s
        return dims + inner_dims, grid_dims, outline, rotated

    dims, grid_dims, outline, rotated = plan(1.0)

    # keep inside the title block / annotation crop: tighten the spacing if the stack runs past it
    limit = IO.view_limit(doc, view, rs)
    extra = p2m(rs.grid_clear_in + rs.bubble_in, scale) if grid_dims else 0.0
    if limit and outline:
        k, tight = PL.fit_factor(outline, dims + grid_dims, limit, extra)
        if k < 1.0:
            k = max(k, rs.min_spacing_ratio)
            dims, grid_dims, outline, rotated = plan(k)
            rep["spacing"] = k
    rep["rotated"] = len(set(rotated))
    if limit:
        rep["bleed"] = len(PL.outside(limit, dims + grid_dims))

    existing = IO.existing_dims(doc, view)
    placed = PL.drop_existing(dims + grid_dims, existing, p2m(0.25, scale))
    rep["already"] = len(dims) + len(grid_dims) - len(placed)
    alternates = []
    if lean_out is not None:
        alternates = PL.drop_existing(lean_out["alternates"], existing, p2m(0.25, scale))
        # what this plan leaves without a dimension and why: by reason, with the kinds of element
        rep["notes"] += LN.left_out_lines(lean_out.get("left_out") or [])
        if lean_out.get("door_note"):
            rep["door_note"] = lean_out["door_note"]
        rep["left_out"] = lean_out.get("left_out") or []
    if hand:                      # strings picked by hand in the window (Add string)
        hd, hn = hand_dims(doc, view, rs, hand, pwalls, wall_refs, grids, item_by_id, z,
                           [(d.a, d.b) for d in placed] + [(a, b) for _k, a, b in existing])
        placed += hd
        rep["notes"] += hn
    PL.mark_existing(placed, pwalls)
    return {"rep": rep, "placed": placed, "grid_dims": [d for d in placed if d in grid_dims], "outline": outline,
            "alternates": alternates, "lean": lean_out["metrics"] if lean_out else None,
            "unlocated": lean_out["unlocated"] if lean_out else [],
            "marks": lean_out["marks"] if lean_out else [],
            "limit": limit, "grid_by_id": grid_by_id, "item_by_id": item_by_id, "wall_refs": wall_refs, "z": z,
            "existing": existing, "pwalls": pwalls, "ops": ops, "grids": grids, "rooms": rooms,
            "already_dims": [d for d in dims + grid_dims if d not in placed]}


def _typical_doors(ops, pwalls):
    """(openings that still need strings, ids the typical-door note covers)."""
    by_id = dict((w.id, w) for w in pwalls)
    keep, typ = [], []
    for op in ops:
        host = by_id.get(op.host)
        if host is not None and not host.exterior:
            n = host.dir
            u = PL.canon(PL.normal(n))
            if LN.typical_door(op, host, pwalls, n, u):
                typ.append(op.id)
                continue
        keep.append(op)
    return keep, typ


def place_texts(doc, view, notes, near_ft=0.5):
    """Text notes [(text, (x, y))] in the view, centred on their points; one already there with the same text
    near the point is kept, not doubled. Returns how many were placed."""
    from Autodesk.Revit.DB import (FilteredElementCollector, TextNote, TextNoteOptions, ElementTypeGroup,
                                   HorizontalTextAlignment, XYZ)
    have = [(t.Text.strip(), t.Coord) for t in FilteredElementCollector(doc, view.Id).OfClass(TextNote)]
    z = IO.view_z(view)
    opt = TextNoteOptions(doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType))
    opt.HorizontalAlignment = HorizontalTextAlignment.Center
    n = 0
    for text, (x, y) in notes:
        p = XYZ(x, y, z)
        if any(t == text and abs(c.X - x) < near_ft and abs(c.Y - y) < near_ft for t, c in have):
            continue
        TextNote.Create(doc, view.Id, p, text, opt)
        n += 1
    return n


def place_door_note(doc, view, text, limit=None):
    """The typical-door note, once per view: at the lower left inside the crop (or title-block limit). Returns
    True when it was placed, False when the view has it already."""
    from Autodesk.Revit.DB import FilteredElementCollector, TextNote, ElementTypeGroup, XYZ
    for t in FilteredElementCollector(doc, view.Id).OfClass(TextNote):
        if (t.Text or u"").strip().upper() == text.upper():
            return False
    rect = limit or IO.crop_box_rect(view)
    z = IO.view_z(view)
    if rect:
        pad = R.paper_to_model(0.5, view.Scale)
        pt = XYZ(rect[0][0] + pad, rect[0][1] + pad, z)
    else:
        pt = XYZ(0, 0, z)
    TextNote.Create(doc, view.Id, pt, text, doc.GetDefaultElementTypeId(ElementTypeGroup.TextNoteType))
    return True


def reconcile_records(doc, view):
    """The dimensions in the view that reconcile may change (revit_io.existing_records). On a furniture plan the
    ones flagged as not this plan's (lean.off_purpose) are left out: the user decided those are flagged and
    removed only on their own click (2026-12-11), so reconcile neither moves, de-duplicates nor corrects them.
    Returns (records, number left alone)."""
    recs = IO.existing_records(doc, view)
    purpose = R.view_purpose(IO.is_ceiling(view), view.Name)
    if purpose != R.FURNITURE:
        return recs, 0
    try:
        flagged = set(did for did, _w in LN.off_purpose(
            [(r["id"], r["kinds"], r["note"]) for r in IO.dim_kinds(doc, view)], purpose))
    except Exception:
        return recs, 0
    keep = [r for r in recs if r[0] not in flagged]
    return keep, len(recs) - len(keep)


def write_plan(doc, view, rs, plan, skip=(), add=(), moves=None, reconcile=False):
    """Place a plan_view() plan (inside an open transaction), leaving out the dim_id()s in skip and adding the
    alternatives in add. moves: {dim_id: (dx, dy)} - strings the user dragged to another offset. reconcile: the
    dimensions already in the view are moved, rebuilt, de-duplicated or corrected to the plan first
    (planner.reconcile), each change listed in rep["reconciled"]."""
    scale = view.Scale
    p2m = R.paper_to_model
    rep = plan["rep"]
    skip, add = set(skip), set(add)
    placed = [d for d in plan["placed"] if dim_id(d) not in skip] + \
        [d for d in plan.get("alternates", []) if dim_id(d) in add]
    grid_dims = [d for d in plan["grid_dims"] if dim_id(d) not in skip]
    if reconcile:
        recs, flagged = reconcile_records(doc, view)
        acts, drop = PL.reconcile(placed + list(plan.get("already_dims") or []), recs, p2m(0.25, scale), dim_id)
        rep["reconciled"] = IO.do_reconcile(doc, view, acts)
        if flagged:
            rep["reconciled"].append(u"Left alone: {0} dimension(s) flagged as not this plan's (Remove them one by "
                                     u"one in the list)".format(flagged))
        placed = [d for d in placed if dim_id(d) not in drop]
    for d in placed:            # strings dragged in the window: their line moves, the references stay
        off = (moves or {}).get(dim_id(d))
        if off:
            d.a = (d.a[0] + off[0], d.a[1] + off[1])
            d.b = (d.b[0] + off[0], d.b[1] + off[1])
    grid_by_id, z = plan["grid_by_id"], plan["z"]

    # grids make room for the strings
    if plan["outline"] and grid_dims:
        clash = []
        rep["grids_moved"] = IO.make_grid_room(view, grid_by_id, PL.grid_room(grid_dims, p2m(rs.grid_clear_in, scale)),
                                               clash)
        if clash:
            rep["notes"].append(u"To look at: linked grid(s) {0} end inside the strings - the link's own, not "
                                u"changed".format(u", ".join(sorted(set(clash)))))

    dim_type = IO.ruleset_dim_type(doc, rs)
    made, created = [], []
    for d in placed:
        try:
            created.append((d, IO.create(doc, view, d, grid_by_id, plan["item_by_id"], dim_type, z,
                                         plan["wall_refs"])))
        except Exception as ex:
            rep["failed"].append(u"{0}: {1}".format(d.rule_key, ex))
    doc.Regenerate()            # Revit drops a dimension whose references it can't keep: count only what stayed
    for n, (d, e) in enumerate(created):
        if e is not None and e.IsValidObject:
            # a string must read what the plan has: a reference on the wrong plane of a family draws a string that
            # looks right and reads wrong, so it is removed and reported (03_Engine.md section 10, lesson 9)
            try:
                wrong = IO.wrong_values(doc, view, e, d, z)
            except Exception:
                wrong = []
            if wrong:
                doc.Delete(e.Id)
                created[n] = (d, None)
                rep["failed"].append(u"{0}: removed, it {1} (references {2})".format(
                    d.rule_key, u"; ".join(wrong[:3]), u", ".join(str(r[1]) for r in d.refs)))
                rep["wrong"] = rep.get("wrong", 0) + 1
                continue
            rep["made"][d.rule_key] = rep["made"].get(d.rule_key, 0) + 1
            made.append(d)
            if getattr(d, "min_seg", None):       # text that won't fit between its witness lines moves out
                try:
                    rep["text_moved"] = rep.get("text_moved", 0) + IO.place_short_text(e, d.min_seg)
                except Exception:
                    pass
        else:
            rep["failed"].append(u"{0}: Revit removed it (references {1})".format(
                d.rule_key, u", ".join(str(r[1]) for r in d.refs)))

    if rep.get("arc_grids") or any(u"curved walls" in n for n in rep["notes"]):
        try:
            n, cn = IO.place_curved(doc, view, plan.get("grids") or [], grid_by_id,
                                    p2m(rs.first_string_in, scale), z)
            rep["curved_made"] = n
            rep["notes"] += cn
        except Exception as ex:
            rep["notes"].append(u"Curved grids / walls not dimensioned: {0}".format(ex))
    if rep.get("text_notes"):
        try:
            rep["text_placed"] = place_texts(doc, view, rep["text_notes"])
        except Exception as ex:
            rep["notes"].append(u"Tile count notes not placed: {0}".format(ex))
    if rep.get("door_note") and plan.get("note_ok", True):
        try:
            rep["door_note_placed"] = place_door_note(doc, view, rep["door_note"], plan["limit"])
        except Exception as ex:
            rep["notes"].append(u"Typical door note not placed: {0}".format(ex))

    # dimension text clear of other text, tags and dimension lines (textfit)
    if made:
        try:
            doc.Regenerate()
            rep["text_cleared"], rep["text_stuck"] = IO.arrange_text(
                doc, view, [e for _d, e in created if e is not None and e.IsValidObject])
            if IO.LAST_TEXT.get("on_model"):
                rep["notes"].append(u"{0} dimension text(s) had no spot clear of walls and fixtures; left clear of "
                                    u"other text".format(IO.LAST_TEXT["on_model"]))
        except Exception as ex:
            rep["notes"].append(u"Text placement skipped: {0}".format(ex))

    # annotations give up their place
    if made:
        bands = [PL.band(d, p2m(rs.path_half_in, scale), p2m(rs.path_end_in, scale)) for d in made]
        moves, stuck = PL.clear_path(IO.read_annotations(doc, view), bands, p2m(rs.clear_margin_in, scale),
                                     limit=plan["limit"])
        rep["tags_moved"] = IO.move_annotations(doc, moves)
        rep["tags_stuck"] = len(stuck)
    return rep


def hand_dims(doc, view, rs, hand, pwalls, wall_refs, grids, item_by_id, z, others):
    """Strings picked by hand: hand = [[(kind, element id), ...], ...] in the order clicked. Reads the walls when
    the plan did not, and the picked fixtures / doors. Returns (dims, notes)."""
    from Autodesk.Revit.DB import FamilyInstance
    if not pwalls and any(k == "wall" for h in hand for k, _i in h):
        pw, refs, _n = IO.read_walls(doc, view, z, R.WALL_DATUM_PARAM)
        pwalls[:] = pw
        wall_refs.update(refs)
    walls = dict((w.id, w) for w in pwalls)
    gr = dict((g.id, g) for g in grids)
    items = {}
    for h in hand:
        for k, i in h:
            if k != "item" or i in items:
                continue
            e = IO.element(doc, i)                      # a linked fixture or door too
            if isinstance(IO.real(e), FamilyInstance):
                tr = e.GetTransform()
                items[i] = PL.PickItem(i, (tr.Origin.X, tr.Origin.Y), (tr.BasisX.X, tr.BasisX.Y),
                                       (tr.BasisY.X, tr.BasisY.Y))
                item_by_id[i] = e
    gap = R.paper_to_model(rs.string_gap_in, view.Scale)
    dims, notes = [], []
    for n, h in enumerate(hand):
        d, why = PL.pick_string(list(h), walls, gr, items, gap, others, rule_key="hand")
        if d is None:
            notes.append(u"Hand string {0}: {1}".format(n + 1, why))
            continue
        d.hand = n
        others = list(others) + [(d.a, d.b)]
        dims.append(d)
    return dims, notes


def _lean(doc, view, rs, picked, theme, pwalls, grids, item_by_id, bounds, skip=()):
    """Run the locate-everything engine for the view (lean.plan). Partitions count when an interior rule is
    picked, items when their to_grid rule is; doors and columns by the theme."""
    import copy
    from autodim import lean as LN
    th = copy.copy(LN.THEME_BY_KEY.get(theme, LN.THEMES[0]))
    th.weights = dict(th.weights)
    in_rule = [r for r in picked if r.kind == "interior"]
    if not in_rule:
        th.weights["part"] = th.weights["struct"] = 0.0
    if any(r.structural_only for r in in_rule):
        th.weights["part"] = 0.0
    wall_rule = in_rule[0].key if in_rule else "lean_walls"
    ops, by_id = IO.read_openings(doc, view, set(w.id for w in pwalls))
    item_by_id.update(by_id)
    items = []
    seen = set()
    for r in picked:
        if r.kind != "to_grid":
            continue
        its, ids = IO.rule_items(doc, view, r, rs.discipline, R, P.ITEM_KEY, P.FAMILY_ITEM)
        for it in its:
            if it.id in seen or it.id in skip:          # skip: lights the tile counts locate
                continue
            seen.add(it.id)
            kind = "column" if it.category in COLUMN_CATS else "item"
            li = LN.LeanItem(it.id, it.pt, it.bx, it.by, kind, r.key, IO._names(ids[it.id]) or r.label)
            if kind != "column":
                li.cat = it.category        # loose furniture is judged by category and size (lean.why_not)
            items.append(li)
            item_by_id[it.id] = ids[it.id]
    cols, ids = IO.read_items(doc, view, COLUMN_CATS)
    for it in cols:
        if it.id not in seen:
            seen.add(it.id)
            items.append(LN.LeanItem(it.id, it.pt, it.bx, it.by, "column", "lean_columns",
                                     IO._names(ids[it.id]) or u"Column"))
            item_by_id[it.id] = ids[it.id]
    purpose = R.view_purpose(IO.is_ceiling(view), view.Name)
    if purpose in (R.FURNITURE, R.RESTROOM):  # everything the plan shows, whatever rules are picked (crowding
        for cats, kind in FURNITURE_PLAN_CATS:  # is judged on all of it, lean.dense_items)
            for cat in cats:
                fs, ids = IO.read_items(doc, view, (cat,))
                for it in fs:
                    if it.id not in seen and IO.belongs(ids[it.id], rs.discipline, R):
                        seen.add(it.id)
                        li = LN.LeanItem(it.id, it.pt, it.bx, it.by, kind, "lean_furniture",
                                         IO._names(ids[it.id]) or u"Furniture")
                        li.cat = cat                # plumbing fixtures lead a restroom plan (lean.importance)
                        items.append(li)
                        item_by_id[it.id] = ids[it.id]
    IO.item_context(doc, view, items, item_by_id)
    IO.read_rows(doc, items, item_by_id)       # table rows and other arrays: set out as rows, not points
    IO.item_planes(items, item_by_id)          # no centre planes (an L countertop): measured at a face
    defer = {}
    if rs.defer_to_enlarged and purpose in (R.CONSTRUCTION, R.ENLARGED_DIM, R.FURNITURE):
        # furniture plans: crowded rooms go to the enlarged plan, an open room keeps its layout here; other
        # plans leave every item an enlarged plan shows to it
        defer = LN.deferred(pwalls, ops, items, IO.larger_views(doc, view, R),
                            dense=LN.dense_items(items, view.Scale) if purpose == R.FURNITURE else None)
    panels, panel_refs = IO.read_panels(doc, view)
    IO.panel_rooms(doc, view, panels)
    pan_walls = [p.as_wall() for p in panels]
    if rs.defer_to_enlarged and purpose in (R.CONSTRUCTION, R.ENLARGED_DIM, R.FURNITURE):
        by_pid = dict((w.id, w.eid) for w in pan_walls)
        for pid, sheet in LN.deferred(pan_walls, [], [], IO.larger_views(doc, view, R)).items():
            defer.setdefault(by_pid[pid], sheet)
    out =LN.plan(list(pwalls) + pan_walls, grids, ops, items, th, view.Scale, R.paper_to_model, bounds, rs.tol_ft,
                  {"part": wall_rule, "struct": wall_rule, "door": "lean_doors", "panel": "lean_panels"},
                  purpose=purpose, office_face=rs.wall_face, defer=defer,
                  given=IO.given_dims(doc, view), oc_noted=IO.oc_noted(doc, view))
    out["panel_refs"] = panel_refs
    if purpose == R.FURNITURE:
        # clear aisle widths, face to face: chair backs between rows of seating, equipment faces in kitchens and
        # storage rooms (what this plan sets out here: not what an enlarged plan takes, nor what it leaves out)
        keep = [it for it in items if it.id not in defer and getattr(it, "imp", 1.0) > 0]
        IO.item_extents(keep, item_by_id)
        out["dims"] += PL.aisle_dims([PL.AisleBox(it.id, it.room, it.ext, it.label) for it in keep
                                      if it.ext is not None and it.room is not None], AISLE_RULE)
    return out
