# -*- coding: utf-8 -*-
"""Tags: what each view must tag, what is missing, and which elements to tag (03_Engine.md section 14).

Pure Python (no Revit), tested offline; tags_io reads the view and writes the tags. A rule is one kind of tag:
the elements it tags (Revit categories), its tag category, and how many tags it needs:
  each        every element gets its own tag (doors, windows, rooms, equipment: each has a mark or number);
  type_room   one tag per element type per room it is in or bounds (walls, ceilings, light fixtures, air
              terminals: a tag says what the type is, and every room shows it once);
  type_view   one tag per element type in the view (railings).
Which rules a view starts with follows its discipline, plan kind and purpose (rules.view_purpose), as the
dimension rules do; the window lets the user turn any of them on or off."""

import copy

from autodim import rules as R

EACH, TYPE_ROOM, TYPE_VIEW = "each", "type_room", "type_view"
A, S, M, E, P = R.ARCH, R.STRUCT, R.MECH, R.ELEC, R.PLUMB
CON, ENL, FUR, FIN, DEM, RCP, WC = (R.CONSTRUCTION, R.ENLARGED_DIM, R.FURNITURE, R.FINISH, R.DEMOLITION, R.RCP,
                                    R.RESTROOM)
PLANS = (CON, ENL, FUR, FIN, WC)
ELV = R.ELEVATION          # elevations and sections (tags_io.snapshot): what they show is tagged there


class TagRule(object):
    """key, label; cats: element categories (OST_ names); tag_cat: the tag category; mode: each / type_room /
    type_view; on: {discipline: purposes the rule starts on for}; linear: the element is a run (duct, pipe,
    beam): its tag goes at its middle, along it."""

    def __init__(self, key, label, cats, tag_cat, mode=EACH, on=None, linear=False, room_tag=None, beside=False,
                 typ=None):
        self.key = key
        self.label = label
        self.cats = tuple(cats)
        self.tag_cat = tag_cat
        self.mode = mode
        self.on = on or {}
        self.linear = linear
        self.room_tag = room_tag        # "room" / "space" / "area": made by its own call, not IndependentTag
        self.beside = beside            # the tag goes beside its element, not on it (fixtures, equipment)
        self.typ = beside if typ is None else typ   # a row of identical items gets one tag + TYP.

    def starts_on(self, disc, purpose):
        return purpose in self.on.get(disc, ())


TAG_RULES = [
    TagRule("tag_rooms", u"Rooms", ["OST_Rooms"], "OST_RoomTags", EACH,
            {A: PLANS + (RCP,)}, room_tag="room"),
    TagRule("tag_doors", u"Doors", ["OST_Doors"], "OST_DoorTags", EACH, {A: (CON, ENL, WC, ELV)}),
    TagRule("tag_windows", u"Windows", ["OST_Windows"], "OST_WindowTags", EACH, {A: (CON, ENL, ELV)}),
    TagRule("tag_walls", u"Wall types (one per room)", ["OST_Walls"], "OST_WallTags", TYPE_ROOM,
            {A: (CON, ENL, WC)}),
    TagRule("tag_stairs", u"Stairs", ["OST_Stairs"], "OST_StairsTags", EACH, {A: (CON, ENL)}),
    TagRule("tag_railings", u"Railing types", ["OST_StairsRailing"], "OST_StairsRailingTags", TYPE_VIEW, {}),
    TagRule("tag_curtain", u"Curtain panels", ["OST_CurtainWallPanels"], "OST_CurtainWallPanelTags", EACH, {}),
    TagRule("tag_furniture", u"Furniture", ["OST_Furniture", "OST_FurnitureSystems"], "OST_FurnitureTags", EACH,
            {A: (FUR,)}, beside=True),
    TagRule("tag_casework", u"Casework", ["OST_Casework"], "OST_CaseworkTags", EACH, {A: (FUR, ENL, ELV)}, beside=True),
    TagRule("tag_specialty", u"Specialty equipment and accessories", ["OST_SpecialityEquipment"],
            "OST_SpecialityEquipmentTags", EACH, {A: (FUR, WC, ENL, ELV)}, beside=True),
    TagRule("tag_plumbing_fix", u"Plumbing fixtures", ["OST_PlumbingFixtures"], "OST_PlumbingFixtureTags", EACH,
            {A: (WC, ENL, FUR, ELV), P: (CON, ENL, WC, ELV)}, beside=True),
    TagRule("tag_generic", u"Generic models", ["OST_GenericModel"], "OST_GenericModelTags", EACH, {}, beside=True),
    TagRule("tag_ceilings", u"Ceiling types (one per room)", ["OST_Ceilings"], "OST_CeilingTags", TYPE_ROOM,
            {A: (RCP,)}),
    TagRule("tag_lights", u"Light fixture types (one per room)", ["OST_LightingFixtures"],
            "OST_LightingFixtureTags", TYPE_ROOM, {A: (RCP,), E: (RCP, CON)}),
    TagRule("tag_beams", u"Beams", ["OST_StructuralFraming"], "OST_StructuralFramingTags", EACH,
            {S: (CON, ENL)}, linear=True),
    TagRule("tag_beam_systems", u"Beam systems", ["OST_StructuralFramingSystem"], "OST_BeamSystemTags", EACH,
            {S: (CON, ENL)}),
    TagRule("tag_columns", u"Structural columns", ["OST_StructuralColumns"], "OST_StructuralColumnTags", EACH,
            {S: (CON,)}, beside=True, typ=False),
    TagRule("tag_foundations", u"Foundations", ["OST_StructuralFoundation"], "OST_StructuralFoundationTags", EACH,
            {S: (CON,)}, beside=True, typ=False),
    TagRule("tag_floors", u"Floor / slab types", ["OST_Floors"], "OST_FloorTags", TYPE_ROOM, {}),
    TagRule("tag_spaces", u"Spaces", ["OST_MEPSpaces"], "OST_MEPSpaceTags", EACH, {M: PLANS, E: PLANS, P: PLANS},
            room_tag="space"),
    TagRule("tag_mech_equip", u"Mechanical equipment", ["OST_MechanicalEquipment"], "OST_MechanicalEquipmentTags",
            EACH, {M: PLANS, P: PLANS}, beside=True),
    TagRule("tag_air_terminals", u"Air terminal types (one per room)", ["OST_DuctTerminal"],
            "OST_DuctTerminalTags", TYPE_ROOM, {M: (CON, ENL, RCP)}),
    TagRule("tag_ducts", u"Ducts (sizes)", ["OST_DuctCurves"], "OST_DuctTags", EACH, {M: (CON, ENL)}, linear=True),
    TagRule("tag_pipes", u"Pipes (sizes)", ["OST_PipeCurves"], "OST_PipeTags", EACH, {P: (CON, ENL)}, linear=True),
    TagRule("tag_elec_equip", u"Electrical equipment", ["OST_ElectricalEquipment"], "OST_ElectricalEquipmentTags",
            EACH, {E: PLANS}, beside=True),
    TagRule("tag_elec_fix", u"Electrical fixture types (one per room)", ["OST_ElectricalFixtures"],
            "OST_ElectricalFixtureTags", TYPE_ROOM, {E: (CON, ENL, ELV)}),
    TagRule("tag_areas", u"Areas", ["OST_Areas"], "OST_AreaTags", EACH, {}, room_tag="area"),
]
RULE_BY_KEY = dict((r.key, r) for r in TAG_RULES)


class Target(object):
    """An element a rule may tag. eid; rule key; pt: where its tag starts (its centre, or its run's middle, or a
    point inside its room); type_id; rooms: the rooms it is in or bounds (type_room); tagged: has a tag of the
    rule's category in this view; label: for the list."""

    def __init__(self, eid, rule, pt, type_id=None, rooms=(), tagged=False, label=u"", box=None, along=None):
        self.eid = eid
        self.rule = rule
        self.pt = pt
        self.type_id = type_id
        self.rooms = tuple(rooms)
        self.tagged = tagged
        self.label = label
        self.box = box
        self.along = along      # run direction for linear elements (the tag reads along it)
        self.room_pts = {}      # room id -> a point on this element's side in that room (walls)
        self.tag_room = None    # type_room: the room this tag is for (it shows the type there only)
        self.members = []       # TYP.: the row this one tag stands for (Targets, itself included)


def needed(rule, targets):
    """Which untagged targets to tag for one rule: (to_tag [Target], missing count, tagged count).
    each: every untagged one. type_room: for every (type, room) no tag covers yet, one element - the one
    covering the most such pairs, then the longest / first. type_view: one per untagged type."""
    if rule.mode == EACH and getattr(rule, "typ", False):
        todo, done = [], 0
        for g in rows(targets):
            if any(t.tagged for t in g):
                done += 1
                continue
            if len(g) == 1:
                todo.append(g[0])
                continue
            c = copy.copy(g[0])
            c.members = list(g)
            todo.append(c)
        return todo, len(todo), done
    if rule.mode == EACH:
        todo = [t for t in targets if not t.tagged]
        return todo, len(todo), len(targets) - len(todo)
    if rule.mode == TYPE_VIEW:
        done = set(t.type_id for t in targets if t.tagged)
        todo, seen = [], set()
        for t in targets:
            if t.type_id in done or t.type_id in seen:
                continue
            seen.add(t.type_id)
            todo.append(t)
        n_types = len(set(t.type_id for t in targets))
        return todo, len(todo), n_types - len(todo)
    covered = set()
    for t in targets:
        if t.tagged:
            for r in (t.rooms or (None,)):
                covered.add((t.type_id, r))
    want = set()
    for t in targets:
        for r in (t.rooms or (None,)):
            want.add((t.type_id, r))
    open_ = want - covered
    todo = []
    cand = [t for t in targets if not t.tagged]
    # a tag shows its type in the room it sits in only: one per (type, room), on an element of that type there
    for t in cand:
        for r in (t.rooms or (None,)):
            if (t.type_id, r) in open_:
                c = copy.copy(t)
                c.tag_room = r
                todo.append(c)
                open_.discard((t.type_id, r))
    return todo, len(want - covered), len(covered & want)


def rows(targets, tol=0.5, max_gap=8.0):
    """Rows of identical items: same type, same room, centres on one line (within tol feet) and no more than
    max_gap apart one to the next. Returns [[Target]], singles included, each row in order along it."""
    groups = {}
    for t in targets:
        groups.setdefault((t.type_id, t.rooms[:1] if t.rooms else None), []).append(t)
    out = []
    for ts in groups.values():
        left = list(ts)
        for ax in (0, 1):                       # rows along x first, then along y
            other = 1 - ax
            used = set()
            for t in sorted(left, key=lambda t: (t.pt[other], t.pt[ax])):
                if id(t) in used:
                    continue
                line = sorted([u for u in left if id(u) not in used and abs(u.pt[other] - t.pt[other]) <= tol],
                              key=lambda u: u.pt[ax])
                run = []
                for u in line:
                    if run and u.pt[ax] - run[-1].pt[ax] > max_gap:
                        if len(run) > 1:
                            out.append(run)
                            used.update(id(x) for x in run)
                        run = []
                    run.append(u)
                if len(run) > 1:
                    out.append(run)
                    used.update(id(x) for x in run)
            left = [t for t in left if id(t) not in used]
        out += [[t] for t in left]
    return out


def plan(rules, targets_by_rule, skip=(), add=()):
    """{rule key: (to_tag, missing, tagged)} for the rules on; skip: element ids the user left out;
    add: element ids the user asked for (tagged even if a type tag elsewhere covers them)."""
    out = {}
    for r in rules:
        ts = targets_by_rule.get(r.key, [])
        todo, miss, done = needed(r, ts)
        todo = [t for t in todo if t.eid not in skip]
        have = set(t.eid for t in todo)
        todo += [t for t in ts if t.eid in add and t.eid not in have and not t.tagged]
        out[r.key] = (todo, miss, done)
    return out


def default_rules(disc, purpose):
    return [r.key for r in TAG_RULES if r.starts_on(disc, purpose)]


def _overlap(a, b, gap=0.0):
    return a[0] < b[2] + gap and b[0] < a[2] + gap and a[1] < b[3] + gap and b[1] < a[3] + gap


def _gap_between(a, b):
    dx = max(b[0] - a[2], a[0] - b[2], 0.0)
    dy = max(b[1] - a[3], a[1] - b[3], 0.0)
    return (dx * dx + dy * dy) ** 0.5


def beside(box, own, taken, soft, gap, step, rings, region=None):
    """Where to put a tag beside the element it tags, not on it: (dx, dy, distance from the element, walls /
    fixtures it still sits on) or None.
    box: the tag's box now; own: the element's box. Candidates ring outward from the element in `step`s:
    right, above, left, below (each centred, then slid half and a whole tag along), then the corners. The first
    that touches no dimension, text or other tag (`taken`, with `gap`) and no wall or fixture (`soft`) wins;
    failing that, the one clear of `taken` on the fewest walls / fixtures. region: it must stay inside."""
    w, h = box[2] - box[0], box[3] - box[1]
    cx0, cy0 = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
    ox, oy = (own[0] + own[2]) / 2.0, (own[1] + own[3]) / 2.0
    far = gap + step * rings + max(w, h) * 2
    near = (own[0] - far, own[1] - far, own[2] + far, own[3] + far)
    taken = [o for o in taken if _overlap(o, near)]
    soft = [o for o in soft if _overlap(o, near) and not all(abs(x - y) < 1e-3 for x, y in zip(o, own))]
    best, best_n = None, None
    for k in range(rings + 1):
        g = gap + k * step
        cands = []
        for f in (0.0, 0.5, -0.5, 1.0, -1.0):
            cands += [(own[2] + g + w / 2.0, oy + f * h), (ox + f * w / 2.0, own[3] + g + h / 2.0),
                      (own[0] - g - w / 2.0, oy + f * h), (ox + f * w / 2.0, own[1] - g - h / 2.0)]
        cands += [(own[2] + g + w / 2.0, own[3] + g + h / 2.0), (own[0] - g - w / 2.0, own[3] + g + h / 2.0),
                  (own[0] - g - w / 2.0, own[1] - g - h / 2.0), (own[2] + g + w / 2.0, own[1] - g - h / 2.0)]
        for c in cands:
            nb = (c[0] - w / 2.0, c[1] - h / 2.0, c[0] + w / 2.0, c[1] + h / 2.0)
            if region is not None and (nb[0] < region[0] or nb[1] < region[1] or nb[2] > region[2] or
                                       nb[3] > region[3]):
                continue
            if any(_overlap(nb, o, gap) for o in taken):
                continue
            n = sum(1 for o in soft if _overlap(nb, o))
            if n == 0:
                return (c[0] - cx0, c[1] - cy0, _gap_between(nb, own), 0)
            if best_n is None or n < best_n:
                best, best_n = (c[0] - cx0, c[1] - cy0, _gap_between(nb, own), n), n
    return best
