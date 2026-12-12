# -*- coding: utf-8 -*-
"""The locate-everything engine (docs/AutoDimension/03_Engine.md). Pure Python, no Revit.

Pass 1, selection: every wall, door and item is a node along each direction it can move. Grids and exterior walls
are datums from the start; a located target becomes a datum for what lies beyond it (when the theme allows that
rank). Candidate strings run on lanes; a greedy weighted cover picks them until nothing more can be located.
Pass 2, arrangement: strings on one lane that share a datum merge, and strings move onto shared lanes so the
drawing reads in rows.
"""

import re

from autodim.planner import Dim, at, canon, dot, normal, parallel, unit

GRID, EXT, STRUCT, PART, LEAF = 0, 1, 2, 3, 4
KINDS = ("struct", "part", "door", "item", "column", "furniture", "panel")

# What each kind of plan dimensions (03_Engine.md section 0). face: the face of new walls ("office" = the office
# standard, RuleSet.wall_face); existing walls are always measured to the finish face. on / off: kinds turned on
# (with a weight) or off whatever the theme says.
PURPOSES = {
    "construction": {"face": "office", "on": {}, "off": ("furniture",), "datum": ()},
    "enlarged": {"face": "office", "on": {}, "off": (), "datum": ()},
    "furniture": {"face": "finish", "on": {"furniture": 0.8, "item": 0.8, "panel": 1.0}, "off": ("door",),
                  "datum": ("struct", "part"), "rank_cost": (1.5, 0.3, 0.0, 0.0, 9.0),
                  "anchors": {"item": PART, "furniture": PART, "panel": PART}, "grids_last": True},
    "finish": {"face": "finish", "on": {}, "off": ("furniture", "item", "panel"), "datum": (),
               "grids_last": True},
    "demolition": {"face": "finish", "on": {}, "off": ("furniture", "item", "door", "panel"), "datum": ()},
    "restroom": {"face": "finish", "on": {"item": 1.0, "panel": 1.0, "door": 1.0}, "off": ("furniture",),
                 "datum": (), "grids_last": True, "no_grids": True, "one_family": True},
    "rcp": {"face": "finish", "on": {}, "off": KINDS, "datum": ()},
}
# datum: kinds located on another sheet before this work is set out (walls in a furniture plan): datums here,
# not targets. rank_cost: after the finishes go on, grids are hidden; the installer measures from wall faces.
# restroom: accessibility clearances are measured from finished faces, from the walls of the room; fixtures by
# centreline, stalls by their partitions, openings by edge; accessories not here (importance, section 12).
# grids_last: a string hangs from the first wall it meets, the walls of the room it is in, passing over grid
# lines; a grid only where no wall lies that way.


class Theme(object):
    def __init__(self, key, label, desc, weights, anchors, c_string=4.0, c_ref=0.5, c_len=1.0, c_short=2.0,
                 rank_cost=(0.0, 0.0, 0.3, 0.8, 9.0), door_ref="C", min_seg_in=0.375, eq_factor=0.6,
                 repeat_min=4, eq_tol_in=0.125, reach_in=2.0, align_in=1.0, c_near=2.0, typ_factor=0.25):
        self.key = key
        self.label = label
        self.desc = desc
        self.weights = weights          # target kind -> weight (0 = not dimensioned)
        self.anchors = anchors          # target kind -> highest datum rank it may hang from
        self.c_string = c_string        # cost of one more string
        self.c_ref = c_ref              # cost per reference on it
        self.c_len = c_len              # cost of its length, as a share of the plan
        self.c_short = c_short          # cost per segment too short for its text
        self.rank_cost = rank_cost      # cost of hanging from a datum of each rank
        self.door_ref = door_ref        # "C" door centers, "jamb" the jamb nearer the datum
        self.min_seg_in = min_seg_in    # on paper: a shorter segment can't hold its text
        self.eq_factor = eq_factor      # an EQ string costs this share of a measured one (no numbers to set out)
        self.repeat_min = repeat_min    # this many equally spaced targets read as "n @ spacing"
        self.eq_tol_in = eq_tol_in      # real inches: spacings this close count as equal
        self.reach_in = reach_in        # on paper: an item's witness line may run this far to a shared string
        self.align_in = align_in        # real inches: closer than this to a datum or reference = in line with it
        self.c_near = c_near            # cost of witness-line length (a string sits close to what it locates)
        self.typ_factor = typ_factor    # a string repeating a relation already dimensioned costs this share (TYP.)


THEMES = [
    Theme("lean", u"Lean", u"Fewest strings. Partitions from the nearest located wall; doors to their centers.",
          {"struct": 1.2, "part": 1.0, "door": 0.7, "item": 0.8, "column": 1.0, "panel": 1.0},
          {"struct": EXT, "part": PART, "door": PART, "item": PART, "column": EXT, "furniture": PART,
           "panel": PART}),
    Theme("layout", u"Layout", u"Contractor layout: every partition tied to grids, exterior or structure, never "
          u"chained off another partition; doors by jamb.",
          {"struct": 1.2, "part": 1.0, "door": 0.8, "item": 0.8, "column": 1.0, "panel": 1.0},
          {"struct": EXT, "part": STRUCT, "door": PART, "item": STRUCT, "column": EXT, "furniture": PART,
           "panel": STRUCT},
          c_string=2.0, door_ref="jamb"),
    Theme("schematic", u"Schematic", u"Design development: structure and partitions only.",
          {"struct": 1.2, "part": 1.0, "door": 0.0, "item": 0.0, "column": 1.0, "panel": 0.0},
          {"struct": EXT, "part": PART, "door": PART, "item": PART, "column": EXT, "furniture": PART,
           "panel": PART}, c_string=6.0),
    Theme("enlarged", u"Enlarged", u"Restrooms, kitchens: items and doors from the nearest wall face, by jamb.",
          {"struct": 1.0, "part": 1.0, "door": 1.0, "item": 1.2, "column": 1.0, "panel": 1.0},
          {"struct": EXT, "part": PART, "door": PART, "item": PART, "column": EXT, "furniture": PART,
           "panel": PART},
          c_string=3.0, c_short=0.5, rank_cost=(0.6, 0.3, 0.2, 0.0, 9.0), door_ref="jamb", min_seg_in=0.25),
]
THEME_BY_KEY = dict((t.key, t) for t in THEMES)


class Node(object):
    """A reference line along n. faces: {side: (pos, ref)}; side -1 = the face used from a datum below,
    +1 from a datum above, 0 = one reference either way. lo / hi: where along u a string can cross it."""

    def __init__(self, key, kind, rank, faces, lo, hi, weight=0.0, rule=None, eid=None, label=u""):
        self.key = key
        self.kind = kind
        self.rank = rank
        self.faces = faces
        self.lo = lo
        self.hi = hi
        self.weight = weight
        self.rule = rule
        self.eid = eid
        self.label = label
        ps = [f[0] for f in faces.values()]
        self.pos = sum(ps) / len(ps)
        self.home = None        # items: where the element is along u (witness lines run from here)
        self.room_walls = None  # items: the walls of the room it stands in (room-bounded datums)
        self.room = None        # items and panels: the room it stands in (a string stays in one room)
        self.located = rank <= EXT

    def face(self, side):
        return self.faces.get(side) or self.faces.get(0) or self.faces.get(-side)

    def crosses(self, t, tol):
        return self.lo + tol < t < self.hi - tol


class LeanItem(object):
    """A target item: id, center, family axes, kind ("item" / "column"), the rule key it reports under."""

    def __init__(self, eid, pt, bx, by, kind="item", rule="lean_items", label=u""):
        self.id = eid
        self.pt = pt
        self.bx = unit(bx)
        self.by = unit(by)
        self.kind = kind
        self.rule = rule
        self.label = label
        self.room = None        # the room it stands in (id), when read
        self.room_area = None   # that room's area, square feet
        self.z_lo = None        # bottom of the element above its level, feet (ceiling-mounted when high)
        self.ceiling = False    # hosted on a ceiling
        self.row = None         # Row: an array of equal elements in a line (tables in a banquet row)
        self.room_walls = None  # ids of the walls bounding its room: its datums in a furniture plan
        self.no_center = ()     # "LR" / "FB": centre planes its family lacks (measured at a face instead)
        self.box = None         # its outline in plan, [(x, y)]: where those faces are
        self.cat = None         # its Revit category (OST_...), when read
        self.host_n = None      # hung on a wall: that wall's normal (the wall locates it across itself)
        self.size = None        # its longer side in plan, feet, when read (large loose pieces are set out)


class Row(object):
    """An array of equal elements in a line: member centres (xy, in order along dir), the row direction and the
    spacing. Set out as a drafter does: the row's centreline across, the first (or last) member along, and the
    spacing as a note ("@ 10'-0\" O.C."), never a dimension to every member (03_Engine.md section 10)."""

    def __init__(self, members, spacing):
        self.members = list(members)
        self.dir = unit((members[-1][0] - members[0][0], members[-1][1] - members[0][1]))
        self.spacing = spacing
        self.n = len(members)


class Cand(object):
    def __init__(self, d, t, anchor, side, run, value, cost, other=None):
        self.other = other      # EQ: the datum on the far side (the run is centred / evenly spaced between)
        self._typ = None        # typ(), kept once computed
        self.d = d              # direction index
        self.t = t
        self.anchor = anchor
        self.side = side        # -1: datum below the run, +1: above
        self.run = run
        self.value = value
        self.cost = cost

    @property
    def score(self):
        return self.value / self.cost if self.cost > 0 else 0.0

    def sig(self):
        sg = self.__dict__.get("_sig")
        if sg is None:
            sg = self._sig = (self.d, self.anchor.key,
                              tuple(sorted([n.key for n in self.run + list(getattr(self, "dups", ()))])),
                              self.other.key if self.other else None)
        return sg

    def typ(self):
        """(label, kind, datum kind, direction, distance in 1/8", target first): the relation a TYP. note covers."""
        if len(self.run) != 1 or self.run[0].rank != LEAF or not self.run[0].label:
            return None
        x = self.run[0]
        if 0 in x.faces and x.faces[0][1][0] == "arr":
            return None                 # row centrelines are chained across the room, never noted TYP.
        if self.other is not None:      # centred between two datums of one kind: as typical as any distance
            return (x.label, x.kind, self.anchor.kind, self.d, "EQ", None)
        pts = self.points()
        first = pts[0][1][:2] == x.face(self.side)[1][:2]
        return (x.label, x.kind, self.anchor.kind, self.d, int(round((pts[-1][0] - pts[0][0]) * 96)), first)

    def points(self):
        if self.other is not None:
            pts = [self.anchor.face(1)] + [n.face(0) for n in self.run] + [self.other.face(-1)]
        else:
            pts = [self.anchor.face(-self.side)] + [n.face(self.side) for n in self.run]
        return sorted(pts, key=lambda p: p[0])


class Direction(object):
    def __init__(self, u):
        self.u = canon(u)
        self.n = canon(normal(self.u))
        self.nodes = []
        self.lanes = []
        self.typical = []       # doors the typical-door note covers (no strings)


def _directions(walls, grids):
    dirs = []
    for x in list(walls) + list(grids):
        if not any(parallel(d.u, x.dir, 1e-3) for d in dirs):
            dirs.append(Direction(x.dir))
    return dirs


# Doors this far from the adjacent wall's finish face are typical: one note for the plan, no strings for them
# (decided 2026-12-11). Measured to the opening edge; a 2" frame between them is allowed for.
TYP_DOOR_IN = 4.0
TYP_FRAME_IN = 2.0
TYP_DOOR_NOTE = u'DOORS 4" FROM ADJACENT WALL U.N.O.'
WHY_TYP_DOOR = u"Typical: covered by the note " + TYP_DOOR_NOTE


def typical_door(op, host, walls, n, u, tol=1.0 / 256.0, typ_in=TYP_DOOR_IN, frame_in=TYP_FRAME_IN):
    """Is the opening op (in host, which runs along n) one jamb typ_in from the finish face of a wall that meets
    the host there (that wall runs along u)? Either jamb counts; the gap is taken to the opening edge, or past a
    frame of frame_in."""
    if op.width <= tol:
        return False
    h = dot(host.p0, u)
    half = host.width / 2.0
    c = dot(op.pt, n)
    jambs = ((c - op.width / 2.0, 1), (c + op.width / 2.0, -1))    # each jamb, and which face of a wall faces it
    near = 0.5 / 12.0
    for w in walls:
        if w is host or getattr(w, "curtain", False) or not parallel(w.dir, u, 1e-3):
            continue
        lo, hi = w.span(u)
        if not (lo - half - tol <= h <= hi + half + tol):
            continue                                    # does not meet the host here
        for j, side in jambs:
            _nm, p = w.facing(n, side, "finish")
            gap = (j - p) * side
            if gap < 0:
                continue
            for want in (typ_in, typ_in + frame_in):
                if abs(gap - want / 12.0) <= near:
                    return True
    return False


def build(walls, grids, openings, items, theme, scale, p2m, bounds=None, tol=1.0 / 256.0, rules=None,
          face="core", defer=None, given=None, typ_door=False):
    """The nodes and lanes for every direction. rules: {"part": key, "struct": key, "door": key}.
    face: "core" or "finish" for new walls. Existing walls are datums measured at their finish face (the studs
    are hidden); demolished walls are left out. defer: ids dimensioned in another (enlarged) view: not targets.
    given: [(element id, (dx, dy))] for the dimensions already in the view: an element an existing dimension
    measures along a direction is located in it (not a target, and a datum others may hang from)."""
    rules = rules or {}
    defer = defer or {}
    walls = [w for w in walls if getattr(w, "phase", "new") != "demolished"]
    lane_off = p2m(0.375, scale)          # a door / item string sits this far off its wall / center
    dirs = _directions(walls, grids)
    by_id = dict((w.id, w) for w in walls)
    for D in dirs:
        u, n = D.u, D.n
        breaks, blockers = [], []
        reach = p2m(theme.reach_in, scale)
        for g in grids:
            if parallel(g.dir, u, 1e-3):
                lo, hi = sorted((dot(g.p0, u), dot(g.p1, u)))
                p = dot(g.p0, n)
                D.nodes.append(Node(("grid", g.id), "grid", GRID, {0: (p, ("grid", g.id))}, lo, hi,
                                    label=u"Grid {0}".format(g.name)))
        for w in walls:
            if parallel(w.dir, u, 1e-3):
                lo, hi = w.span(u)
                existing = getattr(w, "phase", "new") == "existing"
                fk = "finish" if existing else face
                if getattr(w, "panel", False):
                    faces = {}
                    for side in (-1, 1):
                        name, p = w.facing(n, side, "finish")
                        faces[side] = (p, ("panel", w.id, name))
                    pn = Node(("panel", w.id), "panel", PART, faces, lo, hi,
                              0.0 if (w.eid in defer or w.id in defer) else theme.weights.get("panel", 0.0),
                              rules.get("panel", "lean_panels"), w.eid, w.label)
                    pn.room = getattr(w, "room", None)
                    D.nodes.append(pn)
                elif w.exterior and getattr(theme, "grids_last", False):
                    # furniture / finish plans set out the room's contents from its finished faces: the
                    # exterior wall's inside face is the datum facing the room
                    faces = {}
                    for side in (-1, 1):
                        name, p = w.facing(n, side, "finish")
                        faces[side] = (p, ("wall", w.id, name))
                    D.nodes.append(Node(("wall", w.id), "ext", EXT, faces, lo, hi))
                elif w.exterior:
                    nm = "ext" if fk == "finish" else "core_ext"
                    p = w.face_n(nm, n)
                    D.nodes.append(Node(("wall", w.id), "ext", EXT, {0: (p, ("wall", w.id, nm))}, lo, hi))
                else:
                    kind = "struct" if w.structural else "part"
                    faces = {}
                    for side in (-1, 1):
                        name, p = w.facing(n, side, "core" if fk == "core" else "finish")
                        faces[side] = (p, ("wall", w.id, name))
                    wt = 0.0 if existing or w.id in defer else theme.weights.get(kind, 0.0)
                    built = existing or kind in getattr(theme, "datums", ())
                    nd = Node(("wall", w.id), kind, STRUCT if (w.structural or built) else PART, faces, lo, hi,
                              wt, rules.get(kind, "arch_interior"), w.id,
                              u"Existing wall" if existing else (u"Structural wall" if w.structural else u"Partition"))
                    if existing or kind in getattr(theme, "datums", ()):
                        nd.located = True       # built already / located on its own sheet: a datum here
                    D.nodes.append(nd)
            elif parallel(w.dir, n, 1e-3):
                breaks.append(dot(w.p0, u))
                a0, a1 = sorted((dot(w.p0, n), dot(w.p1, n)))
                blockers.append((dot(w.p0, u), a0, a1))
        for op in openings:
            host = by_id.get(op.host)
            if host is None or host.exterior or not parallel(host.dir, n, 1e-3) or not theme.weights.get("door") \
                    or op.id in defer:
                continue
            if typ_door and typical_door(op, host, walls, n, u, tol):
                D.typical.append(op.id)                 # the plan's note locates it
                continue
            h = dot(host.p0, u)
            half = host.width / 2.0
            c = dot(op.pt, n)
            lo_j, hi_j = ("L", "R") if dot(op.bx, n) >= 0 else ("R", "L")
            reach = half + 2.5 * lane_off
            if theme.door_ref == "edges" and op.width > tol:
                # enlarged plans: the opening by its two edges (jambs), each a target, so the string reads
                # wall - edge - edge: where the opening starts and how wide it is
                for j, p in ((lo_j, c - op.width / 2.0), (hi_j, c + op.width / 2.0)):
                    D.nodes.append(Node(("open", op.id, j), "door", LEAF, {0: (p, ("open", op.id, j, p, tuple(n)))},
                                        h - reach, h + reach, theme.weights["door"], rules.get("door", "lean_doors"),
                                        op.id, u"Opening edge"))
                D.lanes += [h - half - lane_off, h + half + lane_off]
                continue
            if theme.door_ref in ("C", "edges"):
                faces = {0: (c, ("open", op.id, "C"))}
            else:
                faces = {-1: (c - op.width / 2.0, ("open", op.id, lo_j)),
                         1: (c + op.width / 2.0, ("open", op.id, hi_j))}
            D.nodes.append(Node(("open", op.id), "door", LEAF, faces, h - reach, h + reach,
                                theme.weights["door"], rules.get("door", "lean_doors"), op.id, u"Door"))
            D.lanes += [h - half - lane_off, h + half + lane_off]
        for it in items:
            if not theme.weights.get(it.kind) or it.id in defer:
                continue
            if it.row is not None:
                nd = _row_node(it, D, theme, blockers, reach, lane_off, tol)
                if nd is not None:
                    D.nodes.append(nd)
                    D.lanes.append(nd.home + lane_off)
                continue
            if parallel(it.by, n, 1e-3):
                plane = "FB"          # the front / back center plane measures along the family Y axis
            elif parallel(it.bx, n, 1e-3):
                plane = "LR"
            else:
                continue
            if getattr(it, "host_n", None) is not None and parallel(it.host_n, n, 1e-3):
                continue            # hung on a wall: the wall it hangs on is its location across the wall
            c, cu = dot(it.pt, n), dot(it.pt, u)
            if plane in it.no_center and it.box:
                # no centre plane to measure to: its near face, found in its geometry at Apply (revit_io)
                ps = [dot(p, n) for p in it.box]
                lo, hi = min(ps), max(ps)
                faces = {-1: (lo, ("face", it.id, -1, lo, tuple(n))), 1: (hi, ("face", it.id, 1, hi, tuple(n)))}
            elif plane in it.no_center:
                continue
            else:
                faces = {0: (c, ("item", it.id, plane))}
            # its witness line may run along u to a string anywhere in its room: up to the first wall or panel
            # across its path, at most `reach` on paper
            lo_u = max([b for b, a0, a1 in blockers if b < cu - lane_off and a0 - tol <= c <= a1 + tol] +
                       [cu - reach])
            hi_u = min([b for b, a0, a1 in blockers if b > cu + lane_off and a0 - tol <= c <= a1 + tol] +
                       [cu + reach])
            nd = Node(("item", it.id), it.kind, LEAF, faces,
                      min(lo_u, cu - 1.5 * lane_off), max(hi_u, cu + 1.5 * lane_off), theme.weights[it.kind] * getattr(it, "imp", 1.0),
                      it.rule, it.id, it.label or u"Item")
            nd.home = cu
            nd.room_walls = it.room_walls
            nd.room = it.room
            if not getattr(theme, "grids_last", False) and                     any(g.kind == "grid" and abs(g.pos - c) <= tol for g in D.nodes):
                nd.located = True           # on a grid line already
            D.nodes.append(nd)
            D.lanes.append(cu + lane_off)
        if given:
            done = set(i for i, v in given if parallel(v, n, 1e-3))
            for nd in D.nodes:
                if not nd.located and nd.weight > 0 and (nd.key[1] in done or nd.eid in done):
                    nd.located = True
                    nd.given = True
            # in line with one an existing dimension measures: located too, as select() counts it when it places
            # that string (else the next run adds a string for the second of two aligned counters)
            have = [y for y in D.nodes if getattr(y, "given", False)]
            for x in D.nodes:
                if not x.located and x.weight > 0 and any(in_line(x, y, tol) for y in have):
                    x.located = x.aligned = x.given = True
        for nd in D.nodes:
            if nd.rank in (STRUCT, PART):        # wall ends; doors and items bring their own lanes
                breaks += [nd.lo, nd.hi]
        breaks = sorted(set(round(b, 6) for b in breaks))
        D.lanes += [(a + b) / 2.0 for a, b in zip(breaks, breaks[1:]) if b - a > 2 * tol]
        if bounds is not None:
            lo_b = min(bounds[0][0] * u[0] + bounds[0][1] * u[1], bounds[1][0] * u[0] + bounds[1][1] * u[1])
            hi_b = max(bounds[0][0] * u[0] + bounds[0][1] * u[1], bounds[1][0] * u[0] + bounds[1][1] * u[1])
            D.lanes = [t for t in D.lanes if lo_b < t < hi_b]
        D.lanes = sorted(set(round(t, 6) for t in D.lanes))
    return dirs


def in_line(x, y, tol):
    """Does locating y locate x too: on the same line, both walls, or an item of y's kind (not a door), weighing
    no more than y, in the same room."""
    return abs(x.pos - y.pos) <= tol and (x.rank in (STRUCT, PART) and y.rank in (STRUCT, PART) or
                                          x.rank == LEAF and y.kind == x.kind and x.kind != "door" and
                                          y.weight >= x.weight and
                                          (x.room is None or y.room is None or x.room == y.room))


def _row_node(it, D, theme, blockers, reach, lane_off, tol):
    """The node a row of equal elements gives in direction D. Measured along the row: its first member from a
    datum below, its last from one above (faces -1 / +1), carrying the spacing for the O.C. note. Measured
    across: the row's centreline. Refs ("arr", id, what, position, normal): Revit finds the family plane there."""
    u, n, row = D.u, D.n, it.row
    ms = row.members
    along = [dot(m, n) for m in ms]
    across = [dot(m, u) for m in ms]
    if parallel(row.dir, n, 1e-3):
        lo_i = min(range(len(ms)), key=lambda i: along[i])
        hi_i = max(range(len(ms)), key=lambda i: along[i])
        faces = {-1: (along[lo_i], ("arr", it.id, "lo", along[lo_i], tuple(n))),
                 1: (along[hi_i], ("arr", it.id, "hi", along[hi_i], tuple(n)))}
        cu = sum(across) / len(across)
        c = sum(along) / len(along)
    elif abs(dot(row.dir, n)) < 1e-3:
        c = sum(along) / len(along)
        faces = {0: (c, ("arr", it.id, "row", c, tuple(n)))}
        cu = across[0]
    else:
        return None
    span_lo, span_hi = min(across), max(across)
    lo_u = max([b for b, a0, a1 in blockers if b < span_lo - lane_off and a0 - tol <= c <= a1 + tol] +
               [span_lo - reach])
    hi_u = min([b for b, a0, a1 in blockers if b > span_hi + lane_off and a0 - tol <= c <= a1 + tol] +
               [span_hi + reach])
    nd = Node(("item", it.id), it.kind, LEAF, faces, min(lo_u, cu - 1.5 * lane_off),
              max(hi_u, cu + 1.5 * lane_off), theme.weights[it.kind] * getattr(it, "imp", 1.0), it.rule, it.id, it.label or u"Row")
    nd.home = cu
    nd.room_walls = it.room_walls
    nd.room = it.room
    nd.oc = (row.n, row.spacing) if 0 not in faces else None
    return nd


def _allowed(anchor, run, theme):
    if not anchor.located or anchor.rank > PART:
        return False
    return all(anchor.rank <= theme.anchors.get(x.kind, PART) for x in run)


def _crossing(D, t, tol):
    return sorted([x for x in D.nodes if x.crosses(t, tol)], key=lambda x: x.pos)


def _thin(run, side, fixed, tol):
    """Split a run into the targets the string references and those on the same line as one of them or as a
    datum (fixed positions): one reference locates both, the others align (03_Engine.md section 0.3).
    Plain loops: this runs for every run of every lane scored, and IronPython is slow with generators."""
    kept, dups = [], []
    order = run
    if len(run) > 1:           # the more important first: in a line, it is the one referenced
        order = sorted(run, key=lambda x: -x.weight)
    for x in order:
        p = x.face(side)[0]
        dup = False
        for q in fixed:
            if abs(p - q) <= tol:
                dup = True
                break
        if not dup:
            for y in kept:
                # in line with a kept target of the same kind and at least its importance: a WC is never
                # located by the grab bar behind it
                if y.kind == x.kind and y.weight >= x.weight and abs(p - y.face(side)[0]) <= tol:
                    dup = True
                    break
        if dup:
            dups.append(x)
        else:
            kept.append(x)
    if order is not run:
        pos = dict((id(x), i) for i, x in enumerate(run))
        kept.sort(key=lambda x: pos[id(x)])
        dups.sort(key=lambda x: pos[id(x)])
    return kept, dups


def lane_candidates(di, D, t, cross, theme, min_seg, size, tol, tier=None, typ=(), memo=None):
    """The strings worth drawing on one lane now: each run of unlocated targets from the nearest allowed datum
    below it and above it. cross: the nodes the lane crosses, sorted along n. tier: only targets of this rank
    (construction order, see select); a string passes over the others without referencing them.
    memo: a run's candidates depend only on its targets, its two datums and the lane, so when a pick elsewhere
    on the lane makes it be scored again they are reused (only the TYP. discount is applied afresh)."""
    out = []
    runs, cur = [], []
    over_grids = getattr(theme, "grids_last", False)
    one_family = getattr(theme, "one_family", False)
    for k, x in enumerate(cross):
        if not x.located and x.weight > 0 and (tier is None or x.rank == tier):
            if over_grids and cur and x.room is not None and cross[cur[-1]].room is not None                     and x.room != cross[cur[-1]].room:
                runs.append(cur)    # one string per room: it does not run on into the next room
                cur = []
            elif one_family and cur and x.rank == LEAF and cross[cur[-1]].rank == LEAF and                     x.label != cross[cur[-1]].label:
                runs.append(cur)    # restroom: one string per set of fixtures (lavatories, not lavatories and
                cur = []            # the urinal beside them)
            cur.append(k)
        elif over_grids and x.kind == "grid":
            continue                # hidden behind the finishes: the string passes over it
        elif x.located and x.rank <= PART and cur:
            runs.append(cur)
            cur = []
    if cur:
        runs.append(cur)
    for ks in runs:
        run = [cross[k] for k in ks]
        i0, i1 = ks[0], ks[-1]
        lim = PART              # the least stable datum every target in the run may hang from (see _allowed)
        for x in run:
            r = theme.anchors.get(x.kind, PART)
            if r < lim:
                lim = r
        found = {}
        last = getattr(theme, "grids_last", False)
        no_grids = getattr(theme, "no_grids", False)
        # room-bounded datums (furniture plans): a wall the string may hang from bounds the targets' room; a wall
        # of another room ends the search that way (the string would cross the room's edge)
        bound = None
        if last:
            for x in run:
                if x.room_walls is not None:
                    bound = set(x.room_walls) if bound is None else bound & set(x.room_walls)
        for side, rng in ((-1, range(i0 - 1, -1, -1)), (1, range(i1 + 1, len(cross)))):
            grid, walled = None, False
            for j in rng:
                y = cross[j]
                if y.located and y.rank <= lim:
                    if last and y.kind == "grid":
                        if no_grids:
                            continue            # hidden behind the finishes and never a datum here
                        if grid is None:
                            grid = y            # used only if no wall lies this way
                        continue
                    if bound is not None and y.key[0] == "wall" and y.key[1] not in bound:
                        walled = True       # another room's wall: the string would leave the room
                        break
                    found[side] = y
                    break
            if side not in found and grid is not None and not walled:
                found[side] = grid      # a grid serves only where no wall lies that way
        lo_a, hi_a = found.get(-1), found.get(1)
        if memo is None:
            memo = {}
        key = (di, tuple(x.key for x in run), lo_a.key if lo_a is not None else None,
               hi_a.key if hi_a is not None else None)
        got = memo.get((key, t))
        if got is None:
            # the lane-free part (references, segments, cost but witness length) is shared by every lane
            protos = memo.get(key)
            if protos is None:
                protos = memo[key] = _run_candidates(di, run, lo_a, hi_a, theme, min_seg, size, tol)
            got = []
            for proto, base in protos:
                c = Cand(di, t, proto.anchor, proto.side, proto.run, proto.value, 0.0, other=proto.other)
                c.dups = proto.dups
                c._typ = proto._typ
                if proto.run and proto.other is None:
                    near = 0.0
                    for x in proto.run:
                        if x.home is not None:
                            near += abs(t - x.home)
                    base = base + theme.c_near * near / size
                got.append((c, base))
            memo[(key, t)] = got
        skip = {}
        if one_family:
            # restroom: a string reaching past a nearer located wall of the room to a far one (the near wall stops
            # short of this lane) costs as much as a string of its own: a drafter measures from the near wall
            for side, a_ in ((-1, lo_a), (1, hi_a)):
                if a_ is None:
                    continue
                p0, p1 = sorted((a_.pos, run[0].pos if side < 0 else run[-1].pos))
                for y in D.nodes:
                    if y.located and y.rank <= lim and y.rank in (STRUCT, PART) and y is not a_ and                             p0 + tol < y.pos < p1 - tol and (bound is None or y.key[0] != "wall" or
                                                             y.key[1] in bound):
                        skip[side] = theme.c_string
                        break
        for c, base in got:
            c.cost = base * theme.typ_factor if (typ and c._typ is not None and c._typ in typ) else base
            if skip and c.other is None:
                c.cost += skip.get(c.side, 0.0)
            out.append(c)
    return out


def _run_candidates(di, run, lo_a, hi_a, theme, min_seg, size, tol):
    """[(candidate, cost before witness length and any TYP. discount)] for one run of targets between datums
    lo_a and hi_a, on no lane in particular (t=None): lane_candidates places copies on each lane."""
    t = None
    out = []
    eq_tol = theme.eq_tol_in / 12.0
    align_tol = max(tol, theme.align_in / 12.0)
    for side, anchor in ((-1, lo_a), (1, hi_a)):
        if anchor is None:
            continue
        # the whole run from this datum, or only the targets nearest it: a drafter stops a string before a
        # cramped pair and takes the rest from the wall in a string of their own
        for m in range(len(run), 0, -1):
            part = run[:m] if side < 0 else run[len(run) - m:]
            kept, dups = _thin(part, side, [anchor.face(-side)[0]], align_tol)
            if not kept:
                # every target is against the datum (within the field tolerance): located with no dimension
                c = Cand(di, t, anchor, side, [], sum(x.weight for x in dups), 0.01)
                c.dups = dups
                c._typ = None
                out.append((c, 0.01))
                continue
            c = Cand(di, t, anchor, side, kept, sum(x.weight for x in kept + dups), 0.0)
            c.dups = dups
            pts = [p[0] for p in c.points()]
            segs = [b - a for a, b in zip(pts, pts[1:])]
            short, bad = 0.0, False
            for sg in segs:
                if sg <= tol:
                    bad = True
                    break
                if sg < min_seg - tol:
                    # the shorter, the dearer: an 18" segment that won't hold its text costs about one c_short,
                    # a 2" offset between two fixtures nine; then a separate string from the wall is cheaper
                    short += min_seg / sg
            if bad:
                continue
            base = (theme.c_string + theme.c_ref * len(kept) + theme.c_len * (pts[-1] - pts[0]) / size
                    + theme.rank_cost[anchor.rank] + theme.c_short * short)
            # TYP. is for an element alone between its datums, not one picked out of a row
            c._typ = c.typ() if m == len(run) else None
            out.append((c, base))
    # EQ: the run is centred (one target) or evenly spaced (several) between the datums on both sides
    if lo_a is not None and hi_a is not None and all(0 in x.faces for x in run) and             len(set(x.rank for x in run)) == 1:
        kept, dups = _thin(run, 0, [lo_a.face(1)[0], hi_a.face(-1)[0]], align_tol)
        if kept:
            c = Cand(di, t, lo_a, -1, kept, sum(x.weight for x in run), 0.0, other=hi_a)
            c.dups = dups
            pts = [p[0] for p in c.points()]
            segs = [b - a for a, b in zip(pts, pts[1:])]
            if min(segs) > tol and max(segs) - min(segs) <= eq_tol:
                base = theme.eq_factor * (theme.c_string + theme.c_ref * len(kept) + theme.c_len * (
                    pts[-1] - pts[0]) / size + max(theme.rank_cost[lo_a.rank], theme.rank_cost[hi_a.rank]))
                c._typ = c.typ()
                out.append((c, base))
    return out


def candidates(di, D, theme, scale, p2m, size, tol, tier=None):
    """Every string worth drawing in direction D now (all lanes)."""
    min_seg = p2m(theme.min_seg_in, scale)
    out = []
    for t in D.lanes:
        out += lane_candidates(di, D, t, _crossing(D, t, tol), theme, min_seg, size, tol, tier)
    return out


def _plan_size(dirs):
    xs = [x.pos for D in dirs for x in D.nodes]
    return max(max(xs) - min(xs), 1.0) if xs else 1.0


def select(dirs, theme, scale, p2m, tol):
    """Greedy weighted cover in construction order: structural walls first, then partitions and toilet partitions,
    then doors, fixtures and furniture; each tier hangs from what the tiers before it located (never the reverse).
    Returns (chosen candidates, every candidate seen by signature).
    Incremental: each lane is scored once; after a pick only the lanes crossing a node whose state changed are
    scored again (a heap with stale entries skipped). Ties go to the first direction, lane and run, as a full
    rescan would pick them."""
    import heapq
    from bisect import bisect_left, bisect_right
    size = _plan_size(dirs)
    min_seg = p2m(theme.min_seg_in, scale)
    cross = [[_crossing(D, t, tol) for t in D.lanes] for D in dirs]
    version = [[0] * len(D.lanes) for D in dirs]
    seen = {}
    tier = [None]
    heap = []
    typ = set()
    memo = {}

    def score_lane(di, li):
        version[di][li] += 1
        v = version[di][li]
        for ci, c in enumerate(lane_candidates(di, dirs[di], dirs[di].lanes[li], cross[di][li], theme, min_seg,
                                               size, tol, tier[0], typ, memo)):
            sg = c.sig()
            if sg not in seen or c.score > seen[sg].score:
                seen[sg] = c
            heapq.heappush(heap, (-c.score, c.cost, di, li, ci, v, c))

    chosen = []
    for rank in (STRUCT, PART, LEAF):
        tier[0] = rank
        del heap[:]
        for di, D in enumerate(dirs):
            for li in range(len(D.lanes)):
                score_lane(di, li)
        # relations open to two or more elements of one family (same distance off the same kind of datum): one
        # string and a TYP. note covers them all, so they are cheap from the start, not only after the first pick
        share = {}
        for e in heap:
            k = e[-1]._typ
            if k is not None:
                share.setdefault(k, set()).add(e[-1].run[0].key)
        common = set(k for k, v in share.items() if len(v) > 1) - typ
        if common:
            typ.update(common)
            again = set()           # only the lanes that offered one of those relations are scored again
            for e in heap:
                if e[-1]._typ in common:
                    again.add((e[2], e[3]))
            for di, li in sorted(again):
                score_lane(di, li)
        _greedy(heap, version, dirs, chosen, score_lane, tol, typ)
    return [c for c in chosen if c.run], seen


def _greedy(heap, version, dirs, chosen, score_lane, tol, typ):
    import heapq
    from bisect import bisect_left, bisect_right
    while heap:
        _s, _c, di, li, _ci, v, best = heapq.heappop(heap)
        if v != version[di][li]:
            continue                    # stale: the lane was scored again since
        if best.value <= 0:
            break
        chosen.append(best)
        D = dirs[di]
        changed = []
        for x in best.run:
            x.located = True
            changed.append(x)
        for x in getattr(best, "dups", ()):
            x.located = True
            x.aligned = True
            best.aligned = getattr(best, "aligned", []) + [x.eid]
            changed.append(x)
        for x in D.nodes:           # in line with a wall (or an item of its kind) located now: located too (align)
            if x.located or x.weight <= 0:
                continue
            if any(in_line(x, y, tol) for y in best.run):
                x.located = True
                x.aligned = True
                if x.rank == LEAF:
                    best.aligned = getattr(best, "aligned", []) + [x.eid]
                changed.append(x)
        lanes = set()
        for x in changed:
            lanes.update(range(bisect_right(D.lanes, x.lo + tol), bisect_left(D.lanes, x.hi - tol)))
        sg = best._typ if best.run else None
        if sg is not None and sg not in typ:
            typ.add(sg)             # the same relation elsewhere now costs little (one TYP. note covers it)
            for x in D.nodes:
                if x.label == sg[0] and not x.located:
                    lanes.update(range(bisect_right(D.lanes, x.lo + tol), bisect_left(D.lanes, x.hi - tol)))
        for k in sorted(lanes):
            score_lane(di, k)


def _overlap(a, b, tol):
    return a[0] < b[1] - tol and b[0] < a[1] - tol


def arrange(chosen, dirs, tol, bounds=None):
    """Strings humans can trace: on a shared lane where every reference is still crossed, busiest lanes
    first; then strings on one lane that share a datum become one chain. Returns [(d, t, points)]."""
    strings = [{"d": c.d, "t": c.t, "pts": c.points(), "rule": c.run[0].rule, "eq": c.other is not None,
                "nodes": [c.anchor] + list(c.run) + ([c.other] if c.other is not None else []),
                "targets": [x.key for x in c.run], "aligned": list(getattr(c, "aligned", []))} for c in chosen]
    for di in range(len(dirs)):
        mine = [s for s in strings if s["d"] == di]
        for s in sorted(mine, key=lambda s: len(s["nodes"])):
            use = {}
            for o in mine:
                if o is not s:
                    use[round(o["t"], 4)] = use.get(round(o["t"], 4), 0) + 1
            for lt, _cnt in sorted(use.items(), key=lambda kv: -kv[1]):
                if abs(lt - s["t"]) <= tol or not all(x.crosses(lt, tol) for x in s["nodes"]):
                    continue
                ext = (s["pts"][0][0], s["pts"][-1][0])
                clash = [o for o in mine if o is not s and abs(o["t"] - lt) <= tol and
                         _overlap(ext, (o["pts"][0][0], o["pts"][-1][0]), tol)]
                if not clash:
                    s["t"] = lt
                    break
    merged = []
    for s in strings:
        for m in merged:
            if m["d"] == s["d"] and abs(m["t"] - s["t"]) <= tol and m["rule"] == s["rule"] and \
                    not m["eq"] and not s["eq"] and \
                    set(p[1] for p in m["pts"]) & set(p[1] for p in s["pts"]) and \
                    not _overlap((m["pts"][0][0], m["pts"][-1][0]), (s["pts"][0][0], s["pts"][-1][0]), tol):
                pts = dict((p[1], p) for p in m["pts"] + s["pts"])
                m["pts"] = sorted(pts.values(), key=lambda p: p[0])
                m["nodes"] += s["nodes"]
                m["targets"] += s["targets"]
                m["aligned"] += s["aligned"]
                break
        else:
            merged.append(s)
    return merged


def _repeats(pts, kinds, eq_tol, n_min):
    """Runs of >= n_min equally spaced targets of one kind in a string's points: [(i, j)] index ranges."""
    out, i = [], 0
    while i < len(pts) - 1:
        j = i
        if kinds[i]:
            gap = pts[i + 1][0] - pts[i][0]
            while j + 1 < len(pts) and kinds[j + 1] == kinds[i] and \
                    abs((pts[j + 1][0] - pts[j][0]) - gap) <= eq_tol:
                j += 1
        if j - i + 1 >= n_min:
            out.append((i, j))
            i = j
        else:
            i += 1
    return out


def _typical(dims):
    """The same family at the same distance (to 1/8") from the same kind of datum, same side, more than once:
    dimension the first, note it TYP., and locate the others by that note (03_Engine.md section 0.3)."""
    groups, out = {}, []
    for d in dims:
        k = getattr(d, "typ_key", None)
        if k is None:
            out.append(d)
            continue
        if k in groups:
            keep = groups[k]
            keep.counted.append(d.typ_target)
            keep.note = u"TYP."
            keep.typ_n = getattr(keep, "typ_n", 1) + 1
            continue
        groups[k] = d
        out.append(d)
    return out


def to_dims(strings, dirs, theme=None):
    """Strings -> planner Dims. d.overrides {segment index: "EQ" | ("rep", spaces, spacing)}: an EQ string shows
    EQ on every segment; n_min or more equally spaced targets keep only the first and last reference and read
    "n @ spacing" (the ones between are located by count, listed in d.counted)."""
    eq_tol = (theme.eq_tol_in if theme else 0.125) / 12.0
    n_min = theme.repeat_min if theme else 4
    out = []
    for s in strings:
        D = dirs[s["d"]]
        pts = list(s["pts"])
        overrides, counted = {}, []
        if s.get("eq"):
            overrides = dict((i, "EQ") for i in range(len(pts) - 1))
        else:
            targets = set(s.get("targets", ()))
            kind_of = {}
            for x in s["nodes"]:
                if x.key in targets:
                    for f in x.faces.values():
                        kind_of[f[1]] = x.kind
            kinds = [kind_of.get(p[1]) for p in pts]
            keep, groups = [], _repeats(pts, kinds, eq_tol, n_min)
            gi = dict((i, j) for i, j in groups)
            k = 0
            while k < len(pts):
                keep.append(pts[k])
                if k in gi:
                    j = gi[k]
                    counted += [p[1][1] for p in pts[k + 1:j]]
                    overrides[len(keep) - 1] = ("rep", j - k, (pts[j][0] - pts[k][0]) / float(j - k))
                    k = j
                else:
                    k += 1
            pts = keep
        d = Dim(s["rule"], [p[1] for p in pts], at(pts[0][0], D.n, s["t"], D.u), at(pts[-1][0], D.n, s["t"], D.u))
        d.u, d.at_u, d.lean = D.n, [p[0] for p in pts], True
        d.overrides, d.counted, d.eq = overrides, counted + list(s.get("aligned", [])), bool(s.get("eq"))
        d.typ_key = None
        tg = [x for x in s["nodes"] if x.key in set(s.get("targets", ()))]
        if not d.eq and len(pts) == 2 and len(tg) == 1 and tg[0].rank == LEAF and tg[0].label:
            dat = [x for x in s["nodes"] if x.key not in set(s.get("targets", ()))]
            first_is_target = pts[0][1][:2] == tg[0].faces.get(0, tg[0].face(-1))[1][:2]
            d.typ_key = (tg[0].label, tg[0].kind, dat[0].kind if dat else None, s["d"],
                         int(round((pts[1][0] - pts[0][0]) * 96)), first_is_target)
            d.typ_target = tg[0].eid
        elif d.eq and len(pts) == 3 and len(tg) == 1 and tg[0].rank == LEAF and tg[0].label:
            # centred between two datums (a WC between its stall partitions): typical when the same family is
            # centred in a space of the same width
            dat = [x for x in s["nodes"] if x.key not in set(s.get("targets", ()))]
            d.typ_key = (tg[0].label, tg[0].kind, tuple(sorted(x.kind for x in dat)), s["d"], "EQ",
                         int(round((pts[2][0] - pts[0][0]) * 96)))
            d.typ_target = tg[0].eid
        out.append(d)
    return out


def for_purpose(theme, purpose):
    """A copy of the theme with the kinds the plan's purpose turns on or off."""
    import copy
    th = copy.copy(theme)
    th.weights = dict(theme.weights)
    p = PURPOSES.get(purpose, PURPOSES["construction"])
    for k in p["off"]:
        th.weights[k] = 0.0
    for k, w in p["on"].items():
        th.weights[k] = max(th.weights.get(k, 0.0), w)
    th.datums = tuple(p.get("datum", ()))
    if p.get("anchors"):
        th.anchors = dict(theme.anchors)
        th.anchors.update(p["anchors"])
    if p.get("rank_cost"):
        th.rank_cost = p["rank_cost"]
    th.grids_last = bool(p.get("grids_last"))
    th.no_grids = bool(p.get("no_grids"))
    th.one_family = bool(p.get("one_family"))
    for k in th.datums:
        th.weights[k] = 0.0
    return th


def plan(walls, grids, openings, items, theme, scale, p2m, bounds=None, tol=1.0 / 256.0, rules=None,
         alternates=2, purpose="construction", office_face="core", defer=None, given=None, oc_noted=False,
         typ_door=True):
    """The whole engine. Returns a dict: dims, alternates (Dims not chosen, the best few per target), metrics,
    unlocated [(id, kind, label)], deferred {id: view label}.
    purpose: what the plan is for (PURPOSES). office_face: the office's face for new walls ("core" / "finish").
    defer: {element id: label of the larger-scale view that dimensions it}.
    given: [(element id, (dx, dy))] measured by the dimensions already in the view (see build).
    oc_noted: a text note in the view already gives the row spacing ("O.C."): no "@ s O.C." under the strings.
    typ_door: doors TYP_DOOR_IN from the adjacent wall get no strings; door_note in the result is the note's text
    when any were left to it."""
    if isinstance(theme, str) or not hasattr(theme, "weights"):
        theme = THEME_BY_KEY.get(theme, THEMES[0])
    theme = for_purpose(theme, purpose)
    if purpose in ("enlarged", "restroom") or scale <= 48:
        # at 1/4" and larger an opening is set out by its edges, not its centre (the centre serves the small-
        # scale plans, where the jambs would crowd the string)
        theme.door_ref = "edges"
    face = PURPOSES.get(purpose, PURPOSES["construction"])["face"]
    face = office_face if face == "office" else face
    defer = dict(defer or {})
    for it in items:
        it.imp = importance(it, purpose)
    skipped = [it for it in items if it.imp <= 0]
    items = [it for it in items if it.imp > 0]
    dirs = build(walls, grids, openings, items, theme, scale, p2m, bounds, tol, rules, face, defer, given, typ_door)
    typ_doors = sorted(set(i for D in dirs for i in D.typical))
    chosen, seen = select(dirs, theme, scale, p2m, tol)
    strings = arrange(chosen, dirs, tol, bounds)
    dims = _typical(to_dims(strings, dirs, theme))
    rows = dict((it.id, it.row) for it in items if it.row is not None)
    for d in dims:
        d.oc = {}
        if oc_noted:
            continue            # a note in the view already gives the spacing               # segment index -> (count, spacing): "@ s O.C." below it (revit_io)
        for i, r in enumerate(d.refs):
            if r[0] == "arr" and r[2] in ("lo", "hi") and r[1] in rows:
                d.oc[max(i - 1, 0)] = (rows[r[1]].n, rows[r[1]].spacing)
    for d in dims:
        d.min_seg = p2m(theme.min_seg_in, scale)     # shorter segments get their text moved out (revit_io)

    picked = set(c.sig() for c in chosen)
    per, alts = {}, []
    for c in sorted(seen.values(), key=lambda c: -c.score):
        if c.sig() in picked or not c.run:
            continue
        if any(per.get(x.key, 0) < alternates for x in c.run):
            for x in c.run:
                per[x.key] = per.get(x.key, 0) + 1
            alts.append({"d": c.d, "t": c.t, "pts": c.points(), "rule": c.run[0].rule, "eq": c.other is not None,
                         "nodes": [c.anchor] + list(c.run) + ([c.other] if c.other is not None else []),
                         "targets": [x.key for x in c.run]})
    alt_dims = to_dims(alts, dirs, theme)
    for d in alt_dims:
        d.alternate = True

    targets = [x for D in dirs for x in D.nodes if x.rank >= STRUCT and x.weight > 0]
    seen_ids, unlocated, n_loc, n_all = set(), [], 0, 0
    for x in targets:
        key = x.key
        ok = all(y.located for D in dirs for y in D.nodes if y.key == key and y.weight > 0)
        if key in seen_ids:
            continue
        seen_ids.add(key)
        n_all += 1
        if ok:
            n_loc += 1
        else:
            unlocated.append((x.eid, x.kind, x.label))
    min_seg = p2m(theme.min_seg_in, scale)
    segs = [b - a for d in dims for a, b in zip(d.at_u, d.at_u[1:])]
    metrics = {"theme": theme.key, "targets": n_all, "located": n_loc, "strings": len(dims),
               "segments": len(segs), "short": sum(1 for s in segs if s < min_seg - tol),
               "lanes": len(set((s["d"], round(s["t"], 3)) for s in strings)), "purpose": purpose, "face": face,
               "deferred": len(defer), "eq": sum(1 for d in dims if d.eq),
               "repeats": sum(1 for d in dims for o in d.overrides.values() if o != "EQ"),
               "typical": sum(1 for d in dims if d.note == u"TYP."), "not_this_plan": len(skipped),
               "already": len(set(y.key for D in dirs for y in D.nodes if getattr(y, "given", False)))}
    marks = [(it.id, it.pt, it.kind, it.label) for it in items if theme.weights.get(it.kind)]
    # what this plan leaves without a dimension, and why (03_Engine.md section 10, lesson 10)
    labels = dict((it.id, it.label) for it in items)
    labels.update(dict((w.id, u"Toilet partition" if getattr(w, "panel", False) else u"Partition") for w in walls))
    labels.update(dict((o.id, u"Opening") for o in openings))
    left = [(why_not(it, purpose), it.label or u"Element", it.id) for it in skipped]
    left += [(u"Set out on {0}".format(sheet), labels.get(i, u"Element"), i) for i, sheet in defer.items()]
    left += [(NO_DATUM, lab or u"Element", i) for i, _k, lab in unlocated]
    left += [(WHY_TYP_DOOR, u"Door", i) for i in typ_doors]
    return {"skipped": [(it.id, it.label) for it in skipped],
            "dims": dims, "alternates": alt_dims, "metrics": metrics, "unlocated": unlocated, "marks": marks,
            "deferred": defer, "left_out": left_out(left), "typical_doors": typ_doors,
            "door_note": TYP_DOOR_NOTE if typ_doors else u""}


# Points other drawings locate (plumbing, storm water): a furniture or floor plan does not dimension them.
MEP_WORDS = (u"DRAIN", u"DOWNPIPE", u"DOWNSPOUT", u"RAINWATER", u"GUTTER", u"CLEANOUT", u"CLEAN OUT",
             u"FLOOR SINK", u"FLOOR_SINK", u"SINK_FLOOR", u"FAUCET", u"TAPS", u"VALVE", u"SLEEVE")
CEILING_Z = 7.0     # feet above the level: an element whose bottom is higher is ceiling- or high-wall-mounted
FIXTURE_WORDS = (u"TOILET", u"WATER CLOSET", u"URINAL", u"LAVATORY", u"SINK", u"SHOWER", u"DRINKING",
                 u"FOUNTAIN", u"BOTTLE FILL", u"MOP", u"BIDET", u"BATH")
# restroom accessories: located in the interior elevations (mounting heights, relative to their fixture)
ACCESSORY_RE = re.compile(u"|".join((
    r"GRAB[ _-]?BAR", r"DISPENSER", r"DRYER", r"MIRROR", r"\bSHELV", r"\bSHELF", r"RECYCL", r"\bBINS?\b",
    r"TRASH", r"RECEPTACLE", r"\bWASTE\b", r"\bHOOKS?\b", r"SEAT[ _]COVER", r"NAPKIN", r"\bSOAP", r"PAPER",
    r"TISSUE", r"BABY", r"CHANG", r"SANITARY", r"\bROBE", r"\bSIGN(AGE|S)?\b")))


NO_DATUM = u"No wall of its room to measure from"
WHY_MEP = u"Located on the plumbing / storm-water drawings"
WHY_CEILING = u"Ceiling- or high-mounted: on the reflected ceiling plan"
WHY_ACCESSORY = u"Restroom accessory: located in the interior elevations"
WHY_LOOSE = u"Movable piece: placed by the layout, not dimensioned"
# Loose furniture (decided 2026-12-11): a repeated layout (a row or array) and a large free-standing piece are set
# out; a single movable piece never is - carts, bins, stools, chairs, anything on casters.
LOOSE_RE = re.compile(r"\bCARTS?\b|TROLLEY|\bDOLLY|\bBINS?\b|STOOL|CHAIRS?\b|CASTERS?\b|TRASH|RECYCL|\bWASTE\b")
LARGE_FT = 4.0      # a loose piece whose longer side in plan is at least this is a large piece


def why_not(it, purpose):
    """Why importance() leaves this element off a plan of this purpose, in the report's words (u"" when it
    does not)."""
    raw = (it.label or u"").upper()
    name = raw.replace(u"_", u" ")
    mep = [w for w in MEP_WORDS if w in raw or w in name]
    if mep == [u"VALVE"] and any(w in name for w in FIXTURE_WORDS):
        mep = []                    # a flush-valve water closet or urinal is a fixture, not a valve
    if mep:
        return WHY_MEP
    if purpose != "rcp" and (it.ceiling or (it.z_lo is not None and it.z_lo > CEILING_Z)):
        return WHY_CEILING
    if purpose == "restroom" and ACCESSORY_RE.search(name):
        return WHY_ACCESSORY
    if purpose == "furniture" and it.row is None:   # a row or array is a layout, whatever it is made of
        if LOOSE_RE.search(name):
            return WHY_LOOSE
        if it.cat == "OST_Furniture" and it.size is not None and it.size < LARGE_FT:
            return WHY_LOOSE
    return u""


OFF_SHELL = u"Not this plan's: it measures the building shell (walls, grids, openings), not the furniture"


def off_purpose(recs, purpose):
    """Dimensions already in the view that do not belong to a plan of this purpose (03_Engine.md section 10,
    lesson 8). recs: [(dimension id, kinds of what it references, its note text)], kinds from "wall", "grid",
    "door", "item", "other". Returns [(dimension id, reason)]; the window flags them, and only the user removes
    one. A furniture plan sets out furniture and equipment from the walls: a dimension that touches no item is
    the shell's (overall lengths, door locations, wall jogs) and belongs on the dimension plan. A CLEAR
    dimension (an egress width) stays, and so does one whose references could not be read."""
    if purpose != "furniture":
        return []
    out = []
    for did, kinds, note in recs:
        kinds = set(kinds)
        if not kinds or "item" in kinds or "other" in kinds:
            continue
        if u"CLEAR" in (note or u"").upper():
            continue
        out.append((did, OFF_SHELL))
    return out


def left_out(rows):
    """Group (reason, label, element id) rows for the report: [(reason, total, [(label, count)], [ids])], the
    reasons in the order they first appear, the labels of each by count. An element counts once per reason."""
    order, by = [], {}
    for reason, label, eid in rows:
        if reason not in by:
            by[reason] = ({}, [])
            order.append(reason)
        counts, ids = by[reason]
        if eid in ids:
            continue
        ids.append(eid)
        counts[label] = counts.get(label, 0) + 1
    return [(r, len(by[r][1]), sorted(by[r][0].items(), key=lambda kv: (-kv[1], kv[0])), by[r][1]) for r in order]


def left_out_lines(groups, kinds=4):
    """The report lines for left_out() groups: the reason, how many, and the most common kinds of element."""
    out = []
    for reason, total, counts, _ids in groups:
        names = u", ".join(u"{0} {1}".format(n, lab) if n > 1 else lab for lab, n in counts[:kinds])
        more = len(counts) - kinds
        out.append(u"{0}: {1} element(s) - {2}{3}".format(
            reason, total, names, u", and {0} more kind(s)".format(more) if more > 0 else u""))
    return out


def importance(it, purpose):
    """Does this element deserve a dimension on a plan of this purpose (0 no, 1 yes)? Plans locate what the plan
    is about: a floor plan does not set out ceiling-mounted items (the reflected ceiling plan does) nor the
    plumbing and storm-water points the MEP drawings locate (03_Engine.md section 10). why_not() gives the
    reason in words."""
    if why_not(it, purpose):
        return 0.0
    name = (it.label or u"").upper().replace(u"_", u" ")
    if purpose == "restroom":
        if getattr(it, "cat", None) == "OST_PlumbingFixtures" or any(w in name for w in FIXTURE_WORDS):
            return 1.5          # the fixtures are what the plan sets out
    return 1.0


def dense_items(items, scale, per_sq_in=1.0):
    """Ids of the items standing in rooms too crowded to dimension legibly at this scale: more than per_sq_in
    elements per square inch of the room on paper. Their set-out belongs on the enlarged plan; an open room
    (a hall with a few rows of tables) is set out here. Items with no room read count as crowded."""
    count = {}
    for it in items:
        if it.room is not None:
            count[it.room] = count.get(it.room, 0) + 1
    k = (12.0 / scale) ** 2         # square feet in the model -> square inches on paper
    out = set()
    for it in items:
        if it.room is None or not it.room_area:
            out.add(it.id)
        elif count[it.room] / (it.room_area * k) > per_sq_in:
            out.add(it.id)
    return out


def deferred(pwalls, openings, items, views, tol=0.01, dense=None):
    """{id: sheet number} of the partitions, doors and items a larger-scale plan dimensions. Walls defer to
    construction / enlarged plans; items also to furniture plans. dense: when given, only these item ids defer
    (an item in an open room is set out on this plan even when an enlarged plan also shows it)."""
    def inside(r, p):
        return r[0][0] - tol <= p[0] <= r[1][0] + tol and r[0][1] - tol <= p[1] <= r[1][1] + tol
    out = {}
    for rect, sheet, purpose in views:
        walls_too = purpose in ("construction", "enlarged")
        if purpose not in ("construction", "enlarged", "furniture"):
            continue
        if walls_too:
            for w in pwalls:
                if not w.exterior and inside(rect, w.p0) and inside(rect, w.p1):
                    out.setdefault(w.id, sheet)
            for o in openings:
                if inside(rect, o.pt):
                    out.setdefault(o.id, sheet)
        for it in items:
            if (dense is None or it.id in dense) and inside(rect, it.pt):
                out.setdefault(it.id, sheet)
    return out


class Panel(object):
    """A toilet partition panel, urinal screen or pilaster line read from a manufacturer family's geometry: a thin
    wall with two faces. Use as_wall() to hand it to build() with the walls."""

    def __init__(self, pid, eid, p0, p1, nrm, lo, hi, label=u"Toilet partition"):
        self.pid = pid          # "<element id>:<n>", unique per panel
        self.eid = eid          # the family instance
        self.p0, self.p1 = p0, p1
        self.nrm = unit(nrm)    # panel normal (world)
        self.lo, self.hi = lo, hi   # face positions along nrm
        self.label = label
        self.room = None        # the room it stands in, when read (revit_io.panel_rooms)

    def as_wall(self):
        from autodim.planner import PWall
        faces = {"ext": self.hi, "int": self.lo, "core_ext": self.hi, "core_int": self.lo}
        w = PWall(self.pid, self.p0, self.p1, self.nrm, faces, self.hi - self.lo)
        w.panel, w.eid, w.label, w.room = True, self.eid, self.label, self.room
        return w
