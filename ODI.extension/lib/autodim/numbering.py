# -*- coding: utf-8 -*-
"""Manage Annotations: room and door numbers (03_Engine.md section 17).

Pure Python (no Revit), tested offline. numbering_io reads a level's rooms and doors and writes the numbers.

Rooms are numbered like a street: the corridor (a room named corridor / hall / aisle..., else the room most rooms
open off) is the street and takes the level's base number (level 1: 100). Walking it from its entrance, rooms on
the left take odd numbers (101, 103, ...) and rooms on the right even ones (102, 104, ...), in the order they open
off it; a room reached only through another room follows it on the same side. Rooms no door reaches come last, in
reading order.

Each door belongs to the room it leads into from the street side (the deeper room; an outside door to its one
room). A room's main door - the one it is entered by - takes A (101A), its other doors B, C, ... by distance from
it. Doors with no room are left alone. Model units (feet)."""

import re

STREET_WORDS = (u"CORRIDOR", u"CORR", u"HALL", u"HALLWAY", u"AISLE", u"CIRCULATION", u"PASSAGE", u"GALLERY",
                u"STREET", u"CONCOURSE")
_STREET_RE = re.compile(u"(?<![A-Z0-9])(" + u"|".join(STREET_WORDS) + u")(?![A-Z])")
LETTERS = u"ABCDEFGHJKLMNPQRSTUVWXYZ"          # no I or O: they read as 1 and 0


class Rm(object):
    """A room: id, number, name, area, c (x, y) a point inside it, box (x0, y0, x1, y1), movable (not in a group)."""

    def __init__(self, rid, number, name, area, c, box, movable=True):
        self.id, self.number, self.name, self.area = rid, number or u"", name or u"", area
        self.c, self.box, self.movable = c, box, movable


class Dr(object):
    """A door: id, mark, pt (x, y), rooms (from, to) ids or None, width, new (built in the view's phase),
    movable (not in a group)."""

    def __init__(self, did, mark, pt, rooms, width=0.0, new=True, movable=True):
        self.id, self.mark, self.pt = did, mark or u"", pt
        self.rooms = tuple(r for r in rooms if r is not None)
        if len(self.rooms) == 2 and self.rooms[0] == self.rooms[1]:
            self.rooms = self.rooms[:1]
        self.width, self.new, self.movable = width, new, movable


def level_base(level_name, order_index=None):
    """The level's base number: the first number in its name (LEVEL 01 -> 100, L2 -> 200), else its place among
    the levels with rooms (1-based) * 100. Ground floor is level 1."""
    m = re.search(r"(\d+)", level_name or u"")
    if m:
        n = int(m.group(1))
        if 0 < n < 100:
            return n * 100
    return max(1, order_index or 1) * 100


def is_street(name):
    return bool(_STREET_RE.search((name or u"").upper()))


def letter(k):
    """0 -> A ... 23 -> Z, 24 -> AA ..."""
    n = len(LETTERS)
    return LETTERS[k] if k < n else letter(k // n - 1) + LETTERS[k % n]


def _dist(a, b):
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5


def plan(rooms, doors, base, renumber_rooms=True, existing_doors=False, street_ids=None):
    """{"rooms": {id: new number}, "doors": {id: new mark}, "street": [ids], "side": {id: +1 left / -1 right / 0},
        "owner": {door id: room id}, "main": {room id: door id}, "skipped": [(id, why)]}.
    Only changes are listed (a room or door whose number is already right is left out). base: the level's base
    number (100). renumber_rooms False: rooms keep their numbers and the doors follow them. existing_doors: doors
    built before the view's phase are renumbered too (else they keep their marks). street_ids: the street(s),
    else found by name or as the room most rooms open off."""
    rm = dict((r.id, r) for r in rooms)
    adj = dict((r.id, {}) for r in rooms)              # room -> {neighbour: [doors]}
    outside = dict((r.id, []) for r in rooms)           # room -> [doors to outside / no room]
    ds = []
    for d in doors:
        rs = tuple(r for r in d.rooms if r in rm)
        if not rs:
            continue                                    # no room on this level: left alone
        ds.append((d, rs))
        if len(rs) == 2:
            a, b = rs
            adj[a].setdefault(b, []).append(d)
            adj[b].setdefault(a, []).append(d)
        else:
            outside[rs[0]].append(d)

    # ---- the street
    if street_ids:
        streets = [i for i in street_ids if i in rm]
    else:
        streets = [r.id for r in rooms if is_street(r.name)]
        if not streets:
            hub = sorted((r for r in rooms if adj[r.id]),
                         key=lambda r: (-len(adj[r.id]), -sum(len(v) for v in adj[r.id].values()), -r.area))
            streets = [hub[0].id] if hub else []
    streets.sort(key=lambda i: (-len(adj[i]), -rm[i].area))

    # ---- the walk: entrance, direction, left / right
    axis, centre = (1.0, 0.0), None
    if streets:
        s = rm[streets[0]]
        b = s.box
        centre = ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0)
        axis = (1.0, 0.0) if (b[2] - b[0]) >= (b[3] - b[1]) else (0.0, 1.0)
        ent = sorted(outside[s.id], key=lambda d: (-d.width, d.pt[0], -d.pt[1]))
        if ent:
            t_ent = (ent[0].pt[0] - centre[0]) * axis[0] + (ent[0].pt[1] - centre[1]) * axis[1]
            if t_ent > 0:
                axis = (-axis[0], -axis[1])             # walk from the entrance end
        elif axis == (0.0, 1.0):
            axis = (0.0, -1.0)                          # no entrance: read top down / left to right

    def t_of(p):
        return (p[0] - centre[0]) * axis[0] + (p[1] - centre[1]) * axis[1] if centre else p[0] - p[1]

    def side_of(p):
        if centre is None:
            return 0
        v = (p[0] - centre[0], p[1] - centre[1])
        cr = axis[0] * v[1] - axis[1] * v[0]
        return 1 if cr > 1e-6 else (-1 if cr < -1e-6 else 0)

    # ---- tree: who opens off whom (breadth first from the streets)
    parent, depth, via = {}, {}, {}
    queue = []
    for sid in streets:
        parent[sid], depth[sid] = None, 0
        queue.append(sid)
    while queue:
        a = queue.pop(0)
        nbrs = sorted(adj[a].items(), key=lambda kv: min(t_of(d.pt) for d in kv[1]))
        for b, dd in nbrs:
            if b in depth:
                continue
            parent[b], depth[b] = a, depth[a] + 1
            via[b] = dd
            queue.append(b)
    unreached = [r.id for r in rooms if r.id not in depth]

    # ---- sides: a room off the street by where its door is; its own rooms follow it
    side = {}
    for sid in streets:
        side[sid] = 0
    kids = {}
    for b, a in parent.items():
        if a is not None:
            kids.setdefault(a, []).append(b)

    def enter_pt(b):
        dd = via.get(b) or []
        return (sum(d.pt[0] for d in dd) / len(dd), sum(d.pt[1] for d in dd) / len(dd)) if dd else rm[b].c

    seq = {1: [], -1: [], 0: []}

    def walk(b, sd):
        side[b] = sd
        seq[sd].append(b)
        for k in sorted(kids.get(b, []), key=lambda k: t_of(enter_pt(k))):
            walk(k, sd)
    for sid in streets:
        for k in sorted(kids.get(sid, []), key=lambda k: t_of(enter_pt(k))):
            if k in streets:
                continue
            sd = side_of(enter_pt(k))
            if sd == 0:
                sd = side_of(rm[k].c) or 1
            walk(k, sd)
    rest = sorted(unreached, key=lambda i: (-round(rm[i].c[1], 0), rm[i].c[0]))
    for i in rest:
        sd = side_of(rm[i].c) if centre else 0
        side[i] = sd
        seq[sd if sd else 1].append(i)

    # ---- room numbers
    new_no = {}
    if renumber_rooms:
        if streets:
            new_no[streets[0]] = base
            extra = [s for s in streets[1:]]
            for k, sid in enumerate(extra):             # more corridors: first on alternate sides
                seq[1 if k % 2 == 0 else -1].insert(0, sid)
                side[sid] = 1 if k % 2 == 0 else -1
            n_odd, n_even = base + 1, base + 2
            for i in seq[1]:
                new_no[i] = n_odd
                n_odd += 2
            for i in seq[-1]:
                new_no[i] = n_even
                n_even += 2
            nxt = max([n_odd, n_even])
            for i in seq[0]:
                new_no[i] = nxt
                nxt += 1
        else:
            n = base + 1
            for i in seq[1] + seq[-1] + seq[0]:
                new_no[i] = n
                n += 1
        new_no = dict((i, u"{0}".format(v)) for i, v in new_no.items())
    skipped = []
    for r in rooms:
        new_no.setdefault(r.id, r.number)
        if new_no[r.id] != r.number and not r.movable:
            skipped.append((r.id, u"in a group"))
            new_no[r.id] = r.number                     # keeps its number; its doors follow that

    # ---- doors: owner, main door, letters
    owner = {}
    for d, rs in ds:
        if len(rs) == 1:
            owner[d.id] = rs[0]
            continue
        a, b = rs
        if parent.get(b) == a:
            owner[d.id] = b
        elif parent.get(a) == b:
            owner[d.id] = a
        else:
            da, db = depth.get(a, 99), depth.get(b, 99)
            if da != db:
                owner[d.id] = a if da > db else b
            else:
                owner[d.id] = a if rm[a].area <= rm[b].area else b
    byroom = {}
    dmap = dict((d.id, d) for d, _rs in ds)
    for did, rid in owner.items():
        byroom.setdefault(rid, []).append(dmap[did])
    main = {}
    new_mark = {}
    for rid, dl in byroom.items():
        to_parent = [d for d in dl if parent.get(rid) is not None and parent[rid] in d.rooms]
        pool = to_parent or [d for d in dl if len([r for r in d.rooms if r in rm]) == 1] or dl
        m = sorted(pool, key=lambda d: (-round(d.width, 3), t_of(d.pt), d.pt[0], -d.pt[1]))[0]
        main[rid] = m.id
        rest_d = sorted((d for d in dl if d.id != m.id),
                        key=lambda d: (0 if d in to_parent else 1, round(_dist(d.pt, m.pt), 3), d.pt[0], -d.pt[1]))
        k = 0
        for d in [m] + rest_d:
            if not (d.new or existing_doors):
                continue                                # built before this phase: keeps its mark
            if not new_no[rid]:
                skipped.append((d.id, u"its room has no number"))
                continue
            mk = new_no[rid] + letter(k)
            k += 1
            if mk != d.mark:
                new_mark[d.id] = mk
    rooms_out = dict((r.id, new_no[r.id]) for r in rooms if new_no[r.id] != r.number)
    for d, _rs in ds:
        if d.id in new_mark and not d.movable:
            skipped.append((d.id, u"in a group"))
            del new_mark[d.id]
    return {"rooms": rooms_out, "doors": new_mark, "street": streets, "side": side, "owner": owner,
            "main": main, "numbers": new_no, "skipped": skipped, "axis": axis}
