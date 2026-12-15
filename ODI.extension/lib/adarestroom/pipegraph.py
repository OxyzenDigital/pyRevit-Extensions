# -*- coding: utf-8 -*-
"""A row's piping as a graph of connectors, without Revit: what belongs to the row's network, where it leaves the
room (its tie-in), and whether what stands there is clean. tiein.py builds the graph from the model and acts on it.

Node: one pipe, fitting, accessory or fixture. kind 'pipe' / 'fitting' / 'accessory' / 'fixture' / 'other'; rid: the
restroom ID it is tagged with (None: untagged); sys: 'san' / 'vent' / 'cw' / 'hw' / None; ends: a pipe's two end
points; conns: {connector id: Conn}. Conn: pt (x, y, z feet), sys, refs [(node id, connector id)], out (unit vector
pointing out of its element).

Region of a system: what Update removes and rebuilds - reached from the row's fixtures and from what is tagged with
the row's IDs, through connectors, never

  - across the tie-in connector (the room's network ends there; past it is the building's),
  - into a fixture, or into anything tagged with another room's ID,
  - into an untagged pipe that leads anywhere but back into the network (yours: it stays, and is listed).

Untagged fittings and accessories inside (the reducers Revit adds, caps, unions) belong to the region."""

import math

TOL = 0.02                 # feet: points closer than this are the same point (1/4")
MIN_LEN = 0.125 / 12.0     # feet: a pipe shorter than 1/8" is a zero-length leftover


class Conn(object):
    def __init__(self, pt, sys=None, refs=None, out=None):
        self.pt = tuple(pt)
        self.sys = sys
        self.refs = list(refs or [])
        self.out = tuple(out) if out is not None else None


class Node(object):
    def __init__(self, nid, kind, rid=None, sys=None, role=None, conns=None, ends=None):
        self.id = nid
        self.kind = kind
        self.rid = rid
        self.sys = sys
        self.role = role
        self.conns = dict(conns or {})
        self.ends = ends

    @property
    def length(self):
        if self.ends is None:
            return None
        return _dist(self.ends[0], self.ends[1])


class Graph(object):
    def __init__(self, nodes=None):
        self.nodes = dict((n.id, n) for n in (nodes or []))

    def add(self, node):
        self.nodes[node.id] = node
        return node

    def node(self, nid):
        return self.nodes.get(nid)

    def link(self, a, ca, b, cb):
        """Join connector ca of node a and cb of node b (both ways)."""
        self.nodes[a].conns[ca].refs.append((b, cb))
        self.nodes[b].conns[cb].refs.append((a, ca))


def _dist(p, q):
    return math.sqrt(sum((x - y) ** 2 for x, y in zip(p, q)))


def _sub(p, q):
    return tuple(x - y for x, y in zip(p, q))


def _dot(p, q):
    return sum(x * y for x, y in zip(p, q))


def segment_closest(a, b, c, d):
    """Return shortest distance and closest points of two finite 3D segments."""
    u, v, w = _sub(b, a), _sub(d, c), _sub(a, c)
    aa, bb, cc = _dot(u, u), _dot(u, v), _dot(v, v)
    dd, ee = _dot(u, w), _dot(v, w)

    def point_segment(p, x, direction, length2):
        if length2 < 1e-20:
            return x
        t = max(0.0, min(1.0, _dot(_sub(p, x), direction) / length2))
        return tuple(xi + t * vi for xi, vi in zip(x, direction))

    candidates = [(a, point_segment(a, c, v, cc)), (b, point_segment(b, c, v, cc)),
                  (point_segment(c, a, u, aa), c), (point_segment(d, a, u, aa), d)]
    denom = aa * cc - bb * bb
    if denom > 1e-20 * max(1.0, aa * cc):
        t, s = (bb * ee - cc * dd) / denom, (aa * ee - bb * dd) / denom
        if 0.0 <= t <= 1.0 and 0.0 <= s <= 1.0:
            p = tuple(x + t * y for x, y in zip(a, u))
            q = tuple(x + s * y for x, y in zip(c, v))
            candidates.append((p, q))
    p, q = min(candidates, key=lambda pair: _dist(pair[0], pair[1]))
    return _dist(p, q), p, q


def segment_distance(a, b, c, d):
    return segment_closest(a, b, c, d)[0]


def joint_clearance_ok(mine, other, mine_points, other_points, required):
    """Allow proximity at a connection, but check each pipe outside its joint zone."""
    _distance, p, q = segment_closest(mine[0], mine[1], other[0], other[1])
    margin = 2.0 * required
    if (_collinear_overlap(mine, other) > 1e-6 or
            not any(_dist(p, point) <= margin for point in mine_points) or
            not any(_dist(q, point) <= margin for point in other_points)):
        return False

    def trim(ends, points):
        a, b = ends
        length = _dist(a, b)
        trim_a = margin if any(_dist(a, p) < 1e-4 for p in points) else 0.0
        trim_b = margin if any(_dist(b, p) < 1e-4 for p in points) else 0.0
        if not (trim_a or trim_b):
            return ends
        if trim_a + trim_b >= length:
            return None
        u = tuple((y - x) / length for x, y in zip(a, b))
        return (tuple(x + trim_a * v for x, v in zip(a, u)),
                tuple(x - trim_b * v for x, v in zip(b, u)))

    m, o = trim(mine, mine_points), trim(other, other_points)
    return ((m is None or segment_distance(m[0], m[1], other[0], other[1]) >= required - 1e-6) and
            (o is None or segment_distance(mine[0], mine[1], o[0], o[1]) >= required - 1e-6))


def _unit(v):
    n = math.sqrt(_dot(v, v))
    return tuple(x / n for x in v) if n > 1e-12 else (0.0, 0.0, 0.0)


def matching_open_ends(fixtures, pipes, tol=1e-6):
    """Unambiguous same-size, opposing, coincident connectors; does not route or move anything."""
    candidates = {}
    for f in fixtures:
        found = []
        for p in pipes:
            if f["system"] != p["system"] or _dist(f["point"], p["point"]) > tol or \
                    abs(f["radius"] - p["radius"]) > tol or _dot(f["direction"], p["direction"]) > -0.999:
                continue
            if f.get("network") is not None and p.get("network") is not None and f["network"] != p["network"]:
                continue
            found.append(p["id"])
        candidates[f["id"]] = found
    counts = {}
    for matches in candidates.values():
        for pid in matches:
            counts[pid] = counts.get(pid, 0) + 1
    pairs = [(fid, matches[0]) for fid, matches in candidates.items()
             if len(matches) == 1 and counts[matches[0]] == 1]
    return sorted(pairs)


# ---------------------------------------------------------------------------
# The region inside the tie-in
# ---------------------------------------------------------------------------
def _ours(n, rids):
    return n.rid is not None and n.rid in rids


def _foreign(n, rids):
    return n.rid is not None and n.rid not in rids


def _untagged_inside(g, n, rids, fixtures):
    """An untagged piece belongs to the network when everything it joins is the row's: pieces tagged with the row's
    IDs, the row's fixtures, or (a fitting only) other untagged fittings and open ends - Revit's reducers, a cap, a
    splice between two of the row's pipes. Your pipe going on past the room joins something else: it stays."""
    joined = False
    for c in n.conns.values():
        for o, _oc in c.refs:
            m = g.node(o)
            if m is None:
                return False
            if m.kind == "fixture":
                if o not in fixtures:
                    return False
                joined = True
                continue
            if _ours(m, rids):
                joined = True
                continue
            if n.kind != "pipe" and m.rid is None and m.kind in ("fitting", "accessory"):
                continue
            return False
        if not c.refs and n.kind == "pipe":
            return False                               # an untagged pipe with an open end: yours, going somewhere
    return joined


def region(g, seeds, rids, fixtures=(), tie=None, sys=None):
    """(inside node ids, kept [(node id, why)]). seeds: node ids to start from (fixtures: through their connectors of
    `sys`, or all when sys is None). tie: (node id, connector id) not to be crossed. fixtures: the row's fixtures."""
    rids, fixtures = set(rids), set(fixtures)
    inside, kept, seen = set(), {}, set()
    todo = []
    for s in seeds:
        n = g.node(s)
        if n is None:
            continue
        if n.kind == "fixture":
            for cid, c in n.conns.items():
                if sys is None or c.sys == sys:
                    todo.extend(c.refs)
            continue
        if _foreign(n, rids):
            continue
        todo.append((s, None))
    while todo:
        nid, came = todo.pop()
        if nid in inside or (nid, came) in seen:
            continue
        seen.add((nid, came))
        n = g.node(nid)
        if n is None or n.kind == "fixture":
            continue
        if tie is not None and (nid, came) == tie:
            continue                                   # arriving through the tie-in from outside
        if _foreign(n, rids):
            kept[nid] = u"another room's"
            continue
        if n.rid is None:
            if n.kind not in ("pipe", "fitting", "accessory"):
                kept[nid] = u"not a pipe or fitting"
                continue
            if not _untagged_inside(g, n, rids, fixtures):
                kept[nid] = u"yours, joined to the network"
                continue
        inside.add(nid)
        kept.pop(nid, None)
        for cid, c in n.conns.items():
            if tie is not None and (nid, cid) == tie:
                continue                               # the room's network ends here
            for o, oc in c.refs:
                if o not in inside:
                    todo.append((o, oc))
    return inside, sorted(kept.items())


def exits(g, inside, fixtures=(), skip_pts=()):
    """Where the region leaves: [(node id, connector id, 'open' / 'joins')] - open connectors, and connectors joined
    to something outside it (not a fixture of the row). skip_pts: points that are no exit (the drain / vent
    boundaries at the sanitary tees)."""
    fixtures = set(fixtures)
    out = []
    for nid in inside:
        n = g.node(nid)
        for cid, c in n.conns.items():
            if any(_dist(c.pt, p) < TOL for p in skip_pts):
                continue
            if not c.refs:
                out.append((nid, cid, "open"))
                continue
            if any(o not in inside and o not in fixtures and g.node(o) is not None and
                   g.node(o).kind in ("pipe", "fitting", "accessory") for o, _oc in c.refs):
                out.append((nid, cid, "joins"))     # a fixture is never where the network goes on
    return out


LEAVES = {"san": ("dwv_outlet", "dwv_main"), "vent": ("dwv_vent_riser", "dwv_vent_header"),
          "cw": ("_main",), "hw": ("_main",)}       # the roles of the line a network leaves the room by


def pick_tie(g, ex, sys, dia=None, fixtures=()):
    """The tie-in among the exits: where the system leaves the room as one line. A joint to a pipe outside comes
    before an open end; then the drain's lowest end, the vent's highest, the water main's largest (dia: {node id:
    diameter in}), then the one farthest from the room's fixtures (the feed end runs out past the first tap)."""
    if not ex:
        return None
    dia = dia or {}
    fpts = [c.pt for f in fixtures if g.node(f) is not None for c in g.node(f).conns.values()]

    def far(c):
        return -min([math.hypot(c.pt[0] - p[0], c.pt[1] - p[1]) for p in fpts] or [0.0])

    lines = LEAVES.get(sys, ())

    def score(e):
        nid, cid, how = e
        c = g.node(nid).conns[cid]
        z = c.pt[2]
        role = g.node(nid).role or ""
        first = (0 if how == "joins" else 2) + (0 if any(k in role for k in lines) else 1)
        d = -round(dia.get(nid, 0.0), 2)
        if sys == "san":
            return (first, round(z, 3), d, far(c))
        if sys == "vent":
            return (first, -round(z, 3), d, far(c))
        return (first, d, round(z, 3), far(c))
    return min(ex, key=score)[:2]


def find_tie(g, inside, pt, tol=TOL):
    """(node id, connector id) of the region's connector at the stored tie-in point (within tol), or None."""
    best = None
    for nid in inside:
        for cid, c in g.node(nid).conns.items():
            d = _dist(c.pt, pt)
            if d < tol and (best is None or d < best[0]):
                best = (d, (nid, cid))
    return best[1] if best else None


def pipe_through(g, ids, pt):
    """A pipe among ids whose line passes through pt between its ends (not at an end): the tie-in moved inside a pipe
    you lengthened. Its id or None."""
    for nid in ids:
        n = g.node(nid)
        if n is None or n.kind != "pipe" or n.ends is None:
            continue
        a, b = n.ends
        ab = _sub(b, a)
        L = math.sqrt(_dot(ab, ab))
        if L < 1e-9:
            continue
        t = _dot(_sub(pt, a), ab) / (L * L)
        if TOL / L < t < 1.0 - TOL / L:
            q = tuple(x + t * y for x, y in zip(a, ab))
            if _dist(q, pt) < TOL:
                return nid
    return None


# ---------------------------------------------------------------------------
# Clean result
# ---------------------------------------------------------------------------
def components(g, ids):
    """Connected groups among ids (joined through their own connectors)."""
    ids = set(ids)
    left, out = set(ids), []
    while left:
        s = left.pop()
        grp, todo = {s}, [s]
        while todo:
            n = g.node(todo.pop())
            for c in n.conns.values():
                for o, _oc in c.refs:
                    if o in left:
                        left.discard(o)
                        grp.add(o)
                        todo.append(o)
        out.append(grp)
    return out


def _collinear_overlap(p, q):
    """Length (feet) two straight pipes overlap when they lie on one line; 0 otherwise."""
    a, b = p
    c, d = q
    u = _unit(_sub(b, a))
    v = _unit(_sub(d, c))
    if abs(abs(_dot(u, v)) - 1.0) > 1e-4:
        return 0.0
    w = _sub(c, a)
    off = _sub(w, tuple(x * _dot(w, u) for x in u))
    if math.sqrt(_dot(off, off)) > TOL:
        return 0.0
    t0, t1 = 0.0, _dot(_sub(b, a), u)
    s0, s1 = sorted((_dot(_sub(c, a), u), _dot(_sub(d, a), u)))
    return max(0.0, min(t1, s1) - max(t0, s0))


def clean(g, inside, tie=None, skip_pts=(), fixtures=(), ours=()):
    """Counts and what they are about, of one system's region as it stands:
       open_ends   connectors left open (not the tie-in, not a drain / vent boundary)
       fittings    fittings with a connector open
       zero        pipes shorter than 1/8"
       overlaps    pairs of pipes lying over each other
       unjoined    two ends at one point, not connected
       networks    connected groups (1 when clean)
       orphans     pieces tagged with the row that are in no network (ours: all such pieces; set by the caller)
       reaches     whether the tie-in is in the one network and every fixture of the row reaches it"""
    fixtures = set(fixtures)
    res = {"open_ends": [], "fittings": [], "zero": [], "overlaps": [], "unjoined": [], "networks": 0,
           "orphans": [], "reaches": True}
    opens = []
    for nid in inside:
        n = g.node(nid)
        for cid, c in n.conns.items():
            if c.refs or (tie is not None and (nid, cid) == tie) or any(_dist(c.pt, p) < TOL for p in skip_pts):
                continue
            opens.append((nid, cid, c.pt))
            if n.kind == "fitting":
                if nid not in res["fittings"]:
                    res["fittings"].append(nid)
            else:
                res["open_ends"].append((nid, cid))
        if n.kind == "pipe" and n.ends is not None and n.length < MIN_LEN:
            res["zero"].append(nid)
    for i in range(len(opens)):
        for j in range(i + 1, len(opens)):
            if opens[i][0] != opens[j][0] and _dist(opens[i][2], opens[j][2]) < TOL:
                res["unjoined"].append((opens[i][0], opens[j][0]))
    pipes = [g.node(n) for n in inside if g.node(n).kind == "pipe" and g.node(n).ends is not None]
    for i in range(len(pipes)):
        for j in range(i + 1, len(pipes)):
            if _collinear_overlap(pipes[i].ends, pipes[j].ends) > 0.1 / 12.0:
                res["overlaps"].append((pipes[i].id, pipes[j].id))
    comps = components(g, inside)
    res["networks"] = len(comps)
    if tie is not None and comps:
        home = [c for c in comps if tie[0] in c]
        reach = set()
        for c in home:
            for nid in c:
                for cc in g.node(nid).conns.values():
                    reach |= set(o for o, _oc in cc.refs if o in fixtures)
        res["reaches"] = bool(home) and len(comps) == 1
        res["unreached"] = sorted(f for f in fixtures if f not in reach)
    res["orphans"] = sorted(set(ours) - set().union(*comps)) if comps else sorted(ours)
    return res


def is_clean(res):
    return not (res["open_ends"] or res["fittings"] or res["zero"] or res["overlaps"] or res["unjoined"] or
                res["orphans"] or res.get("no_system") or res.get("unreached")) and res["networks"] <= 1 and res["reaches"]


def summary(res, label):
    """One line: 'SAN: clean (1 network, 42 pieces)' or what is wrong."""
    bad = []
    for k, what in (("open_ends", u"open end(s)"), ("fittings", u"fitting(s) with an open connector"),
                    ("zero", u"zero-length pipe(s)"), ("overlaps", u"overlapping pipe pair(s)"),
                    ("unjoined", u"unjoined end pair(s)"), ("orphans", u"loose piece(s)"),
                    ("no_system", u"fixture connector(s) joined but in no system")):
        if res.get(k):
            bad.append(u"{0} {1}".format(len(res[k]), what))
    if res["networks"] > 1:
        bad.append(u"{0} separate networks".format(res["networks"]))
    if res.get("unreached"):
        bad.append(u"{0} fixture(s) not reaching the tie-in".format(len(res["unreached"])))
    elif not res["reaches"]:
        bad.append(u"network does not reach the tie-in")
    return u"{0}: {1}".format(label, u"clean" if not bad else u", ".join(bad))


# ---------------------------------------------------------------------------
# System names
# ---------------------------------------------------------------------------
MAX_NAME = 60


def level_short(name):
    """'Level 1' -> 'L1', 'Level 02' -> 'L02', 'L1' -> 'L1', 'First Floor' -> 'FIRST FLOOR' (upper case)."""
    n = (name or u"").strip()
    low = n.lower()
    for word in (u"level ", u"lvl ", u"level"):
        if low.startswith(word) and n[len(word):].strip():
            return u"L" + n[len(word):].strip().upper()
    return n.upper()


def system_name(abbr, rooms, limit=MAX_NAME):
    """'<ABBR> <level>-<number(s)> <name>', upper case, within `limit` characters. rooms: [(level, number, name)].
    One room: 'SAN L1-104 MEN'S RESTROOM'. Several: 'SAN L1-104/105 RESTROOMS' (their name when they share one);
    too long: 'SAN L1-104 TO 106 RESTROOMS'; then the room name is cut."""
    abbr = (abbr or u"").strip().upper()
    rooms = [(l or u"", (num or u"").strip(), (nm or u"").strip()) for l, num, nm in rooms] or [(u"", u"", u"")]
    lvl = rooms[0][0]
    nums = [r[1] for r in rooms if r[1]]
    names = sorted(set(r[2].upper() for r in rooms if r[2]))
    if len(rooms) == 1:
        nm = names[0] if names else u""
    else:
        nm = names[0] if len(names) == 1 else u"RESTROOMS"
    def head(numtxt):
        lv = lvl + (u"-" if lvl and numtxt else u"")
        return u" ".join(x for x in (abbr, (lv + numtxt).strip()) if x)
    numtxt = u"/".join(nums)
    h = head(numtxt)
    if len(h) + 1 + len(nm) > limit and len(nums) > 2:
        h = head(u"{0} TO {1}".format(nums[0], nums[-1]))
    full = (h + u" " + nm).strip() if nm else h
    if len(full) > limit:
        full = full[:limit].rstrip()
    return full.upper()


def unique(name, taken):
    """name, or 'name (2)', 'name (3)'... not in taken."""
    if name not in taken:
        return name
    k = 2
    while u"{0} ({1})".format(name, k) in taken:
        k += 1
    return u"{0} ({1})".format(name, k)
