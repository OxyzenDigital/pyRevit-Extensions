# -*- coding: utf-8 -*-
"""MEP networks of the kitchen: where every pipe and duct runs, its size, what it connects to. Pure Python
(inches, room frame u / v / z), so the same plan is checked here and built in Revit by mepbuild.py.

A network is a graph: nodes are points, edges are straight pipe / duct runs with a size. A node with one edge
ends at a connector (a fixture's or a device's) or is an open end (to the sewer, a vent through the roof, an
indirect waste line over its receptor, a cleanout to be capped). Two edges at a node make an elbow (or, in line,
a transition where the size changes); three a tee.

Systems
    grease    grease waste below the slab: floor sinks (each with a P-trap) and the mop sink on a 4" combination
              waste and vent pipe (IPC 912) to the gravity grease interceptor outside, then to the sewer
    san       hand sinks: trap arm into the wall, sanitary tee (vent up, waste down), 2" below the slab to a 3"
              drain that joins the interceptor's outlet line outside (non-grease waste bypasses the GGI)
    indirect  3-comp bowls (each on its own), dump / prep sink, ice bin: down to 2x pipe dia above the floor
              sink rim (IPC 802.3.1); water heater relief and condensate to the mop sink
    vent      CWV dry vents at the upstream ends, hand sink vents, a header above the ceiling, one VTR
    cw / hw   from the water service and the tankless heater above the mop sink: mains above the ceiling
              around the room, drops in the walls to every fixture
    gas       from the meter: main above the ceiling (or below the slab), riser in the wall with a sediment trap, manifold behind
              the cook line, the water heater (IFGC 402.4 sizing, 408.4 sediment traps)
    exhaust   hood collar straight up to the upblast fan (grease duct, no traps, IMC 506.3)
    mua       makeup air unit to the hood's front-face supply plenum (or ceiling diffusers)
    cool_sup / cool_ret   kitchen rooftop unit supply to the diffusers, return from the grilles
"""

import math

from commkitchen import catalog as C
from commkitchen import famspecs as FS
from commkitchen import fittings as FT
from commkitchen import layout as LY
from commkitchen import sprites as S

PIPE, DUCT = "pipe", "duct"
SLOPE = 0.25 / 12.0          # 1/4" per ft (IPC 704.1; the CWV pipe 1/2" per ft max)
# layers above the ceiling (centrelines, for a 72" plenum; scaled down in a lower one): ducts low, pipes high
DUCT_Z = {"cool_sup": 9.0, "cool_ret": 27.0, "mua": 47.0}
PIPE_Z = {"vent": 60.0, "cw": 63.0, "hw": 66.0, "gas": 69.0}
PLENUM = 72.0
SIDE_IN = 18.0               # a vertical drop enters a sloped drain from the side, this far off it (a tee takes a
                             # branch square to the run only: a drop straight into the top of a sloped pipe is not)
RING = {"cw": 4.0, "hw": 8.0, "gas": 12.0, "vent": 16.0}          # main offset from the wall faces
TOL = 0.05
SQ2 = math.sqrt(2.0)


class Net(object):
    def __init__(self, key, system, kind, label):
        self.key, self.system, self.kind, self.label = key, system, kind, label
        self.pts = []
        self.edges = []             # [a, b, dia, role]
        self.attach = {}            # node -> [("port", inst_index, conn_index) | ("dev", dev_index, conn_index)]
        self.ends = {}              # node -> "open" | "cap" | "air gap"  (+ label)
        self.labels = {}

    def node(self, p):
        x, y, z = p
        i = 0
        for q in self.pts:
            if -TOL < x - q[0] < TOL and -TOL < y - q[1] < TOL and -TOL < z - q[2] < TOL:
                return i
            i += 1
        self.pts.append((float(x), float(y), float(z)))
        return i

    def path(self, pts, dia, role=""):
        idx = [self.node(p) for p in pts]
        for a, b in zip(idx, idx[1:]):
            if a != b:
                self.edges.append([a, b, float(dia), role])
        return idx

    def attach_to(self, p, ref):
        n = self.node(p)
        self.attach.setdefault(n, []).append(ref)
        return n

    def end(self, p, kind, label=u""):
        n = self.node(p)
        self.ends[n] = kind
        if label:
            self.labels[n] = label
        return n

    def length(self):
        return sum([_dist(self.pts[a], self.pts[b]) for a, b, _d, _r in self.edges])

class Device(object):
    """A family the network runs through (P-trap). origin / facing as sprites.base_of gives them."""

    def __init__(self, family, base, ports, label=u""):
        self.family, self.base, self.ports, self.label = family, base, ports, label


class MepPlan(object):
    def __init__(self):
        self.nets = []
        self.devices = []
        self.moves = {}             # inst index -> z offset (grease interceptor depth)
        self.notes = []
        self.slots = {}             # wall -> [(along, radius)] of vertical pipes in the wall
        self.fixed = {}             # (inst index, system) -> along of its riser, reserved first
        self.jogs = {}              # wall -> [(a0, a1, z, radius)] riser jogs in the wall
        self.bands = {}             # wall -> [(a0, a1)] kept free of risers (the gas manifold behind the line)
        self.data = {}              # numbers the rules check

    def net(self, key):
        for n in self.nets:
            if n.key == key:
                return n
        return None


def _dist(p, q):
    x, y = p[0] - q[0], p[1] - q[1]
    z = p[2] - q[2] if len(p) > 2 and len(q) > 2 else 0.0          # (u, v): in plan
    return math.sqrt(x * x + y * y + z * z)


# ---------------------------------------------------------------------------
# Ports: every connector of every placed family, in room coordinates
# ---------------------------------------------------------------------------
def inst_ports(sc, cfg, specs=None, t_wall=6.0, roof=None):
    """{inst index: [(system, dia, (u, v, z), (du, dv, dz), conn index)]}"""
    specs = specs or FS.cached_specs()
    out = {}
    for k, it in enumerate(sc.insts):
        sp = specs.get(it.family)
        if sp is None:
            continue
        real = getattr(it, "ports", None)            # read from the model: where its connectors really are
        base = S.base_of(it, sc.W, sc.D, cfg.ceiling_h, roof, t_wall)
        lst = []
        for ci, (system, dia, pos, nrm) in enumerate(FS.spec_ports(sp)):
            lst.append(_on_grid((system, dia, S.local_to_room(base, pos[0], pos[1], pos[2]), S.local_dir(base, nrm), ci)))
        if real and not getattr(it, "changed", False) and it.eq.mount != C.BURIED:
            out[k] = _as_planned([_on_grid(p) for p in real], lst)
            continue
        out[k] = lst
    return out


def _as_planned(real, planned):
    """The connectors read from the model in the family's own order (Revit lists them in no fixed order: a water
    heater's relief and condensate would swap): each planned one takes the nearest real one of its system."""
    left, out = list(real), []
    for q in planned:
        same = [p for p in left if p[0] == q[0]]
        if same:
            p = min(same, key=lambda p: _dist3(p[2], q[2]))
            out.append(p)
            left.remove(p)
    return out + left


def _on_grid(p):
    """A port with its point and direction on the grid: planned and read back from Revit, the same numbers."""
    return (p[0], p[1], tuple(S.snap(x) for x in p[2]), tuple(S.snap(x) for x in p[3])) + tuple(p[4:])


def _wall_xy(wall, u, v, W, D):
    """Room (u, v) -> (along, depth from the face of `wall`)."""
    return S.wall_xy(wall, u, v, W, D)


def _wp(wall, a, y, W, D):
    return S.wall_point(wall, a, y, W, D)


# ---------------------------------------------------------------------------
# Ring mains above the ceiling (water, gas, vent)
# ---------------------------------------------------------------------------
class Ring(object):
    """A line inside the wall faces all round the room (offset per wall), walked from the back-left corner along the hood
    wall. s = distance along it."""

    def __init__(self, W, D, offs, ws=S.WALLS):
        self.W, self.D, self.ws, self.offs = W, D, ws, offs
        n = len(ws)
        self.at = [S.wall_point(w, 0.0, offs[w], W, D)[1 if S.horiz(w) else 0] for w in ws]      # each run's v or u
        self.pts = []                                  # the corner before each wall's run
        for k in range(n):
            a, b = (k - 1) % n, k
            self.pts.append((self.at[a], self.at[b]) if S.horiz(ws[b]) else (self.at[b], self.at[a]))
        self.start, s = [], 0.0
        for k in range(n):
            self.start.append(s)
            p, q = self.pts[k], self.pts[(k + 1) % n]
            s += abs(p[0] - q[0]) + abs(p[1] - q[1])
        self.P = s

    def off(self, wall):
        return self.offs[wall]

    def _run(self, wall):
        """(index, along at its start, along at its end) of the wall's run."""
        k = list(self.ws).index(wall)
        i = 0 if S.horiz(wall) else 1
        return k, self.pts[k][i], self.pts[(k + 1) % len(self.ws)][i]

    def s_of(self, wall, a):
        k, a0, a1 = self._run(wall)
        return self.start[k] + abs(min(max(a, min(a0, a1)), max(a0, a1)) - a0)

    def line_pt(self, wall, a):
        """The ring's line along `wall` at `along` a (may lie past a corner)."""
        k = list(self.ws).index(wall)
        return (a, self.at[k]) if S.horiz(wall) else (self.at[k], a)

    def wall_at(self, s):
        s %= self.P
        for k in range(len(self.ws) - 1, -1, -1):
            if s > self.start[k] + 1e-6 or k == 0:
                return self.ws[k]

    def pt(self, s):
        s %= self.P
        wall = self.wall_at(s)
        k, a0, a1 = self._run(wall)
        x = s - self.start[k]
        return self.line_pt(wall, a0 + (x if a1 >= a0 else -x))

    def corners(self):
        return list(self.start)

    def tree(self, s0, targets):
        """Paths from s0 to every target s along the shorter way: [(direction, [s values])]."""
        cw, ccw = [], []
        for t in targets:
            d = (t - s0) % self.P
            if d <= self.P - d:
                cw.append(d)
            else:
                ccw.append(self.P - d)
        out = []
        for sign, ds in ((1, cw), (-1, ccw)):
            if not ds or max(ds) < 1e-6:
                continue
            ext = max(ds)
            stops = set([0.0] + ds)
            for c in self.corners():
                d = ((c - s0) * sign) % self.P
                if 1e-6 < d < ext - 1e-6:
                    stops.add(d)
            out.append((sign, sorted(stops)))
        return out


def ring_offsets(sc, key, obstacles, t_wall=6.0):
    """Per-wall offset of a ring main: RING[key] from the wall face, pushed into the room past vertical
    obstacles (the grease duct) that stand within its band, keeping the rings' order."""
    base = RING[key] + sc._tweak.get("ring_" + key, 0)
    out = {}
    for wall in LY.walls(sc.cfg, sc.W, sc.D):
        o = base
        for (u, v, r) in obstacles:
            a, y = _wall_xy(wall, u, v, sc.W, sc.D)
            lo, hi = S.span(wall, sc.W, sc.D)
            if lo <= a <= hi and 0.0 < y and y - r < RING["vent"] + 6.0:
                o = max(o, y + r + 3.0 + (base - RING["cw"]))
        out[wall] = o
    return out


def ring_offsets_for(sc, sys_key, obstacles, items, main_dia):
    """ring_offsets, then: a riser just past (or just short of) a corner of the ring would get a link from the
    corner too short for two fittings, so the ring's run along the side wall moves to meet it or out of its way
    (each layer sits at its own height). items: [(wall, along, dia)]."""
    W, D = sc.W, sc.D
    offs = ring_offsets(sc, sys_key, obstacles)
    ws = LY.walls(sc.cfg, W, D)
    for wall, a, dia in items:
        need = max(fit_len(main_dia) + fit_len(dia) + 1.0, FT.link(sys_key, main_dia, dia) + 0.5)
        lo, hi = S.span(wall, W, D)
        lo_w, hi_w = LY.corner_walls(ws, wall)
        for side, o, end in ((lo_w, lo + offs[lo_w] - a, lo), (hi_w, a - (hi - offs[hi_w]), hi)):
            p = S.wall_xy(side, *(S.wall_point(wall, (lo + hi) / 2.0, 0.0, W, D) + (W, D)))[1]
            if p < 0.0:
                continue                            # round the inside corner of an L the run goes on past it
            if TOL < o < need:
                offs[side] += need - o              # past the corner: the run moves out of its way
            elif -need < o < -TOL:
                offs[side] += -o                    # just short of it: the run meets it at the corner
    return offs


def ring_net(net, sc, sys_key, z, source_pts, source_wall, source_a, drops, main_dia, obstacles=(), slots=None):
    """Main around the ring from the source to each drop; drops: [(wall, a, path, dia[, role])], each path starting
    in the wall plane at height z and going to the consumer. The ring point is joined square to the drop: past a
    corner, the ring line runs on to it."""
    W, D = sc.W, sc.D
    rg = Ring(W, D, ring_offsets_for(sc, sys_key, obstacles, [(source_wall, source_a, main_dia)] +
                                     [(d[0], d[1], d[3]) for d in drops], main_dia), LY.walls(sc.cfg, W, D))

    def link(wall, a, start):
        s = rg.s_of(wall, a)
        lu, lv = rg.line_pt(wall, a)
        ru, rv = rg.pt(s)
        pts = [(ru, rv, z)]
        if abs(lu - ru) > TOL or abs(lv - rv) > TOL:
            pts.append((lu, lv, z))
        if _dist(pts[-1], start) > TOL:
            pts.append(start)
        return s, pts
    s0, lead = link(source_wall, source_a, source_pts[-1])
    gap = max([2.0 * fit_len(main_dia)] + [FT.link(sys_key, main_dia, d[3]) + 0.5 for d in drops])
    links = _spread_links(rg, s0, [link(d[0], d[1], d[2][0]) for d in drops], z, gap,
                          drops, slots)
    roles = [d[4] if len(d) > 4 else "branch" for d in drops]
    chain = _chain_legs([lead] + [pts for _s, pts in links], [(main_dia, "main")] + [(d[3], r) for d, r in zip(drops, roles)])
    if chain[0] is None:
        net.path(source_pts + list(reversed(lead)), main_dia, "main")
    else:
        net.path(source_pts + list(reversed(lead[1:])) + [chain[0][0]], chain[0][1], "main")
    for sign, stops in rg.tree(s0, [s for s, _p in links]):
        pts = [rg.pt(s0 + sign * d) for d in stops]
        net.path([(p[0], p[1], z) for p in pts], main_dia, "main")
    for d, (s, pts), role, c in zip(drops, links, roles, chain[1:]):
        if c is None or (_dist(c[0], pts[0]) < TOL and c[1] == d[3] and c[2] == role):
            net.path(pts + d[2][1:], d[3], role)
        else:
            net.path([c[0], pts[1]], c[1], c[2])
            net.path(pts[1:] + d[2][1:], d[3], role)
    return rg


def _chain_legs(legs, kinds):
    """legs: [ring point, its line point, ...] of the source and each riser; kinds: (size, role). Two leaving one ring
    point the same way (risers past the same corner, or the source and a riser) would lie over each other: the farther
    one tees off the nearer one's line point. Per leg: (where its piece to its line point starts, that piece's size
    - it carries the legs beyond too -, its role), or None for a leg with no such piece."""
    line = [len(p) > 1 and _dist(p[0], p[1]) > TOL for p in legs]

    def on(j, i):                                   # leg j's line point on leg i's piece, nearer the ring
        if j == i or not line[i] or not line[j] or _dist(legs[j][0], legs[i][0]) > TOL:
            return False
        r = legs[i][0]
        return _dist(r, legs[j][1]) < _dist(r, legs[i][1]) - TOL and _seg_dist(legs[j][1], legs[j][1], r, legs[i][1]) < TOL
    out = []
    for i, leg in enumerate(legs):
        if not line[i]:
            out.append(None)
            continue
        near = [j for j in range(len(legs)) if on(j, i)]
        frm = legs[max(near, key=lambda j: _dist(leg[0], legs[j][1]))][1] if near else leg[0]
        beyond = [j for j in range(len(legs)) if on(i, j)]
        out.append((frm, max([kinds[i][0]] + [kinds[j][0] for j in beyond]),
                    "main" if i == 0 or 0 in beyond else kinds[i][1]))
    return out


def _spread_links(rg, s0, links, z, gap, drops=(), slots=None):
    """Junctions on the ring at least `gap` apart and off the corners: a crowded one moves along the ring and
    its link turns square to reach the drop."""
    used = [s0] + list(rg.corners())
    out = []
    for n_l, (s, pts) in enumerate(links):
        start = pts[-1]
        corner = [c for c in rg.corners() if min(abs(s - c), rg.P - abs(s - c)) < 1e-6]
        if corner and corner[0] in used:
            # a drop past (or at) the corner: the ring runs straight on to it (a tee at the corner)
            used.remove(corner[0])
        ok = all(min(abs(s - u), rg.P - abs(s - u)) >= gap for u in used)
        if ok:
            used.append(s)
            out.append((s, pts))
            continue
        best = None
        wall, a = (drops[n_l][0], drops[n_l][1]) if n_l < len(drops) else (None, None)
        for k in range(1, 40):
            for sg in (1, -1):
                c = (s + sg * k * gap / 2.0) % rg.P
                if not all(min(abs(c - u), rg.P - abs(c - u)) >= gap for u in used):
                    continue
                if wall is not None and slots is not None:
                    ac = _wall_xy(wall, rg.pt(c)[0], rg.pt(c)[1], rg.W, rg.D)[0]
                    if 0.0 < abs(ac - a) < gap:
                        continue                   # the jog in the wall too short for its elbows
                    lo, hi = min(a, ac) - 2.0, max(a, ac) + 2.0
                    if any(lo < b < hi and abs(b - a) > 0.5 for b, _r, _z in slots.get(wall, [])):
                        continue                   # the jog would cross another riser in the wall
                best = c
                break
            if best is not None:
                break
        if best is None:
            used.append(s)
            out.append((s, pts))
            continue
        ru, rv = rg.pt(best)
        horiz = abs(rg.pt(best + 0.5)[1] - rv) < 1e-6        # the ring runs along u here
        mid = (ru, start[1], z) if horiz else (start[0], rv, z)
        p2 = [(ru, rv, z)]
        if _dist(mid, p2[0]) > TOL and _dist(mid, start) > TOL:
            p2.append(mid)
        p2.append(start)
        used.append(best)
        out.append((best, p2))
    return out


def slot(mp, wall, a, r, fixed=False, zlo=-1e9, jog_z=None):
    """Reserve a vertical pipe's place in a wall: `a`, or the nearest place clear of the pipes already there and of
    the bands kept free. The pipe runs from zlo up; when it moves, a jog in the wall at jog_z joins it back to `a`,
    which must not cross another riser."""
    got = mp.slots.setdefault(wall, [])
    bands = mp.bands.get(wall, [])
    a0 = a
    if not fixed:
        steps = [0.0]
        sg = -1.0 if mp.tweak.get("slot") or mp.tweak.get("mop") == 3 else 1.0
        for k in [2.0 * i for i in range(1, 31)] + [0.5 * i for i in range(3, 60)]:     # last: the narrow gaps between
            steps += [sg * k, -sg * k]
        for d in steps:
            if 0.0 < abs(d) < max(3.0 * r, 2.0 * fit_len(2.0 * r - 0.5) + 0.5):
                continue                           # a jog too short for its two elbows
            c = a0 + d
            lo, hi = min(a0, c), max(a0, c)
            ok = True
            for b, rb, zb in got:
                if abs(c - b) < r + rb + 2.0:
                    ok = False
                elif d and jog_z is not None and lo - r - rb - 1.0 < b < hi + r + rb + 1.0 and jog_z > zb - r - rb:
                    ok = False
                if not ok:
                    break
            if ok and any(b0 - r - 1.0 < c < b1 + r + 1.0 for b0, b1 in bands):
                ok = False
            if ok:
                for j0, j1, jz, jr in mp.jogs.get(wall, []):     # another riser's jog crossing this one
                    if j0 - r - jr - 1.0 < c < j1 + r + jr + 1.0 and zlo < jz + r + jr:
                        ok = False
                        break
            if ok:
                a = c
                break
        else:
            mp.notes.append(u"No clear place in the {0} wall for a riser at {1:.0f}\"".format(wall, a0))
    got.append((a, r, zlo))
    if jog_z is not None and abs(a - a0) > TOL:
        mp.jogs.setdefault(wall, []).append((min(a, a0), max(a, a0), jog_z, r))
    return a


def slot_drop(mp, wall, port, z_top, sc, t_wall, under=4.0, fixed=False, key=None, below=0.0):
    """wall_drop with the riser at a free place in the wall (or the place reserved for `key`); `below`: the riser
    runs on that far under its turn (a drip leg)."""
    a, _y = _wall_xy(wall, port[2][0], port[2][1], sc.W, sc.D)
    if key in mp.fixed:
        a2 = mp.fixed[key]
    else:
        jz = port[2][2] - (under if port[3][2] < -0.7 else 0.0)
        a2 = slot(mp, wall, a, port[1] / 2.0 + 0.25, fixed, zlo=jz - below, jog_z=jz)
    return wall_drop(wall, port, z_top, sc.W, sc.D, t_wall, under, a2 - a)


def wall_drop(wall, port, z_top, W, D, t_wall, under=4.0, shift=0.0):
    """From the wall plane at z_top down to a fixture port: in the wall, then out to the port. A port facing down
    (water heater) is reached from `under` inches below it. shift: move the riser along the wall (two risers at one
    spot)."""
    pu, pv, pz = port[2]
    du, dv, dz = port[3]
    a, _y = _wall_xy(wall, pu, pv, W, D)
    wu, wv = _wp(wall, a, -t_wall / 2.0, W, D)
    su, sv = _wp(wall, a + shift, -t_wall / 2.0, W, D)
    if dz < -0.7:                                  # connector faces down: come up into it
        zz = pz - under
        pts = [(su, sv, z_top), (su, sv, zz)]
        if shift:
            pts.append((wu, wv, zz))
        return pts + [(pu, pv, zz), (pu, pv, pz)]
    pts = [(su, sv, z_top), (su, sv, pz)]
    if shift:
        pts.append((wu, wv, pz))
    return pts + [(pu, pv, pz)]


# ---------------------------------------------------------------------------
# Plan
# ---------------------------------------------------------------------------
def level(mp, key):
    """z of a layer above the ceiling."""
    z = DUCT_Z.get(key, PIPE_Z.get(key))
    return mp.ceiling + z * mp.scale


MAX_TRIES = 60               # tries one choice at a time; then COMBOS and AGAIN. A count, not a clock: the same routes
                             # on every computer, however busy


GAS_FLOOR_Z = -7.5           # gas main below the slab, sleeved and vented (IFGC 404.8, 404.11), above the drains


def gas_floor(cfg):
    return getattr(cfg, "gas_route", "ceiling") == "floor"


def plan(sc, cfg, t_wall=6.0, specs=None):
    """The networks. The first routing is usually clean; when pipes clash or a piece is too short for its fittings,
    other lines for the drains, risers, mains and services are tried one choice at a time, keeping what helps."""
    tw = dict(getattr(sc, "routes", None) or {})     # the choices the room was built with: Update starts from them
    stop = getattr(cfg, "_stop", None)               # the window: a newer change came in

    def late(n=0):
        """A newer change came in (the window). Never the clock: the same kitchen on every computer, however busy."""
        return stop is not None and stop()
    best = _plan_once(sc, cfg, t_wall, specs, tw)
    tries = 0
    bad = problems(best, kinds=(DUCT,))
    for key in ("rtu", "mua_unit"):                  # ducts that cross: the unit stands elsewhere on the roof
        unit = sc.get(key)
        if not bad or unit is None or unit.source != "plan":
            continue
        home = (unit.centre(), len(bad))
        keep = home[0]
        for at in getattr(unit, "alts", []):
            if late():
                break
            _stand(unit, at, sc)
            tries += 1
            b2 = problems(_plan_once(sc, cfg, t_wall, specs, tw, pipes=False), kinds=(DUCT,))
            if len(b2) < len(bad):
                bad, keep = b2, at
            if not bad:
                break
        _stand(unit, keep, sc)
    if tries:
        best = _plan_once(sc, cfg, t_wall, specs, tw)
    first = best
    best, bad, tw, tries = _search(sc, cfg, t_wall, specs, best, tw, late)
    were = getattr(sc, "ends_were", None)
    if were and not getattr(sc, "routes", None):     # a kitchen built before the choices were stored: its connections stay
        best, bad, tw, k = _keep_ends(sc, cfg, t_wall, specs, best, bad, tw, were, late)
        tries += k
        moved = [KEEP_NAME[key] for key, _ks in KEEP if moved_ends(best, were, key)]
    if tries:                                        # the winner again, with the ducts found above
        air = first
        best = _plan_once(sc, cfg, t_wall, specs, tw, ducts=False)
        best.nets += [n for n in air.nets if n.kind == DUCT]
        if "exhaust_len" in air.data:
            best.data["exhaust_len"] = air.data["exhaust_len"]
    best.data["tries"] = tries
    best.t_wall = t_wall
    if were and not getattr(sc, "routes", None) and moved:
        best.notes.append(u"Update: the {0} connection to the building moves; where it was built the piping would clash. "
                          u"Connect it where the plan shows.".format(u", ".join(moved)))
    left = problems(best, kinds=(DUCT,))             # what the checks find, in the same words
    if left:
        best.notes.append(u"Ducts: {0} item(s) to check - {1}".format(len(left), left[0]))
    return best


def _search(sc, cfg, t_wall, specs, best, tw, late):
    """(plan, its problems, its choices, tries): `best`, or one with fewer pipe problems."""
    bad = pipe_problems(best)
    best, bad, tw, tries = _one_at_a_time(sc, cfg, t_wall, specs, best, bad, tw, 0, MAX_TRIES, late)
    real = u" ".join(problems(best, kinds=(PIPE,))) if bad else u""
    if u"grease" in real or u"san " in real:
        # one choice at a time did not clear the drains: a few changed together, spread over the ways they can go
        # (always all of them: a slow computer gets the same kitchen)
        n = len(bad)
        for combo in drain_combos()[:COMBOS]:
            if not bad or late():
                break
            t2 = dict(tw)
            t2.update(combo)
            t2["cross"] = 1                         # a branch crossed over the spine off another's drop line
            tries += 1
            mp = _plan_once(sc, cfg, t_wall, specs, t2, ducts=False)
            b2 = pipe_problems(mp, len(bad))
            if len(b2) < len(bad):
                best, bad, tw = mp, b2, t2
        if bad and len(bad) < n:                     # what is left of other kinds, one choice at a time again
            best, bad, tw, tries = _one_at_a_time(sc, cfg, t_wall, specs, best, bad, tw, tries, tries + AGAIN,
                                                  lambda n_: late())
    return best, bad, tw, tries


COMBOS = 24
AGAIN = 24
KEEP = (("cw", ("cw_src", "ring_cw")), ("gas", ("gas_src", "ring_gas")), ("grease", ("exit", "gi", "spine", "san")),
        ("vent", ("vtr", "ring_vent", "exit", "spine")))      # a building connection, the choices that move it


KEEP_NAME = {"cw": u"cold water", "gas": u"gas", "grease": u"building sewer", "vent": u"vent"}


def moved_ends(mp, were, key):
    """Is an open end of net `key` (a building connection) away from every open end of its system as built?"""
    from commkitchen import mepcheck as MC
    cls = MC.SYSTEMS.get(key)
    there = [p for c, p in were if c == cls]
    if not there:
        return False                                 # nothing built to keep
    for n in mp.nets:
        if n.key != key:
            continue
        for node, how in n.ends.items():
            if how == "open" and min([_dist3(n.pts[node], p) for p in there]) > 2.0:
                return True
    return False


def _dist3(a, b):
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2 + (a[2] - b[2]) ** 2) ** 0.5


def _keep_ends(sc, cfg, t_wall, specs, best, bad, tw, were, late):
    """(plan, problems, choices, tries): the water, gas, sewer and vent connections where the kitchen has them as built,
    each by its own choice, where that adds no problem (a kitchen built before the choices were stored with it)."""
    tries = 0

    def n_moved(mp):
        return len([k for k, _ks in KEEP if moved_ends(mp, were, k)])
    moved = n_moved(best)
    for _round in range(2):
        for key, knobs in KEEP:
            if not moved or not moved_ends(best, were, key):
                continue
            for knob in knobs:
                for val in (0,) + KNOBS[knob]:
                    if late() or tw.get(knob, 0) == val or not moved_ends(best, were, key):
                        continue
                    t2 = dict(tw)
                    t2[knob] = val
                    if not val:
                        del t2[knob]
                    tries += 1
                    mp = _plan_once(sc, cfg, t_wall, specs, t2, ducts=False)
                    b2 = pipe_problems(mp)
                    m2 = n_moved(mp)
                    if m2 < moved and len(b2) <= len(bad):
                        best, bad, tw, moved = mp, b2, t2, m2
    return best, bad, tw, tries


def _one_at_a_time(sc, cfg, t_wall, specs, best, bad, tw, tries, cap, late):
    for _round in range(3):
        improved = False
        for knob in _knobs(bad):
            for val in KNOBS[knob]:
                if not bad or tries >= cap or late(tries):
                    break
                if tw.get(knob, 0) == val:
                    continue
                t2 = dict(tw)
                t2[knob] = val
                tries += 1
                mp = _plan_once(sc, cfg, t_wall, specs, t2, ducts=False)
                b2 = pipe_problems(mp, len(bad))
                if len(b2) < len(bad):
                    best, bad, tw, improved = mp, b2, t2, True
        if not bad or not improved or tries >= cap:
            break
    return best, bad, tw, tries


_COMBOS = []


def drain_combos():
    """The drain choices changed together (two or more of them), in an order spread over them all: the same on every
    computer."""
    if not _COMBOS:
        ks = ("spine", "san", "exit", "gi")
        got = [{}]
        for k in ks:
            got = [dict(g, **{k: v}) for g in got for v in (0,) + KNOBS[k]]
        got = [g for g in got if len([v for v in g.values() if v]) >= 2]
        x = 12345                                   # a fixed shuffle (its own numbers: random's differ by engine)
        for i in range(len(got) - 1, 0, -1):
            x = (x * 1103515245 + 12345) % 2147483648
            j = (x >> 8) % (i + 1)
            got[i], got[j] = got[j], got[i]
        _COMBOS.extend(got)
    return _COMBOS


def first_pipe_problems(sc, t_wall):
    """The pipe problems of the first routing, before any search: a quick look at how a layout's piping will go."""
    return problems(_plan_once(sc, sc.cfg, t_wall, None, {}, ducts=False), kinds=(PIPE,))


def sizes(sc, cfg):
    """The numbers of the first pipe routing (main sizes): no search for a cleaner one, no ducts."""
    return _plan_once(sc, cfg, getattr(sc, "t_wall", None) or 6.0, None, {}, ducts=False).data


KNOBS = {"spine": (1, 2, 3, 4, 5, 6, 8, 10, 12), "san": (1, 2, 3, 4, 6, 8, 12, 16), "slot": (1,), "mop": (1, 2, 3), "cw_src": (1, -1, 2, -2, 3, -3),
         "gas_src": (1, -1, 2, -2, 3, -3), "vtr": (3, 6, 10, 15, 20), "ring_cw": (3, 6, 9), "ring_hw": (3, 6, 9), "ring_gas": (3, 6, 9),
         "ring_vent": (3, 6, 9, 14), "exit": (1, -1, 2, -2, 3, -3), "gi": (3, 6, 10, 15, 20), "cross": (1,)}


def _knobs(bad):
    """The choices worth changing for these problems, most direct first."""
    txt = u" ".join(bad)
    out = []
    for word, ks in ((u"interceptor outlet", ("gi",)), (u"P-trap", ("cross",)), (u"grease", ("cross", "spine", "exit", "san")), (u"san ", ("san", "spine", "exit")), (u"hw ", ("ring_hw", "slot", "mop")),
                     (u"cw ", ("cw_src", "ring_cw", "slot", "mop")), (u"'cw'", ("mop", "slot")), (u"gas ", ("gas_src", "ring_gas", "slot")),
                     (u"vent ", ("ring_vent", "vtr", "spine", "slot"))):
        if word in txt:
            out += [k for k in ks if k not in out]
    return out or ["slot"]


def _stand(unit, at, sc):
    unit.y0 = at[1] - unit.d / 2.0
    unit.relocate("back", at[0], sc.W, sc.D)


def pipe_problems(mp, limit=None):
    """What the pipe search tries to get rid of: the problems, low inverts, and a rolled wye (fine, but a plain 45 is
    simpler to build: kept only when no other choice has one)."""
    return problems(mp, kinds=(PIPE,), limit=limit) + mp.data.get("low", []) + mp.data.get("rolled", [])


def _plan_once(sc, cfg, t_wall, specs, tweak, ducts=True, pipes=True):
    from commkitchen import rules as R
    mp = MepPlan()
    mp.tweak = sc._tweak = tweak
    W, D = sc.W, sc.D
    roof = R.roof_h(cfg)
    mp.ceiling, mp.roof = float(cfg.ceiling_h), roof
    for it in sc.insts:
        if it.eq.mount == C.BURIED:
            it.zoff = 0.0
    mp.scale = min(1.0, (roof - mp.ceiling) / PLENUM)
    if mp.scale < 1.0:
        mp.notes.append(u"Roof {0:.0f} in above the ceiling: ducts and pipes need about {1:.0f} in - check for "
                        u"clashes".format(roof - mp.ceiling, PLENUM))
    ports = inst_ports(sc, cfg, specs, t_wall, roof)
    mp.data["ports"] = ports
    obs = []
    for k, it in enumerate(sc.insts):              # the grease duct stands in the plenum
        if it.key == "hood":
            for p in ports.get(k, []):
                if p[0] == "ExhaustAir":
                    obs.append((p[2][0], p[2][1], p[1] / 2.0))
    mp.obstacles = obs
    cook = [(k, it) for k, it in enumerate(sc.insts) if it.key in C.HOT_KEYS and it.eq.gas]
    if cook:
        w0 = cook[0][1].wall
        al = [_wall_xy(w0, p[2][0], p[2][1], W, D)[0] for k, _i in cook for p in ports.get(k, []) if p[0] == FS.GAS]
        if al:
            # the manifold and its riser, past the last appliance, or before the first where the wall ends there
            far = 9.0 if gas_floor(cfg) else 6.0
            turn = max(al) + far > S.span(w0, W, D)[1] - 4.0
            mp.bands[w0] = [(min(al) - (far + 2.0 if turn else 2.0), max(al) + far + 2.0)]
    # risers that cannot move (hand sink drain and supplies, the water heater's pipes) are reserved first
    for k, it in enumerate(sc.insts):
        if it.key not in ("hand_sink", "water_heater"):
            continue
        for p in ports.get(k, []):
            if p[0] in ("DomesticColdWater", "DomesticHotWater", FS.GAS) or (p[0] == "Sanitary" and
                                                                             it.key == "hand_sink"):
                a, _y = _wall_xy(it.wall, p[2][0], p[2][1], W, D)
                r = 1.25 if p[0] == "Sanitary" else p[1] / 2.0 + 0.25
                zlo = -C.SAN_COVER - 3.0 if p[0] == "Sanitary" else p[2][2] - (9.5 if p[0] == FS.GAS else 6.0)
                mp.fixed[(k, p[0])] = slot(mp, it.wall, a, r, fixed=True, zlo=zlo)
    sinks = ("three_comp", "prep_sink", "dump_sink", "mop_sink")
    first = {1: ("mop_sink",), 2: sinks, 3: sinks}.get(mp.tweak.get("mop"), ())
    if first:                                      # their water before the vents and the other fixtures
        for k, it in enumerate(sc.insts):
            for p in ports.get(k, []) if it.key in first else []:
                if p[0] in ("DomesticColdWater", "DomesticHotWater"):
                    a, _y = _wall_xy(it.wall, p[2][0], p[2][1], W, D)
                    mp.fixed[(k, p[0])] = slot(mp, it.wall, a, p[1] / 2.0 + 0.25, zlo=p[2][2], jog_z=p[2][2])
    idx = dict((id(it), k) for k, it in enumerate(sc.insts))

    def of(*keys):
        return [(idx[id(i)], i) for i in sc.insts if i.key in keys]

    def port(k, system, n=0):
        got = [p for p in ports.get(k, []) if p[0] == system]
        return got[n] if len(got) > n else None

    if pipes and getattr(cfg, "plumbing", True):
        _drains(mp, sc, cfg, of, port, t_wall)
        _water(mp, sc, cfg, of, port, t_wall)
    if pipes and getattr(cfg, "gas_pipe", True):
        _gas(mp, sc, cfg, of, port, t_wall)
    if ducts:
        _ducts(mp, sc, cfg, of, port, roof)
    for k, dz in mp.moves.items():
        sc.insts[k].zoff = dz
    return mp


def get(sc, t_wall=None):
    """The plan of a planned scene, made once (rules, the window and the builder share it); again for walls of
    another thickness."""
    got = getattr(sc, "_mep", None)
    if got is None or (t_wall and abs(got.t_wall - t_wall) > 0.01):
        got = plan(sc, sc.cfg, t_wall or getattr(sc, "t_wall", None) or 6.0)
        sc._mep = got
    return got


# ---------------------------------------------------------------------------
# Drains: indirect waste, grease (CWV) and sanitary below the slab, vents
# ---------------------------------------------------------------------------
def _drains(mp, sc, cfg, of, port, t_wall):
    W, D = sc.W, sc.D
    ind = Net("indirect", "san", PIPE, u"Indirect waste (air gap)")
    mp.nets.append(ind)
    gaps = []
    # receptor slots over each floor sink's open half (several lines per sink)
    slots = {}
    for k, fs in of("floor_sink"):
        cu, cv = fs.centre()
        by = [i for i in sc.insts if i.key in fs.serves and i.eq.indirect]      # lined up with what drains into it
        near_ = min(by, key=lambda i: _dist(i.centre(), (cu, cv))) if by else fs
        nu, nv = S.wall_normal(near_.wall)
        xu, xv = -nv, nu
        sl = []
        for row in (2.0, -1.5):
            for x in (0.0, -3.0, 3.0):
                sl.append((cu + x * xu + row * nu, cv + x * xv + row * nv))
        slots[k] = sl
    fs_of = {}
    for k, fs in of("floor_sink"):
        for key in fs.serves:
            fs_of.setdefault(key, []).append(k)
    lines = []
    for k, it in of("three_comp", "prep_sink", "dump_sink", "ice"):
        targets = fs_of.get(it.key) or []
        if not targets:
            continue
        for p in sorted([p for p in mp.data["ports"].get(k, []) if p[0] == "Sanitary"],
                        key=lambda p: (round(p[2][0], 1), round(p[2][1], 1))):
            # every outlet to the nearest of its floor sinks with room (a long sink drains to more than one)
            fk = min(targets, key=lambda f: (not slots[f], _dist(sc.insts[f].centre(), p[2][:2])))
            if not slots[fk]:
                mp.notes.append(u"No room over the floor sink for the {0} drain".format(it.name))
                break
            # the free slot nearest this drain
            jog = 2.0 * fit_len(p[1]) + 0.5              # a turn shorter than its two elbows cannot be made
            short = lambda t: sum([1 for r in (abs(p[2][0] - t[0]), abs(p[2][1] - t[1])) if TOL < r < jog])
            sl = min(slots[fk], key=lambda t: (short(t), _dist(t, p[2][:2])))
            slots[fk].remove(sl)
            lines.append({"k": k, "it": it, "p": p, "slot": sl, "gap": max(C.AIR_GAP_MIN, 2.0 * p[1]),
                          "ice": it.key == "ice"})
    _indirect_levels(lines)
    for ln in lines:
        k, it, p = ln["k"], ln["it"], ln["p"]
        tu, tv = ln["slot"]
        pu, pv, pz = p[2]
        rz = ln["z"]
        # the run falls 1/4" per ft to the receptor (IPC 704.1): level ln["z"] at its far end
        r1, r2 = abs(pv - tv), abs(pu - tu)
        top = rz + SLOPE * (r1 + r2)
        if top > pz - 2.0:
            rz -= top - (pz - 2.0)
            top = pz - 2.0
        pts = [(pu, pv, pz), (pu, pv, top)]
        if r1 > TOL:
            pts.append((pu, tv, rz + SLOPE * r2))
        if r2 > TOL:
            pts.append((tu, tv, rz))
        if ln["ice"]:
            gap = rz - p[1] / 2.0                  # open end over the sink, horizontal
        else:
            gap = ln["gap"]
            pts.append((tu, tv, gap))
        ind.path(pts, p[1], "indirect " + it.key)
        ind.attach_to((pu, pv, pz), ("port", k, p[4]))
        ind.end(pts[-1], "air gap", u"Air gap {0:.1f}\" over the floor sink".format(gap))
        horiz = sum(_dist(a[:2], b[:2]) for a, b in zip(pts, pts[1:]))
        gaps.append((it.name, gap, p[1], horiz, sum(_dist(a, b) for a, b in zip(pts, pts[1:]))))
    # water heater relief + condensate into the mop sink (IPC 504.6, IMC 307.2)
    for k, wh in of("water_heater"):
        mops = of("mop_sink")
        if not mops:
            break
        mk, mop = mops[0]
        rim = mop.z1
        for n, p in enumerate([p for p in mp.data["ports"].get(k, []) if p[0] == "Sanitary"]):
            pu, pv, pz = p[2]
            endz = rim + max(2.0 * p[1], C.AIR_GAP_MIN) + 1.0
            ind.path([(pu, pv, pz), (pu, pv, endz)], p[1], "relief" if n == 0 else "condensate")
            ind.attach_to((pu, pv, pz), ("port", k, p[4]))
            inside = L_inside((pu, pv), mop.body)
            ind.end((pu, pv, endz), "air gap", u"{0} over the mop sink".format(u"Relief" if n == 0 else u"Condensate"))
            gaps.append((u"Water heater " + (u"relief" if n == 0 else u"condensate"), endz - rim, p[1], 0.0,
                         pz - endz))
            mp.data.setdefault("relief_over_mop", []).append(inside)
    mp.data["indirect"] = gaps

    # --- below the slab ---------------------------------------------------------------------------
    wall = LY.sewer(cfg, W, D, sc.insts)
    gi = of("grease_int")
    grease = Net("grease", "san", PIPE, u"Grease waste (CWV) to the interceptor")
    san = Net("san", "san", PIPE, u"Sanitary (hand sinks)")
    vent = Net("vent", "vent", PIPE, u"Vent")
    mp.nets += [grease, san, vent]
    a_exit = gi[0][1].along if gi else S.wall_len(wall, W, D) / 2.0
    vent_risers = []                                 # (wall, a, z_from, dia) in the wall plane

    # grease receptors: (plan point of the drop, z where the trap arm / tailpiece reaches it, dia, label)
    rec = []
    for k, fs in of("floor_sink", "mop_sink"):
        p = port(k, "Sanitary")
        if p is None:
            continue
        rec.append((k, fs, p))
    trap_out = []
    for k, it, p in rec:
        pu, pv, pz = p[2]
        a, y = _wall_xy(wall, pu, pv, W, D)
        # trap arm toward the spine (decided below): store the trap; direction set after the spine depth
        trap_out.append((k, it, p, a, y))
    y_s = _spine_depth([t[4] for t in trap_out], _depth(cfg, wall, W, D), mp.tweak.get("spine", 0))
    if mp.tweak.get("exit"):
        Lx = S.wall_len(wall, W, D)
        a_exit = min(max(a_exit + 24.0 * mp.tweak["exit"], 30.0), Lx - 30.0)
    has_hs = bool(of("hand_sink"))
    junctions = []
    lines = [t[3] for t in trap_out]
    turn = FS.TRAP_REACH + fit_len(3.0) + 1.25
    for k, it, p, a, y in trap_out:
        pu, pv, pz = p[2]
        sgn = 1.0 if y_s >= y else -1.0
        # trap: inlet at the port, outlet TRAP_REACH toward the spine (perpendicular to the sewer wall)
        nu, nv = _dir_toward(wall, sgn)
        lead = None
        if any([abs(t[3] - a) < 7.0 and (t[4] - y) * sgn > 1.0 and (y_s - t[4]) * sgn > 0.0 for t in trap_out]):
            # another receptor stands between it and the spine: its trap turns aside and the branch passes beside that one
            ds = S.wall_dir(wall)
            mid = 1.0 if a < S.wall_len(wall, W, D) / 2.0 else -1.0
            lead = max((mid, -mid), key=lambda g: min(min([abs(a + g * turn - x) for x in lines]), 8.0))
            nu, nv = ds[0] * lead, ds[1] * lead
            lines.append(a + lead * turn)
        base = (pu, pv, pz, nu, nv)
        mp.devices.append(Device(FS.TRAP_FAMILY, base, FS.spec_ports(trap_spec_cached()),
                                 u"P-trap 3\" ({0})".format(it.name)))
        di = len(mp.devices) - 1
        grease.attach_to((pu, pv, pz), ("port", k, p[4]))
        grease.attach_to((pu, pv, pz), ("dev", di, 0))
        ou, ov, oz = S.local_to_room(base, 0.0, -FS.TRAP_REACH, -FS.TRAP_DROP)
        grease.attach_to((ou, ov, oz), ("dev", di, 1))
        oa, oy = _wall_xy(wall, ou, ov, W, D)
        if lead is not None:
            cu, cv = _wp(wall, a + lead * turn, y, W, D)
            cz = oz - SLOPE * (turn - FS.TRAP_REACH)
            junctions.append({"k": k, "a": a + lead * turn, "y": y, "z_out": cz, "pt": (cu, cv, cz), "lead": (ou, ov, oz),
                              "dia": 3.0, "name": it.name})
            continue
        junctions.append({"k": k, "a": oa, "y": oy, "z_out": oz, "pt": (ou, ov, oz), "dia": 3.0, "name": it.name})
    sz = drain_sizes(sc, cfg)
    mp.data["dfu_sizes"] = sz
    if junctions:
        _slab_spine(mp, grease, sc, cfg, wall, y_s, a_exit, junctions, sz["grease_main"], 3.0, t_wall, vent_risers, cwv=True,
                    gi=gi[0] if gi else None, port=port, top_margin=7.5 if has_hs else 0.0)

    # hand sinks: trap arm into the wall, sanitary tee: vent up, waste down below the slab
    hs = []
    for k, h in of("hand_sink"):
        p = port(k, "Sanitary")
        if p is None:
            continue
        pu, pv, pz = p[2]
        a, _y = _wall_xy(h.wall, pu, pv, W, D)
        wu, wv = _wp(h.wall, a, -(t_wall / 2.0 + 1.0), W, D)
        zt = pz                                       # a 3" trap arm, level: its tee takes it square
        san.path([(pu, pv, pz), (wu, wv, zt)], p[1], "trap arm")
        san.attach_to((pu, pv, pz), ("port", k, p[4]))
        vent_risers.append((h.wall, a, (wu, wv, zt), sz["hand_vent"], san))
        ea, ey = _wall_xy(wall, wu, wv, W, D)
        hs.append({"k": k, "a": ea, "y": ey, "z_out": zt, "pt": (wu, wv, zt), "dia": 2.0, "name": h.name,
                   "drop_in_wall": True, "trap_arm": _dist((pu, pv), (wu, wv))})
    if hs:
        y2 = _san_depth(hs, junctions, y_s, _depth(cfg, wall, W, D), wall, mp.tweak.get("san", 0))
        _slab_spine(mp, san, sc, cfg, wall, y2, a_exit, hs, sz["san_main"], 2.0, t_wall, vent_risers, cwv=False,
                    gi=gi[0] if gi else None, port=port, join=grease)
    mp.data["hand_trap_arms"] = [(h["name"], h["trap_arm"]) for h in hs]
    _vents(mp, vent, sc, cfg, vent_risers, t_wall)


def drain_sizes(sc, cfg):
    """Pipe sizes from the DFU (drainage.py): what the code asks for, and what is used - never below the practice
    minimums (4\" grease CWV main, 3\" floor sink branches, 3\" sanitary building drain, 2\" vents under the slab)."""
    from commkitchen import drainage as DR
    from commkitchen import rules as R
    g = R.gi_calc(cfg, sc)
    h = R.san_calc(sc)
    req_g = DR.size_for(DR.CWV_DFU, g["dfu"], 2)
    req_s = DR.size_for(DR.DRAIN_DFU, h["dfu"] + g["dfu"])
    vg = DR.vent_size(DR.size_for(DR.BRANCH_DFU, g["dfu"]))
    vh = DR.vent_size(DR.size_for(DR.BRANCH_DFU, max([r[1] for r in h["rows"]] or [1.0])))
    return {"grease_dfu": g["dfu"], "san_dfu": h["dfu"], "grease_req": req_g, "grease_main": max(4.0, req_g),
            "san_req": DR.size_for(DR.DRAIN_DFU, h["dfu"]), "san_main": max(3.0, DR.size_for(DR.DRAIN_DFU, h["dfu"])),
            "sewer_req": req_s, "cwv_vent_req": vg, "cwv_vent": max(2.0, vg), "hand_vent_req": vh,
            "hand_vent": max(1.5, vh)}


def _san_depth(hs, junctions, y_s, depth, wall, nth=0):
    """Sanitary spine depth: near the hand sinks, 12"+ from the grease spine, outside the band the grease branches
    cross (trap outlet to grease spine), and not on the line a side-wall hand sink's drain comes in on."""
    y0 = sorted([h["y"] for h in hs])[len(hs) // 2]
    side = [h["y"] for h in hs if h["y"] > 0.0]                 # drains coming in from a side wall
    got = []
    c = 8.0
    while c <= depth - 8.0:
        ok = not junctions or abs(c - y_s) >= 12.0
        for j in junctions:
            lo, hi = min(j["y"], y_s) - 4.0, max(j["y"], y_s) + 4.0
            if lo < c < hi:
                ok = False
        if ok and any([abs(c - y) < (8.0 + 2.0 * fit_len(2.0) + 1.0 if y > 0.0 else 2.0 * fit_len(3.0) + 1.0)
                       for y in side + [h["y"] for h in hs if h["y"] <= 0.0]]):    # room for its 45 entry
            ok = False
        if ok or nth:                                # another try: any line, the good ones first
            got.append((not ok, abs(c - y0), c))
        c += 0.5
    if got:
        got.sort()
        best = got[min(nth * 4, len(got) - 1)][2]
    else:
        best = y0
        if junctions and abs(best - y_s) < 12.0:
            best = y_s + 12.0 if y_s + 12.0 < depth - 6.0 else y_s - 12.0
        best = min(max(best, 8.0), depth - 8.0)
    return best


def _indirect_levels(lines):
    """Height of each indirect line's horizontal run, so no run crosses another line's drop: a line whose run passes
    over another's air-gap drop runs above it; one passing under another's tailpiece runs below it."""
    def route(ln):
        pu, pv = ln["p"][2][0], ln["p"][2][1]
        tu, tv = ln["slot"]
        return [(pu, pv), (pu, tv), (tu, tv)]

    def near(path, q, r):
        for a, b in zip(path, path[1:]):
            if _seg_dist(a + (0.0,), b + (0.0,), q + (0.0,), q + (0.0,)) < r:
                return True
        return False
    below = dict((i, set()) for i in range(len(lines)))       # i must run above every line in below[i]
    above = dict((i, set()) for i in range(len(lines)))
    for i, a in enumerate(lines):
        ra = route(a)
        for j, b in enumerate(lines):
            if i == j:
                continue
            r = (a["p"][1] + b["p"][1]) / 2.0 + 0.75
            if near(ra[1:], b["slot"], r):
                below[i].add(j)                             # a passes over b's drop to its sink
            if near(ra[1:], b["p"][2][:2], r):
                above[i].add(j)                             # a passes under b's tailpiece
    for i in below:
        for j in above[i]:
            below[j].add(i)
    done = {}
    todo = list(range(len(lines)))
    base = {}
    for i, ln in enumerate(lines):
        base[i] = 4.0 if ln["ice"] else ln["gap"] + 3.0
    while todo:
        ready = [i for i in todo if below[i] <= set(done)] or [todo[0]]
        i = min(ready, key=lambda i: (not lines[i]["ice"], base[i]))
        z = max([base[i]] + [done[j] + 3.0 for j in below[i] if j in done])
        done[i] = z
        todo.remove(i)
    for i, ln in enumerate(lines):
        ln["z"] = min(done[i], ln["p"][2][2] - 2.0)


_TRAP = []


def trap_spec_cached():
    if not _TRAP:
        _TRAP.append(FS.trap_spec(3.0))
    return _TRAP[0]


def L_inside(p, r):
    return r[0] - TOL <= p[0] <= r[2] + TOL and r[1] - TOL <= p[1] <= r[3] + TOL


def _depth(cfg, wall, W, D):
    """How far the room goes in from that wall (an L: the wing along it)."""
    if LY.is_ell(cfg):
        return LY.wings(cfg)[0 if S.horiz(wall) else 1]
    return D if S.horiz(wall) else W


def _turned(turn, length):
    """(along, depth) of a leg `length` long leaving a wall turned `turn` degrees from straight out (depth < 0: out)."""
    t = math.radians(turn)
    return (length * math.sin(t), -length * math.cos(t))


def _dir_toward(wall, sgn):
    """Room direction of increasing depth from `wall` (sgn +1) or toward it (-1)."""
    nu, nv = S.wall_normal(wall)
    return nu * sgn, nv * sgn


def _spine_depth(ys, depth, nth=0):
    """Spine depth from the sewer wall: short branches, and no trap outlet (9" toward the spine) ending beside it."""
    reach = FS.TRAP_REACH
    cands = set()
    for y in ys:
        for d in (SIDE_IN, SIDE_IN + 10.0, SIDE_IN + 14.0, SIDE_IN + 18.0, SIDE_IN + 24.0):
            cands.add(y + reach + d)
            cands.add(y - reach - d)
    cands = [c for c in cands if 12.0 <= c <= depth - 12.0] or [min(max(sorted(ys)[len(ys) // 2], 12.0),
                                                                     depth - 12.0)]
    got = []
    for c in sorted(cands):
        cost = 0.0
        for y in ys:
            sgn = 1.0 if c >= y else -1.0
            off = abs(c - (y + sgn * reach))
            cost += off
            if not (abs(off - SIDE_IN) < 0.01 or off >= SIDE_IN + 2.0 * fit_len(3.0) + 1.0):
                cost += 1000.0                    # the drop lands SIDE_IN beside the spine
        got.append((round(cost, 6), c))
    got.sort()
    return got[min(nth, len(got) - 1)][1]


def frange(a, b, step):
    n = int(abs(b - a) / step) + 1
    return [a + (b - a) * t / float(n) for t in range(n + 1)]


DWV = ("grease", "san", "vent")


def fit_len(dia, kind=PIPE):
    """About what a tee or elbow takes from the pipe at one end: for placing things apart. Whether a piece has the room
    its fittings need is told by short_pipes, from the measured lengths, and the search goes on until it has."""
    return 1.25 * dia + 0.5 if kind == PIPE else 1.0 * dia + 1.0


def _slab_spine(mp, net, sc, cfg, wall, y_s, a_exit, js, main_dia, br_dia, t_wall, vent_risers, cwv, gi, port,
                join=None, top_margin=0.0):
    """Below-slab drain: a spine parallel to the sewer wall at depth y_s falling one way (1/4" per ft) to its exit
    end, branches into its side, the exit leg to the wall and outside to the interceptor (grease) or into the
    interceptor's outlet line (sanitary). The upstream end: a floor cleanout straight on, and (CWV, IPC 912.3) the
    dry vent off its side to the nearest side wall."""
    W, D = sc.W, sc.D
    L = S.wall_len(wall, W, D)
    s = SLOPE
    fm, fb = fit_len(main_dia), fit_len(br_dia)
    gw = gi[1].w if gi else 0.0
    if join is None:
        a_out = a_exit
    else:
        # beside the interceptor, clear of the grease drops its line passes
        drops_ = mp.data.get("grease_pts", [])
        a_out = None
        for k in range(0, 12):
            for side in (1.0, -1.0) if a_exit < L / 2.0 else (-1.0, 1.0):
                c = a_exit + side * (gw / 2.0 + 18.0 + 6.0 * k)
                if 6.0 <= c <= L - 6.0 and all([abs(c - q[0]) >= 8.0 or q[1] > y_s + 6.0 for q in drops_]):
                    a_out = c
                    break
            if a_out is not None:
                break
        if a_out is None:
            a_out = min(max(a_exit + gw / 2.0 + 18.0, 6.0), L - 6.0)
    js.sort(key=lambda j: j["a"])
    gap = 2.0 * fm + 1.0                            # tee to tee
    jog = 2.0 * fb + 1.0                            # elbow to elbow
    # junctions inside the wall's length: the exit end needs room for its elbow, the upstream end for the cleanout
    exit_lo = a_out <= sum([j["a"] for j in js]) / float(len(js))
    b_ex = fm + 1.0 + gap
    b_up = (gap + 2.0 * fit_len(2.0) + 2.0 if cwv else fm + 1.0) + gap     # cleanout run, the vent's wall turn
    lo_b, hi_b = (b_ex, L - b_up) if exit_lo else (b_up, L - b_ex)
    # a branch enters at 45 degrees in the direction of flow: its junction one offset downstream of its drop
    alo, ahi = min([j["a"] for j in js]), max([j["a"] for j in js])
    flow_lo = exit_lo if join is None else abs(alo - a_out) <= abs(ahi - a_out)
    fl = -1.0 if flow_lo else 1.0
    for j in js:
        j["a0"] = j["a"]
        j["a"] += fl * (min(SIDE_IN, abs(j["y"] - y_s)) if j.get("drop_in_wall") else SIDE_IN)
    js.sort(key=lambda j: j["a"])
    prev = None
    for j in js:
        ja = min(max(j["a"], lo_b), hi_b)
        if prev is not None and ja - prev < gap:
            ja = prev + gap
        if 0.0 < abs(ja - j["a"]) < jog:
            ja = j["a"] + (jog if ja > j["a"] else -jog)
        j["ja"] = ja
        prev = ja
    nxt = None
    for j in reversed(js):                          # back inside the far end, keeping the spacing
        lim = hi_b if nxt is None else nxt - gap
        if j["ja"] > lim:
            j["ja"] = lim
            if 0.0 < abs(j["ja"] - j["a"]) < jog and j["a"] - jog <= lim:
                j["ja"] = min(j["a"] - jog, lim) if j["ja"] < j["a"] else j["ja"]
        nxt = j["ja"]
    for j in js:
        j["a"] = j.pop("a0")
    if js[0]["ja"] < lo_b - 0.5 or (len(js) > 1 and min([b["ja"] - a["ja"] for a, b in zip(js, js[1:])]) < gap - 0.5):
        mp.notes.append(u"{0}: {1} branches crowd a {2:.0f}\" spine - check the fittings".format(net.label, len(js), L))
    alongs = [j["ja"] for j in js]
    lo_e = min(alongs) - gap
    hi_e = max(alongs) + gap

    def z_for(e_x, e_up):
        """Invert at the wall face for an exit at e_x: every branch falls to the spine, and the far end has cover."""
        def run(a, y=None):
            return abs(a - e_x) + y_s + (abs(y - y_s) if y is not None else 0.0)
        need = []
        for j in js:
            n = j["z_out"] - s * (run(j["ja"], j["y"]) + abs(j["ja"] - j["a"]))
            if not j.get("drop_in_wall"):
                n -= 2.0 * fb + 1.0 + s * SIDE_IN     # room for the drop between its elbow and its side entry
            need.append(n)
        return clear_branches(min(need + [-C.SAN_COVER - main_dia / 2.0 - top_margin - s * (run(e_up) + SIDE_IN)]), e_x)

    cb = br_dia / 2.0 + 2.0 + 1.5
    over = []                                       # (junction, length past it, grease pipe) where a branch passes one

    def find_over():
        grz = [q for q in mp.data.get("grease_pts", []) if len(q) > 3]
        for j in js:
            if not j.get("drop_in_wall"):
                continue
            side = abs(j["y"] - y_s)
            pts = [(j["ja"], yy, abs(yy - y_s)) for yy in frange(j["y"], y_s, 2.0)]
            pts += [(aa, j["y"], side + abs(aa - j["ja"])) for aa in frange(j["a"], j["ja"], 2.0)]
            for pa, py, ex in pts:
                for q in grz:
                    if -5.0 < q[0] - pa < 5.0 and -5.0 < q[1] - py < 5.0:
                        over.append((j["ja"], ex, q[2] - cb, q[3] + cb))
    if join is not None:
        find_over()
        over = list(set(over))

    def clear_branches(zw, e_x):
        """Side-wall branches under the slab cross the grease pipes over them with room, or pass under them."""
        for _it in range(4):
            low = zw
            for ja, ex, q2, q3 in over:
                fall = s * (abs(ja - e_x) + y_s + ex)
                if q2 < zw + fall < q3 and q2 - fall < low:
                    low = q2 - fall
            if low >= zw - 1e-6:
                break
            zw = low
        return zw
    clr = main_dia / 2.0 + 2.0 + 1.0            # pipe radii (grease up to 4 in.) and a gap
    busy = []
    if join is not None:
        busy = [q for q in mp.data.get("grease_pts", []) if len(q) > 3]
        for j in js:                                # its own branches coming in from a side wall
            if j.get("drop_in_wall") and j["y"] < y_s:
                busy += [(a, j["y"], -1e9, 1e9) for a in frange(j["a"], j["ja"], 4.0)]
        busy = list(set([(q[0], s * q[1], q[2] - clr, q[3] + clr) for q in busy if q[1] <= y_s + 6.0]))

    def hits(e_x, zw, near=None):
        """What the exit leg at e_x, invert zw at the wall, would run into, of the grease pipes and its own branches:
        [(along, fall to the wall, lowest, highest clear centreline)]."""
        return [q for q in (busy if near is None else near) if -8.0 < q[0] - e_x < 8.0 and q[2] < zw + q[1] < q[3]]

    def settle(e, zw):
        """The highest invert at the wall, at or below zw, whose exit leg at e passes clear of the grease pipes."""
        near = [q for q in busy if -8.0 < q[0] - e < 8.0]
        for _it in range(30):
            hs_ = hits(e, zw, near)
            if not hs_:
                break
            if min([q[2] for q in hs_]) < -1e8:
                return zw - 1000.0                  # its own branch is in the way at any depth: not this exit
            zw = min([q[2] - q[1] for q in hs_])
        return zw
    pick = None
    if join is not None:
        # the exit leg runs from the spine to the wall and outside: between, over or under the grease pipes - the
        # exit that needs the least lowering, then the nearest
        cands = []
        ga_j = mp.data["ggi_join"][1] if "ggi_join" in mp.data else None
        two = 2.0 * (1.36 * main_dia + 0.5) + 6.0      # the last turn to the outlet line: an elbow and a reducing tee
        for k in range(0, 40):
            for e, up in ((lo_e - 4.0 * k, hi_e), (hi_e + 4.0 * k, lo_e)):
                if fm + 1.0 <= e <= L - fm - 1.0:
                    z0 = z_for(e, up)
                    z1 = settle(e, z0)
                    if z1 < z0 - 500.0:
                        continue
                    tight = ga_j is not None and TOL < abs(e - ga_j) < two
                    cands.append((round((z0 - z1) / 2.0) + (4 if tight else 0), k, abs(e - a_out), e, z1, z0 - z1 > 1.0))
        if cands:
            best = min(cands)
            e = best[3]
            if e <= lo_e + TOL:
                lo_e = e
            else:
                hi_e = e
            a_out = e
            pick = best
    if flow_lo:                                     # the way the branches were set to enter
        e_x, e_up, dirn = lo_e, hi_e, 1.0
    else:
        e_x, e_up, dirn = hi_e, lo_e, -1.0

    def run(a, y=None):                             # pipe length from (a, y) to the wall face at the exit
        return abs(a - e_x) + y_s + (abs(y - y_s) if y is not None else 0.0)
    z_wall = z_for(e_x, e_up)
    low = False
    if pick is not None and pick[3] == e_x and pick[4] < z_wall - 0.01:
        z_wall = pick[4]
        low = pick[5]
    elif hits(e_x, z_wall):
        z_low = settle(e_x, z_wall)
        low = z_low > z_wall - 500.0
        z_wall = z_low if low else z_wall
    if low:
        z_wall = clear_branches(z_wall, e_x)
        mp.notes.append(u"{0}: the drain runs under the grease piping - check the depth".format(net.label))

    def zs(a):
        return z_wall + s * run(a)

    def P(a, y, z):
        u, v = _wp(wall, a, y, W, D)
        return (u, v, z)
    stops = sorted(set([e_x, e_up] + alongs))
    net.path([P(a, y_s, zs(a)) for a in stops], main_dia, "spine")
    if join is None:
        mp.data.setdefault("grease_pts", []).extend([(a, y_s, zs(a), zs(a)) for a in frange(stops[0], stops[-1], 4.0)])
    drops = []
    # jogs along the spine at the drop line: one whose jog passes over another's branch runs on a line further out
    lvl = 2.0 * fb + 1.0
    for j in js:
        j["k"] = 0
    trap = [j for j in js if not j.get("drop_in_wall")]
    for j in trap:
        # the side of the spine its drop stands on: its own, unless its trap sits too close to the spine for the
        # drop's elbows - then the trap arm crosses over the spine and drops on the far side
        off = abs(j["y"] - y_s)
        own = -1.0 if j["y"] < y_s else 1.0
        close = not (abs(off - SIDE_IN) < 0.01 or off >= SIDE_IN + 2.0 * fb + 1.0)
        j["side"] = -own if close else own
        j["flip"] = close
    for j in trap:
        # a 45 that would start upstream, over a neighbour's trap arm: its drop on the spine's other side
        je = j["ja"] - fl * SIDE_IN
        if (je - j["a"]) * fl < -TOL and not j["flip"] and any(
                [i is not j and i["side"] == j["side"] and min(j["a"], je) - fb - 2.0 <= i["a"] <=
                 max(j["a"], je) + fb + 2.0 for i in trap]) and not any(
                [i is not j and i["side"] == -j["side"] and min(j["a"], je) - fb - 2.0 <= i["a"] <=
                 max(j["a"], je) + fb + 2.0 for i in trap]):
            j["side"], j["flip"] = -j["side"], True

    def jog_end(j):
        """Where its drop stands: one 45 offset before the junction; at the junction when that would mean running
        against the flow first (then a combination wye and 1/8 bend takes it square: IPC Table 706.3)."""
        je = j["ja"] - fl * (SIDE_IN + j["k"] * lvl)
        return j["ja"] if square(j, je) else je

    def square(j, je):
        if j.get("drop_in_wall") or (je - j["a"]) * fl >= -TOL:
            return False
        if 0.0 < abs(j["ja"] - j["a"]) < 2.0 * fb + 1.0:
            return False                            # its square jog would be too short for its elbows
        return any([i is not j and not i.get("drop_in_wall") and i.get("side") == j.get("side") and
                    min(j["a"], je) - fb - 2.0 <= i["a"] <= max(j["a"], je) + fb + 2.0 for i in js])
    for _it in range(len(trap)):
        for i in trap:
            for j in trap:
                je = jog_end(j)
                if i is j or i["side"] != j["side"] or abs(je - j["a"]) < TOL:
                    continue
                if min(j["a"], je) - fb - 2.0 <= i["a"] <= max(j["a"], je) + fb + 2.0 and j["k"] <= i["k"]:
                    j["k"] = i["k"] + 1
    for j in trap:
        while j["k"] and not j["flip"] and SIDE_IN + j["k"] * lvl > abs(j["y"] - y_s) - TOL:
            j["k"] -= 1                             # no room before its trap: stays on the drop line
    for _it in range(len(trap) if mp.tweak.get("cross") else 0):
        for i in trap:                              # one crossed over the spine to that line, whose jog would lie
            #                                         along that one's, goes a line further out
            for j in trap:
                je = jog_end(j)
                if i is j or not i["flip"] or j["flip"] or i["side"] != j["side"] or i["k"] != j["k"] or \
                        abs(je - j["a"]) < TOL:
                    continue
                if min(j["a"], je) - fb - 2.0 <= i["a"] <= max(j["a"], je) + fb + 2.0:
                    i["k"] += 1
    for j in js:
        zj = zs(j["ja"])
        dy = j["y"] - y_s
        ou, ov, oz = j["pt"]
        pts = ([j["lead"]] if j.get("lead") else []) + [(ou, ov, oz)]
        # every branch enters the spine at 45 degrees in the direction of flow: a wye (with the 1/8 bend before it,
        # a combination wye and 1/8 bend) - a horizontal drain takes no sanitary tee (IPC 706.3, Table 706.3)
        f = 1.0 if e_x > j["ja"] else -1.0
        if j.get("drop_in_wall"):
            sg_ = 1.0 if dy > 0 else -1.0
            off = min(SIDE_IN, abs(dy))
            jd = j["ja"] - f * off
            if 0.0 < abs(jd - j["a"]) < 2.0 * fb + 1.0 and 8.0 <= (j["ja"] - j["a"]) * f <= abs(dy):
                off = abs(j["ja"] - j["a"])
                jd = j["a"]
            if (jd - j["a"]) * f < -TOL and abs(dy) - off < 2.0 * fb + 1.0 and abs(dy) - 2.0 * fb - 1.0 >= 8.0:
                off = abs(dy) - 2.0 * fb - 1.0             # against the flow first: square to the spine, then the 45
                jd = j["ja"] - f * off
            zd = zj + s * off * SQ2
            zy = zd + s * (abs(dy) - off)
            zb = zy + s * abs(jd - j["a"])
            if oz - zb > 0.25:
                pts.append((ou, ov, zb))               # down in the wall, then out under the slab
            if abs(jd - j["a"]) > TOL:
                pts.append(P(jd, j["y"], zy))
            if abs(dy) - off > TOL:
                pts.append(P(jd, y_s + sg_ * off, zd))
            pts.append(P(j["ja"], y_s, zj))
            drop = oz - zb
        else:
            # trap arm (1/4" per ft) to beside the spine, a vertical drop (CWV: IPC 912.2.1), into its side
            yd = y_s + j["side"] * (SIDE_IN + j["k"] * lvl)
            jd = j["ja"] - f * abs(yd - y_s)
            combo = square(j, jd)
            if combo:
                jd = j["ja"]
            y2 = y_s + j["side"] * abs(j["ja"] - j["a"])
            if 0.0 < abs(jd - j["a"]) < 2.0 * fb + 1.0 and (j["ja"] - j["a"]) * f >= 8.0 and not j["k"] and                     (abs(y2 - j["y"]) < TOL or abs(y2 - j["y"]) >= 2.0 * fb + 1.0):
                yd = y2                                   # the drop under the trap arm, the 45 longer
                jd = j["a"]
            z1 = oz
            if abs(yd - j["y"]) > TOL:
                z1 = oz - s * abs(yd - j["y"])
                pts.append(P(j["a"], yd, z1))
            if abs(jd - j["a"]) > TOL:
                z1 -= s * abs(jd - j["a"])
                pts.append(P(jd, yd, z1))
            zl = zj + s * abs(yd - y_s) * (1.0 if combo else SQ2)
            pts.append(P(jd, yd, zl))
            pts.append(P(j["ja"], y_s, zj))
            if combo:
                mp.data.setdefault("combo_wyes", []).append(P(j["ja"], y_s, zj))
            drop = z1 - zl
            busy = mp.data.setdefault("grease_pts", [])
            for q0, q1 in zip(pts, pts[1:]):           # the branch in plan, every 4"
                a0, y0 = _wall_xy(wall, q0[0], q0[1], W, D)
                a1, y1 = _wall_xy(wall, q1[0], q1[1], W, D)
                n = int(max(abs(a1 - a0), abs(y1 - y0)) / 4.0) + 1
                busy += [(a0 + (a1 - a0) * t / float(n), y0 + (y1 - y0) * t / float(n),
                          min(q0[2], q1[2]), max(q0[2], q1[2])) for t in range(n + 1)]
        net.path(pts, br_dia, "branch")
        drops.append((j["name"], drop))
    mp.data.setdefault("drops", []).extend([(net.key,) + d for d in drops])
    # upstream end
    depth = _depth(cfg, wall, W, D)
    ze = zs(e_up)
    ce = e_up + dirn * (2.0 * fm + 1.0)
    if cwv:
        # the cleanout runs straight on and up to the floor; the dry vent leaves the side (a branch of the tee)
        net.path([P(e_up, y_s, ze), P(ce, y_s, ze + s * abs(ce - e_up)), P(ce, y_s, -0.5)], main_dia, "cleanout")
        net.end(P(ce, y_s, -0.5), "cap", u"Floor cleanout (IPC 708.1.1)")
        mp.data.setdefault("grease_pts", []).extend([(a, y_s, ze, ze) for a in frange(e_up, ce, 4.0)])
        mp.data["grease_pts"].append((ce, y_s, ze, -0.5))
        sd = 1.0 if y_s < depth / 2.0 else -1.0
        lo_end = dirn > 0 and False or e_up < e_x
        ea = -t_wall / 2.0 if lo_end else L + t_wall / 2.0
        # its line to the wall: clear of the branches' drops and 45s (the CWV pipe is the spine's size)
        a_lo, a_hi = min(e_up, ea) - 4.0, max(e_up, ea) + 4.0
        gp_ = [q for q in mp.data.get("grease_pts", []) if a_lo <= q[0] <= a_hi and abs(q[1] - y_s) > 1.0]
        yc = y_s + sd * SIDE_IN
        for sd_, off_ in [(d_, SIDE_IN + o_) for o_ in (0.0, 12.0, 24.0, 36.0, 48.0, 60.0, 72.0) for d_ in (sd, -sd)]:
            c_ = y_s + sd_ * off_
            if 6.0 <= c_ <= depth - 6.0 and not any([abs(q[1] - c_) < main_dia / 2.0 + 4.0 for q in gp_]):
                yc = c_
                break
        side = LY.corner_walls(LY.walls(cfg, W, D), wall)[0 if lo_end else 1]
        z1 = ze + s * abs(yc - y_s)
        z_end = z1 + s * abs(ea - e_up)
        pts = [P(e_up, y_s, ze), P(e_up, yc, z1), P(ea, yc, z_end)]
        vu, vv, _z = pts[-1]
        sa, _sy = _wall_xy(side, vu, vv, W, D)
        sa2 = slot(mp, side, sa, main_dia / 2.0 + 0.25, jog_z=z_end)
        if abs(sa2 - sa) > TOL:
            z_end += s * abs(sa2 - sa)
            vu, vv = _wp(side, sa2, -t_wall / 2.0, W, D)
            pts.append((vu, vv, z_end))
        # the CWV pipe itself runs on to the wall (sloped back to drain): a dry vent may not run flat below the
        # flood rim (IPC 905.4); it leaves vertically (IPC 915.2.3), reduced to its size once it is up
        rise = 2.36 * main_dia + 1.5                # its elbow, then the reducer (a DWV reducer is about its
        #                                             larger diameter long: 3.9" for 4" x 2")
        pts.append((vu, vv, z_end + rise))
        net.path(pts, main_dia, "cwv")
        z_end += rise
        for q0, q1 in zip(pts, pts[1:]):
            a0, y0 = _wall_xy(wall, q0[0], q0[1], W, D)
            a1, y1 = _wall_xy(wall, q1[0], q1[1], W, D)
            n = int(max(abs(a1 - a0), abs(y1 - y0)) / 4.0) + 1
            mp.data.setdefault("grease_pts", []).extend([
                (a0 + (a1 - a0) * t / float(n), y0 + (y1 - y0) * t / float(n), min(q0[2], q1[2]), max(q0[2], q1[2]))
                for t in range(n + 1)])
        vent_risers.append((side, sa2, (vu, vv, z_end), mp.data["dfu_sizes"]["cwv_vent"], net))
    else:
        net.path([P(e_up, y_s, ze), P(e_up, y_s, -0.5)], main_dia, "cleanout")
        net.end(P(e_up, y_s, -0.5), "cap", u"Floor cleanout (IPC 708.1.1)")
    mp.data.setdefault("spines", []).append((net.key, main_dia, y_s, z_wall, s, len(js)))
    # exit leg to the wall and outside
    zo = z_wall - s * t_wall
    out0 = P(e_x, -t_wall, zo)
    if join is None or "ggi_join" not in mp.data:
        net.path([P(e_x, y_s, zs(e_x)), out0], main_dia, "building drain")
        if join is None:
            mp.data.setdefault("grease_pts", []).extend([(e_x, y, zs(e_x) - s * (y_s - y), zs(e_x) - s * (y_s - y))
                                                         for y in frange(y_s, 0.0, 4.0)])
    if join is None and gi is not None:
        gk, g = gi
        gp = port(gk, "Sanitary", 0)
        gq = port(gk, "Sanitary", 1)
        if gp is None:
            return
        busy = mp.data.setdefault("grease_pts", [])

        def mark(q0, q1):                              # the run in plan, every 4" (other lines keep off it)
            a0, y0 = _wall_xy(wall, q0[0], q0[1], W, D)
            a1, y1 = _wall_xy(wall, q1[0], q1[1], W, D)
            n = int(max(abs(a1 - a0), abs(y1 - y0)) / 4.0) + 1
            busy.extend([(a0 + (a1 - a0) * t / float(n), y0 + (y1 - y0) * t / float(n), min(q0[2], q1[2]),
                          max(q0[2], q1[2])) for t in range(n + 1)])

        def fall(pts, z0, slope):
            """The points again with their invert, falling `slope` per inch from z0 along the run."""
            out, z = [], z0
            for i, q in enumerate(pts):
                if i:
                    z -= slope * _dist(pts[i - 1][:2], q[:2])
                out.append((q[0], q[1], z))
            return out

        # the inlet: straight into it along its connector (the tank may stand turned, or further out, in the model)
        nin = _unit2(gp[3])
        lead = 2.0 * fm + 6.0
        pre = (gp[2][0] + nin[0] * lead, gp[2][1] + nin[1] * lead)
        pa, py = _wall_xy(wall, pre[0], pre[1], W, D)
        co_y = -(t_wall + 24.0)
        if py > co_y - 2.0 * fm:                       # an inlet close to the wall: the jog stays inside the lead
            co_y = min(-(t_wall + fm + 1.0), py)
        mp.data["ggi_co_y"] = co_y
        zco = zo - s * abs(co_y + t_wall)
        if _wall_xy(wall, gp[2][0] + nin[0], gp[2][1] + nin[1], W, D)[1] < _wall_xy(wall, gp[2][0], gp[2][1], W, D)[1]:
            mp.notes.append(u"The interceptor's inlet faces away from the building: turn it so the drain comes in "
                            u"straight")
        plan_pts = [(e_x, co_y), (pa, co_y)] if abs(pa - e_x) > TOL else [(e_x, co_y)]
        plan_pts = [_wp(wall, a, y, W, D) for a, y in plan_pts] + [pre, gp[2][:2]]
        plan_pts = _no_inline(plan_pts)
        far = sum(_dist(a, b) for a, b in zip(plan_pts, plan_pts[1:]))
        sg = s + mp.tweak.get("gi", 0) / max(far, 1.0)    # steeper: the tank sits deeper, under the sanitary drain
        pts = fall([(q[0], q[1], 0.0) for q in plan_pts], zco, sg)
        z_in = pts[-1][2]
        dz = z_in - gp[2][2]                           # interceptor depth: its inlet at the drain invert
        mp.moves[gk] = dz
        gin = pts[-1]
        co = pts[0]
        net.path([out0] + pts, main_dia, "building drain")
        for q0, q1 in zip(pts, pts[1:]):
            mark(q0, q1)
        # two-way cleanout: straight on from the jog's run, up to grade (IPC 708.1.11)
        cl = max(SIDE_IN, 2.0 * fm + 1.0)
        ga_in, _gy = _wall_xy(wall, pts[1][0], pts[1][1], W, D) if len(pts) > 1 else (e_x, co_y)
        ca = e_x - cl if ga_in >= e_x else e_x + cl
        cg = P(ca, co_y, -1.0)
        c1 = P(ca, co_y, zco + sg * cl)
        net.path([co, c1, cg], main_dia, "cleanout")
        mark(co, c1)
        net.end(cg, "cap", u"Two-way cleanout at grade (IPC 708.1.11)")
        net.attach_to(gin, ("port", gk, gp[4]))
        mp.data["ggi_inlet_z"] = z_in
        mp.data["ggi_depth"] = -dz
        if gq is not None:
            gout = (gq[2][0], gq[2][1], gq[2][2] + dz)
            net.attach_to(gout, ("port", gk, gq[4]))
            nout = _unit2(gq[3])
            last, d_last = gout, nout
            ic = next(((k, i) for k, i in enumerate(sc.insts) if i.key == "insp_chamber"), None)
            cp = port(ic[0], "Sanitary", 0) if ic else None
            cq = port(ic[0], "Sanitary", 1) if ic else None
            if cp is not None and cq is not None:
                # out of the interceptor along its outlet, into the chamber along its inlet: the sample is its own
                nci = _unit2(cp[3])
                lc = min(lead, _dist(gout[:2], cp[2][:2]) / 2.0 - 0.5)       # the leads meet at most half way
                a1 = (gout[0] + nout[0] * lc, gout[1] + nout[1] * lc)
                b1 = (cp[2][0] + nci[0] * lc, cp[2][1] + nci[1] * lc)
                seg = _no_inline([gout[:2], a1, b1, cp[2][:2]])
                cpts = fall([(q[0], q[1], 0.0) for q in seg], gout[2], s)
                net.path(cpts, main_dia, "building sewer")
                dzc = cpts[-1][2] - cp[2][2]
                mp.moves[ic[0]] = dzc
                net.attach_to(cpts[-1], ("port", ic[0], cp[4]))
                last = (cq[2][0], cq[2][1], cq[2][2] + dzc)
                net.attach_to(last, ("port", ic[0], cq[4]))
                d_last = _unit2(cq[3])
                mp.data["chamber_depth"] = -dzc
            # the sanitary line joins past it; then the bend toward the sewer, as the waste water is set to go
            jpt = (last[0] + d_last[0] * 24.0, last[1] + d_last[1] * 24.0, last[2] - s * 24.0)
            bend = (last[0] + d_last[0] * 36.0, last[1] + d_last[1] * 36.0, last[2] - s * 36.0)
            ta, ty = _turned(LY.sewer_turn(cfg), 36.0)
            ea, ey = _wall_xy(wall, bend[0], bend[1], W, D)
            eu, ev = _wp(wall, ea + ta, ey + ty, W, D)
            end = (eu, ev, bend[2] - s * 36.0)
            straight = abs(_dot2(_unit2((eu - bend[0], ev - bend[1], 0.0)), d_last) - 1.0) < 1e-3
            net.path([last, jpt, end] if straight else [last, jpt, bend, end], main_dia, "building sewer")
            net.end(end, "open", u"To the building sewer / public main")
            ja, jy = _wall_xy(wall, jpt[0], jpt[1], W, D)
            mp.data["ggi_join"] = (jpt, ja, jy, d_last)
    elif join is not None and "ggi_join" in mp.data:
        jpt, ga, gy, dl = mp.data["ggi_join"]
        # into the outlet line with a wye, at 45 degrees in the direction of flow (IPC 706.3)
        bu, bv = _wp(wall, e_x, gy, W, D)
        q = (bu - jpt[0], bv - jpt[1])
        along_d = _dot2(q, dl)
        sv = _unit2((q[0] - dl[0] * along_d, q[1] - dl[1] * along_d))
        side_d = abs(_dot2(q, sv))                      # how far beside the outlet line the drain comes out
        need = 2.0 * fm + 1.0                           # a 45 needs room for its two fittings
        off = SIDE_IN if side_d - SIDE_IN >= need else side_d      # the 45 straight from it when close
        lat, rise = off, 0.0
        if off < need:                                  # too close beside the line: the wye rolled up, the 45 coming
            off, lat = need, side_d                     # in from above (IPC 706.3), long enough for its fittings
            rise = math.sqrt(need * need - side_d * side_d)
            mp.data.setdefault("rolled", []).append(u"san drain into the outlet line on a rolled wye")
        ent = (jpt[0] + lat * sv[0] - off * dl[0], jpt[1] + lat * sv[1] - off * dl[1])
        ea_, gy = _wall_xy(wall, ent[0], ent[1], W, D)
        z_ent = jpt[2] + s * off * SQ2 + rise
        z1 = z_ent + s * abs(e_x - ea_)
        if z1 > zo - s * (abs(gy) - t_wall):
            z1 = zo - s * (abs(gy) - t_wall)
            mp.notes.append(u"Sanitary drain meets the interceptor outlet line lower than it: check the inverts")
            mp.data["low"] = [u"san drain below the interceptor outlet"]
        # down to the outlet line: a vertical drop outside the wall, or one straight fall when the drop is too short
        # for its two elbows (a bend in slope alone makes no fitting)
        yq = mp.data.get("ggi_co_y", -t_wall) - 14.0     # past the grease line outside the wall, then down
        zq = z_wall + s * yq
        zq2 = z1 + s * (abs(gy) + yq)
        if zq - zq2 >= 2.0 * fm + 0.5 and abs(gy) > abs(yq) + 2.0 * fm:
            net.path(_no_inline([P(e_x, y_s, zs(e_x)), P(e_x, yq, zq), P(e_x, yq, zq2), P(e_x, gy, z1),
                                 (ent[0], ent[1], z_ent), jpt]), main_dia, "building drain")
        else:
            net.path(_no_inline([P(e_x, y_s, zs(e_x)), P(e_x, gy, z1), (ent[0], ent[1], z_ent), jpt]), main_dia,
                     "building drain")
        mp.data.setdefault("joins", []).append((net.key, join.key, jpt))
    else:
        ta, ty = _turned(LY.sewer_turn(cfg), 36.0)
        bend = P(e_x, -(t_wall + 24.0), zo - s * 24.0)
        end = P(e_x + ta, -(t_wall + 24.0) + ty, zo - s * 60.0)
        net.path([out0, bend, end] if ta else [out0, end], main_dia, "building drain")
        net.end(end, "open", u"To the building sewer")


def _vents(mp, vent, sc, cfg, risers, t_wall):
    """Vent risers in the walls up to the header above the ceiling, header around the ring to one VTR."""
    if not risers:
        return
    W, D = sc.W, sc.D
    z = level(mp, "vent")
    drops = []
    for (wall, a, pt, dia, net) in risers:
        u, v, zf = pt
        if a is None:
            a, _y = _wall_xy(wall, u, v, W, D)
        # the riser belongs to the vent net: start at the drain's tee / turn-up point
        drops.append((wall, a, [(u, v, z), (u, v, zf)], dia))
    # VTR: on the ring, 10 ft+ from roof air intakes, nearest the risers' middle
    rg = Ring(W, D, ring_offsets_for(sc, "vent", mp.obstacles, [(d[0], d[1], d[3]) for d in drops], 2.0), LY.walls(sc.cfg, W, D))
    intakes = [i.body for i in sc.insts if i.key in ("mua_unit", "rtu")]
    got = []
    s = 0.0
    while s < rg.P:
        p = rg.pt(s)
        if any(min(abs(s - c), rg.P - abs(s - c)) < 12.0 for c in rg.corners()) or any(
                min(abs(s - j), rg.P - abs(s - j)) < 2.0 * fit_len(2.0) + 1.0
                for j in [rg.s_of(d[0], d[1]) for d in drops]):
            s += 6.0
            continue
        dmin = min([_rect_pt(r, p) for r in intakes] or [999.0])
        tot = sum(abs(((rg.s_of(w, a) - s + rg.P / 2.0) % rg.P) - rg.P / 2.0) for (w, a, _p, _d) in drops)
        c = tot + (0.0 if dmin >= C.INTAKE_SEP else 10000.0 - dmin)
        got.append((c, s))
        s += 6.0
    got.sort()
    best = got[min(mp.tweak.get("vtr", 0), len(got) - 1)][1] if got else rg.P / 8.0
    vu, vv = rg.pt(best)
    roof = mp.roof
    near = min([_rect_pt(r, (vu, vv)) for r in intakes] or [999.0])
    up = 12.0 if near >= C.INTAKE_SEP else max([i.eq.h for i in sc.insts if i.key in ("mua_unit", "rtu")]) + 36.0
    top = (vu, vv, roof + up)
    # source = VTR; ring_net draws source -> ring then the tree; the VTR riser is the "source path"
    w_src = rg.wall_at(best)                           # the wall whose run of the ring the VTR stands on
    a_src, _ = _wall_xy(w_src, vu, vv, W, D)
    ring_net(vent, sc, "vent", z, [top, (vu, vv, z)], w_src, a_src, drops, 2.0, mp.obstacles, mp.slots)
    vent.end(top, "open", u"Vent through roof, {0:g}\" above (IPC {1}); 3\" min through the roof".format(
        up, u"903.1" if up < 13.0 else u"903.5: 3 ft above the air intakes"))
    mp.data["vtr"] = (vu, vv, near, up)


def _rect_pt(r, p):
    du = max(r[0] - p[0], 0.0, p[0] - r[2])
    dv = max(r[1] - p[1], 0.0, p[1] - r[3])
    return math.sqrt(du * du + dv * dv)


# ---------------------------------------------------------------------------
# Domestic water
# ---------------------------------------------------------------------------
def _water(mp, sc, cfg, of, port, t_wall):
    W, D = sc.W, sc.D
    cw = Net("cw", "cw", PIPE, u"Domestic cold water")
    hw = Net("hw", "hw", PIPE, u"Domestic hot water")
    mp.nets += [cw, hw]
    zc = level(mp, "cw")
    zh = level(mp, "hw")
    cdrops, hdrops = [], []
    cload, hload = 0.0, 0.0
    rows = []
    heater_drop = {}
    for k, wh in of("water_heater"):                     # the heater's pipes first: they sit tight under it
        for system, z in (("DomesticHotWater", zh), ("DomesticColdWater", zc), (FS.GAS, level(mp, "gas"))):
            p = port(k, system)
            if p is not None:
                heater_drop[system] = slot_drop(mp, wh.wall, p, z, sc, t_wall, 6.0 if system == FS.GAS else 4.0,
                                                key=(k, system), below=3.5 if system == FS.GAS else 0.0)
    for k, it in of("water_heater", "three_comp", "prep_sink", "dump_sink", "hand_sink", "mop_sink", "ice"):
        for system, lst, z, net in (("DomesticColdWater", cdrops, zc, cw), ("DomesticHotWater", hdrops, zh, hw)):
            p = port(k, system)
            if p is None:
                continue
            if it.key == "water_heater" and system == "DomesticHotWater":
                continue                                  # the heater's outlet is the hot main's source
            wall = it.wall
            path = heater_drop[system] if it.key == "water_heater" else slot_drop(mp, wall, p, z, sc, t_wall,
                                                                                  key=(k, system))
            a, _y = _wall_xy(wall, path[0][0], path[0][1], W, D)
            lst.append((wall, a, path, max(p[1], 0.5) if it.key != "ice" else p[1]))
            net.attach_to(p[2], ("port", k, p[4]))
        f = C.WSFU.get(it.key)
        if f:
            cload += f[0]
            hload += f[1]
            rows.append((it.name, f))
    # the heater's cold inlet carries the hot load
    hgpm = C.wsfu_gpm(hload)
    cgpm = C.wsfu_gpm(cload + hload)
    c_main = C.copper_size(cgpm, C.V_COLD, 0.75)
    h_main = C.copper_size(hgpm, C.V_HOT, 0.75)
    if FS.GAS in heater_drop:
        mp.data["heater_gas_drop"] = heater_drop[FS.GAS]
    mp.data["water"] = {"cw_wsfu": cload, "hw_wsfu": hload, "cw_gpm": cgpm, "hw_gpm": hgpm, "cw_main": c_main,
                        "hw_main": h_main, "rows": rows}
    if cdrops:
        wall = LY.sewer(cfg, W, D, sc.insts)
        gi = of("grease_int")
        L = S.wall_len(wall, W, D)
        a = (gi[0][1].along - gi[0][1].w / 2.0 - 30.0) if gi else L / 2.0
        a = min(max(a + 24.0 * mp.tweak.get("cw_src", 0), 30.0), L - 30.0)
        wu, wv = _wp(wall, a, -(t_wall + 12.0), W, D)
        iu, iv = _wp(wall, a, 0.0, W, D)
        src = [(wu, wv, zc), (iu, iv, zc)]
        ring_net(cw, sc, "cw", zc, src, wall, a, cdrops, c_main, mp.obstacles, mp.slots)
        cw.end((wu, wv, zc), "open", u"From the water service: meter, RPZ backflow preventer, main shutoff")
    whs = of("water_heater")
    if whs and hdrops:
        k, wh = whs[0]
        p = port(k, "DomesticHotWater")
        if p is not None:
            up = list(reversed(heater_drop["DomesticHotWater"]))     # port -> wall -> up
            a, _y = _wall_xy(wh.wall, up[-1][0], up[-1][1], W, D)
            ring_net(hw, sc, "hw", zh, up, wh.wall, a, hdrops, h_main, mp.obstacles, mp.slots)
            hw.attach_to(p[2], ("port", k, p[4]))


# ---------------------------------------------------------------------------
# Gas
# ---------------------------------------------------------------------------
def _gas(mp, sc, cfg, of, port, t_wall):
    """The gas piping. Its sizes follow from its longest run: routed again until it has the room its real sizes need."""
    slots = dict((w, list(v)) for w, v in mp.slots.items())
    jogs = dict((w, list(v)) for w, v in mp.jogs.items())
    nets, notes = list(mp.nets), list(mp.notes)
    dias = (1.5, 1.0, 0.0)
    for _try in range(4):
        mp.slots, mp.jogs = dict((w, list(v)) for w, v in slots.items()), dict((w, list(v)) for w, v in jogs.items())
        mp.nets[:], mp.notes[:] = nets, notes
        got = _gas_once(mp, sc, cfg, of, port, t_wall, dias)
        if got is None or got == dias:
            break
        dias = got


def _gas_once(mp, sc, cfg, of, port, t_wall, dias):
    """dias: (main, cook line, water heater) to leave room for. Returns those the routed piping needs."""
    W, D = sc.W, sc.D
    gas = Net("gas", "gas", PIPE, u"Natural gas")
    mp.nets.append(gas)
    z = level(mp, "gas")
    hood = sc.hood
    cook = [(k, i) for k, i in of(*C.HOT_KEYS) if i.eq.gas and port(k, FS.GAS) is not None]
    drops = []
    loads = []
    zman = 24.0
    under = gas_floor(cfg) and bool(cook)            # the main comes up from below the slab behind the cook line
    if cook:
        wall = cook[0][1].wall
        pp = []
        for k, it in cook:
            p = port(k, FS.GAS)
            a, _y = _wall_xy(wall, p[2][0], p[2][1], W, D)
            pp.append((a, k, it, p))
            loads.append((it.name, it.eq.gas))
        pp.sort(key=lambda t: t[0])
        # the riser's tee, its reducer and the reducing bend over the last appliance; fed from below, the tee is the main's
        tie = FT.tee("gas", max(dias), max(dias), dias[1]) if under else FT.bend("gas", dias[1], dias[1])
        end = FT.bend("gas", max(dias[1], pp[-1][3][1]), min(dias[1], pp[-1][3][1]))
        off = max(6.0, (tie[-1] if tie else 6.0) + (end[0] if end else 4.0) + 0.25)
        a_hi = pp[-1][0] + off
        lo, hi = S.span(wall, W, D)
        if a_hi > hi - 4.0 and pp[0][0] - off >= lo + 4.0:
            pp.reverse()                              # no room at that end of the wall: the riser is at the other
            a_hi = pp[-1][0] - off
        a_hi = slot(mp, wall, max(min(a_hi, hi - 4.0), lo + 4.0), 0.75, fixed=True, zlo=GAS_FLOOR_Z - 1.0 if under else 16.0)
        y = -t_wall / 2.0
        # riser down the wall to the manifold, sediment trap (drip leg) below the manifold tee
        man = [_wp(wall, a, y, W, D) for a, _k, _i, _p in pp]
        ru, rv = _wp(wall, a_hi, y, W, D)
        path = [(ru, rv, z), (ru, rv, zman)]
        mains = [(ru, rv, zman)] + [(m[0], m[1], zman) for m in reversed(man)]
        if not under:
            drops.append((wall, a_hi, path, dias[1], "cook riser"))
        gas.path(mains, 1.0, "manifold")
        if not under:
            gas.path([(ru, rv, zman), (ru, rv, zman - 6.0)], 1.0, "cook riser")
            gas.end((ru, rv, zman - 6.0), "cap", u"Sediment trap (IFGC 408.4)")
        for (a, k, it, p), m in zip(pp, man):
            gas.path([(m[0], m[1], zman), (m[0], m[1], p[2][2]), p[2]], p[1], "appliance")
            gas.attach_to(p[2], ("port", k, p[4]))
            if under:                                 # fed from below: the trap is at each appliance's turn
                gas.path([(m[0], m[1], p[2][2]), (m[0], m[1], p[2][2] - 3.0)], p[1], "appliance")
                gas.end((m[0], m[1], p[2][2] - 3.0), "cap", u"Sediment trap (IFGC 408.4)")
    for k, wh in of("water_heater"):
        p = port(k, FS.GAS)
        if p is None:
            continue
        path = mp.data.get("heater_gas_drop") or slot_drop(mp, wh.wall, p, z, sc, t_wall, 6.0, key=(k, FS.GAS),
                                                           below=3.5)
        a, _y = _wall_xy(wh.wall, path[0][0], path[0][1], W, D)
        # drip leg: the riser goes 3" past the turn toward the heater (IFGC 408.4 minimum), capped
        wu, wv = path[0][0], path[0][1]
        zt = path[1][2]
        gas.path([(wu, wv, zt), (wu, wv, zt - 3.0)], p[1], "heater riser")
        gas.end((wu, wv, zt - 3.0), "cap", u"Sediment trap (IFGC 408.4)")
        drops.append((wh.wall, a, path[:2], max(p[1], dias[2]), "heater riser"))
        gas.path(path[1:], p[1], "appliance")
        gas.attach_to(p[2], ("port", k, p[4]))
        loads.append((wh.name, wh.eq.gas))
    if not loads:
        return
    total = sum(b for _n, b in loads)
    cook_cfh = sum(i.eq.gas for _k, i in cook) / C.GAS_BTU_PER_CF       # not by name: in a model it is the family's
    cfh = total / C.GAS_BTU_PER_CF
    if under:
        w0 = cook[0][1].wall
        wu, wv = _wp(w0, a_hi, -(t_wall + 12.0), W, D)
        z = GAS_FLOOR_Z
        gas.path([(wu, wv, z), (ru, rv, z), (ru, rv, zman)], 1.5, "main")
        gas.end((wu, wv, z), "open", u"From the gas meter below the slab, in a vented sleeve (IFGC 404.8, 404.11)")
        if drops:                                     # the heater's line runs on up behind the hood and over the ceiling
            zc = level(mp, "gas")
            n0 = len(gas.edges)
            ring_net(gas, sc, "gas", zc, [(ru, rv, zman), (ru, rv, zc)], w0, a_hi, drops, max(1.0, dias[2]), mp.obstacles, mp.slots)
            for e in gas.edges[n0:]:
                if e[3] == "main":
                    e[3] = "heater riser"             # it carries the heater only
    else:
        wall = "back" if hood is not None else LY.sewer(cfg, W, D, sc.insts)
        L = S.wall_len(wall, W, D)
        a = (hood.hi + 18.0) if hood is not None else L - 18.0
        a = min(max(a + 24.0 * mp.tweak.get("gas_src", 0), 30.0), L - 30.0)
        wu, wv = _wp(wall, a, -(t_wall + 12.0), W, D)
        iu, iv = _wp(wall, a, 0.0, W, D)
        ring_net(gas, sc, "gas", z, [(wu, wv, z), (iu, iv, z)], wall, a, drops, dias[0], mp.obstacles, mp.slots)
        gas.end((wu, wv, z), "open", u"From the gas meter (regulator, main shutoff)")
    longest = cfg.gas_meter_ft * 12.0 + _longest(gas, gas.node((wu, wv, z)))
    main = C.gas_size(cfh, longest / 12.0, 0.75)
    cook = C.gas_size(cook_cfh, longest / 12.0, 0.75) if cook else 0.0
    wh_cfh = cfh - cook_cfh
    whs = C.gas_size(wh_cfh, longest / 12.0, 0.5) if wh_cfh > 0 else 0.0
    for e in gas.edges:
        if e[3] == "main":
            e[2] = main
        elif e[3] in ("manifold", "cook riser"):
            e[2] = cook
        elif e[3] == "heater riser":
            e[2] = max(e[2], whs)
    mp.data["gas"] = {"btu": total, "cfh": cfh, "longest_ft": longest / 12.0, "main": main, "loads": loads,
                      "cook_cfh": cook_cfh, "cook": cook, "heater": whs}
    return main, cook, whs


def _longest(net, start):
    adj = {}
    for a, b, _d, _r in net.edges:
        w = _dist(net.pts[a], net.pts[b])
        adj.setdefault(a, []).append((b, w))
        adj.setdefault(b, []).append((a, w))
    best = {start: 0.0}
    todo = [start]
    while todo:
        n = todo.pop()
        for m, w in adj.get(n, []):
            if m not in best:
                best[m] = best[n] + w
                todo.append(m)
    return max(best.values()) if best else 0.0


# ---------------------------------------------------------------------------
# Ducts
# ---------------------------------------------------------------------------
def _ducts(mp, sc, cfg, of, port, roof):
    hood = of("hood")
    fans = of("exh_fan")
    if hood and fans:
        hk, h = hood[0]
        collars = [p for p in [port(hk, "ExhaustAir", n) for n in range(4)] if p]
        free = list(fans)
        runs = []
        for hp in collars:                          # each collar straight up to its own fan (one per exhaust unit)
            got = [(fk, port(fk, "ExhaustAir")) for fk, _f in free]
            got = [g for g in got if g[1]]
            if not got:
                break
            fk, fp = min(got, key=lambda g: _dist(hp[2][:2], g[1][2][:2]))
            free = [x for x in free if x[0] != fk]
            ex = Net("exhaust", "exh", DUCT, u"Grease exhaust duct (welded, IMC 506.3)")
            ex.path([hp[2], (hp[2][0], hp[2][1], fp[2][2])], hp[1], "grease duct")
            if _dist(hp[2][:2], fp[2][:2]) > TOL:
                ex.path([(hp[2][0], hp[2][1], fp[2][2]), fp[2]], hp[1], "grease duct")
            ex.attach_to(hp[2], ("port", hk, hp[4]))
            ex.attach_to(fp[2], ("port", fk, fp[4]))
            mp.nets.append(ex)
            runs.append(ex.length())
        if runs:
            mp.data["exhaust_len"] = max(runs)
    mau = of("mua_unit")
    if mau:
        mk, m = mau[0]
        mpt = port(mk, "SupplyAir")
        terms = []
        if cfg.mua_mode == "hood" and hood:
            hp = port(hood[0][0], "SupplyAir")
            if hp:
                terms.append((hood[0][0], hp))
        else:
            for k, d in of("mua"):
                p = port(k, "SupplyAir")
                if p:
                    terms.append((k, p))
        if mpt and terms:
            net = _duct_tree(mp, "mua", "sup", u"Makeup air supply", sc, mpt, mk, terms, level(mp, "mua"),
                             FS.MAU_NECK, [(u, v, r_, -1e9, 1e9) for u, v, r_ in mp.obstacles])
            if net is not None:
                mp.nets.append(net)
    vert = []                                       # the makeup air drop into the hood stands in both layers
    for n in mp.nets:
        if n.key == "mua":
            for a, b, d, r in n.edges:
                pa, pb = n.pts[a], n.pts[b]
                if abs(pa[0] - pb[0]) < TOL and abs(pa[1] - pb[1]) < TOL:
                    vert.append((pa[0], pa[1], d / 2.0, min(pa[2], pb[2]), max(pa[2], pb[2])))
    rtu = of("rtu")
    if rtu:
        rk, r = rtu[0]
        flexes = []
        for key, system, tkey, z, dia, label in (
                ("cool_ret", "ReturnAir", "ret_grille", DUCT_Z["cool_ret"], FS.RTU_RET, u"Cooling return"),
                ("cool_sup", "SupplyAir", "sup_diff", DUCT_Z["cool_sup"], FS.RTU_SUP, u"Cooling supply")):
            rp = port(rk, system)
            terms = [(k, port(k, system)) for k, _t in of(tkey) if port(k, system)]
            if rp and terms:
                avoid = [(u, v, r_, -1e9, 1e9) for u, v, r_ in mp.obstacles] + vert      # (u, v, radius, from z, to z)
                other = port(rk, "SupplyAir") if system == "ReturnAir" else None
                if other:                          # the supply riser passes down through the return's layer
                    avoid.append((other[2][0], other[2][1], other[1] / 2.0, level(mp, "cool_sup"), other[2][2]))
                avoid += flexes                    # the return's flex drops pass down through the supply layer
                net = _duct_tree(mp, key, "sup" if system == "SupplyAir" else "ret", label, sc, rp, rk, terms,
                                 level(mp, key), dia, avoid)
                if net is None:
                    continue
                for a, b, d, r in net.edges:
                    if r == "flex":
                        pa, pb = net.pts[a], net.pts[b]
                        for t in (0.0, 0.25, 0.5, 0.75, 1.0):
                            fz = pa[2] + (pb[2] - pa[2]) * t
                            flexes.append((pa[0] + (pb[0] - pa[0]) * t, pa[1] + (pb[1] - pa[1]) * t, d / 2.0 + 0.5,
                                           fz - d / 2.0, fz + d / 2.0))
                mp.nets.append(net)


def _tap_groups(terms, along_u, dia, c):
    """Terminals in one column on one side of the main line c: the farthest keeps its own branch, the nearer ones are
    tapped off it (a takeoff and a flex) where the branch has room. Returns (terminals with a branch,
    {terminal index: [(tap point along the branch, terminal)]}); ({}) when there is nothing to share."""
    room = dia + 5.0                                # the takeoff clear of the tee on the main and of the branch end
    cols = []
    for k, p in terms:
        ta, tb = (p[2][0], p[2][1]) if along_u else (p[2][1], p[2][0])
        side = 1.0 if tb >= c else -1.0
        for col in cols:
            if abs(col[0] - ta) < 0.5 and col[1] == side:
                col[2].append((abs(tb - c), tb, k, p))
                break
        else:
            cols.append((ta, side, [(abs(tb - c), tb, k, p)]))
    keep, taps = [], {}
    for _ta, side, grp in cols:
        grp.sort(key=lambda g: g[0])
        far = grp[-1]
        keep.append((far[2], far[3]))
        for dn, tb, k, p in grp[:-1]:
            lo, hi = room, far[0] - room
            if hi < lo:
                keep.append((k, p))                 # no room on the branch: its own
                continue
            taps.setdefault(far[2], []).append((c + side * min(max(dn, lo), hi), (k, p)))
    return keep, taps


def _duct_route(net, sc, src, sk, terms, z, dia, along_u, c, e_a, taps=None):
    """One duct layout: unit riser, lead to the spine at e_a, spine on line c, a branch square off it toward each
    terminal (one diameter long at least), flex down to the neck. taps: {terminal index: [(along the branch,
    terminal)]} fed by a takeoff and a flex off that terminal's branch (_tap_groups)."""
    su, sv, sz = src[2]
    s_a = su if along_u else sv
    s_b = sv if along_u else su

    def P(a, b):
        return (a, b, z) if along_u else (b, a, z)
    first = (su, sv, z)
    net.path([src[2], first], dia, "riser")
    net.attach_to(src[2], ("port", sk, src[4]))
    lead = [first]
    if abs(e_a - s_a) > TOL:
        lead.append(P(e_a, s_b))
    if abs(s_b - c) > TOL:
        lead.append(P(e_a, c))
    if len(lead) > 1:
        net.path(lead, dia, "main")
    stops = [j[0] for j in _junctions(terms, along_u, dia)]
    net.path([P(a, c) for a in sorted(set(stops + [e_a]))], dia, "main")
    for ja, ta, tb, k, p in _junctions(terms, along_u, dia):
        tu, tv, tz = p[2]
        bl = fit_len(dia, DUCT) + 1.0               # room for the elbow at the main's end
        if abs(tb - c) >= bl:
            end = P(ja, tb)
        else:                                       # the terminal close beside the main: the flex comes back to it
            end = P(ja, c + (bl if tb >= c else -bl))
        mine = sorted((taps or {}).get(k, []), key=lambda t: abs(t[0] - c))
        net.path([P(ja, c)] + [P(ja, b) for b, _t in mine] + [end], dia, "branch")
        net.path([end, (tu, tv, tz)], p[1], "flex")
        net.attach_to((tu, tv, tz), ("port", k, p[4]))
        for b, (k2, p2) in mine:                    # a takeoff off the branch, a flex to the terminal
            net.path([P(ja, b), p2[2]], p2[1], "flex")
            net.attach_to(p2[2], ("port", k2, p2[4]))
    return net


def _route_len(jt, z, dia, s_a, s_b, c, e_a):
    """Length of _duct_route's layout without building it (less the unit's riser, the same for all): good to an inch."""
    stops = [j[0] for j in jt] + [e_a]
    out = abs(e_a - s_a) + abs(s_b - c) + max(stops) - min(stops)
    bl = fit_len(dia, DUCT) + 1.0
    for ja, ta, tb, _k, p in jt:
        b = tb if abs(tb - c) >= bl else c + (bl if tb >= c else -bl)
        dz = p[2][2] - z
        out += abs(b - c) + math.sqrt((ja - ta) ** 2 + (b - tb) ** 2 + dz * dz)
    return out


def _junctions(terms, along_u, dia):
    gap = 1.6 * dia + 3.0                           # tee to tee (or tee to the elbow at the end)
    jt = []
    for k, p in sorted(terms, key=lambda t: t[1][2][0] if along_u else t[1][2][1]):
        ta, tb = (p[2][0], p[2][1]) if along_u else (p[2][1], p[2][0])
        ja = ta
        if jt and ja - jt[-1][0] < gap:
            ja = jt[-1][0] + gap
        jt.append((ja, ta, tb, k, p))
    return jt


def _duct_tree(mp, key, system, label, sc, src, sk, terms, z, dia, avoid=()):
    """Try spine directions, spine lines and entry points; keep the layout with the fewest clashes (against the
    ducts already planned and the vertical risers in `avoid`), then the shortest."""
    best = _duct_search(mp, key, system, label, sc, src, sk, terms, z, dia, avoid, False)
    if best is not None and best[0][0]:             # clashes left: terminals in one column share a branch (taps)
        for tap, fine in ((True, False), (False, True), (True, True)):       # then the main at a short branch from each
            alt = _duct_search(mp, key, system, label, sc, src, sk, terms, z, dia, avoid, tap, fine) if best[0][0] else None
            if alt is not None and alt[0][0] < best[0][0]:
                best = alt
    if best is None:
        return None
    return best[1]


def _duct_search(mp, key, system, label, sc, src, sk, terms, z, dia, avoid, tap, fine=False):
    """_duct_tree's search: ((clashes, length, order), net) of the best layout; with `tap`, only layouts where
    terminals share a branch; `fine`: the main also where a terminal's branch is as short as its fittings allow."""
    W, D = sc.W, sc.D
    su, sv = src[2][0], src[2][1]
    tries = []
    for along_u in ((W >= D), (W < D)):
        span = D if along_u else W
        alen = W if along_u else D
        s_a, s_b = (su, sv) if along_u else (sv, su)
        jt = _junctions(terms, along_u, dia)
        stops = [j[0] for j in jt]
        tbs = [j[2] for j in jt]
        gap = 1.6 * dia + 3.0
        eas = []
        for k in range(0, 40):
            for sg in (1.0, -1.0):
                ce = s_a + sg * k * gap / 4.0
                if dia <= ce <= alen - dia and all(abs(ce - a) >= gap for a in stops) and ce not in eas:
                    eas.append(ce)
            if len(eas) >= 16:
                break
        if not eas:                                 # terminals on a ceiling grid may leave no gap: in at a tee (a cross)
            eas = sorted(set([a for a in stops if dia <= a <= alen - dia]), key=lambda a: abs(a - s_a))[:8]
        cands = set([s_b])
        for b in tbs + [s_b] + [(q[0] if not along_u else q[1]) for q in avoid]:
            for d in (0.0, 0.5, -0.5, 1.0, -1.0, 1.5, -1.5, 2.0, -2.0):
                cands.add(b + d * gap)
        if fine:
            for b in tbs + [(q[0] if not along_u else q[1]) for q in avoid]:
                for d in (fit_len(dia, DUCT) + 1.0, dia + 1.5, 1.25 * gap):
                    cands.update((b + d, b - d))
            cands.update((dia / 2.0 + 1.0, span - dia / 2.0 - 1.0))
        st = sorted(set(tbs))
        for b0, b1 in zip(st, st[1:]):              # between two rows of terminals
            cands.add((b0 + b1) / 2.0)
        side = dia / 2.0 + 1.0 if fine else dia      # along the wall, 1" off its face
        cands = [c for c in sorted(cands) if side <= c <= span - side]
        for c in cands:
            tp = None
            jc = jt
            if tap:
                keep, tp = _tap_groups(terms, along_u, dia, c)
                if not tp:
                    continue
                jc = _junctions(keep, along_u, dia)
            for e_a in eas:
                if 0.0 < abs(e_a - s_a) < dia + 1.0 or 0.0 < abs(s_b - c) < dia + 1.0:
                    continue
                if tap and not all(abs(e_a - j[0]) >= gap for j in jc):
                    continue
                tries.append((_route_len(jc, z, dia, s_a, s_b, c, e_a), len(tries), along_u, c, e_a, tp))
    planned = [(n.pts[a], n.pts[b], d, _box(n.pts[a], n.pts[b], d / 2.0)) for n in mp.nets if n.kind == DUCT
               for a, b, d, _r in n.edges]
    best = None                                     # ((clashes, length, order), net): shortest first, so the first
    for about, order, along_u, c, e_a, tp in sorted(tries, key=lambda t: t[:2]):     # clean ones end the search
        if best is not None and best[0][0] == 0 and about > best[0][1] + 1.0:
            break
        net = _duct_route(Net(key, system, DUCT, label), sc, src, sk,
                          [t for t in terms if not tp or not any(t[0] == q[0] for v in tp.values() for _b, q in v)],
                          z, dia, along_u, c, e_a, tp)
        ln = net.length()
        lim = None if best is None else best[0][0] + (1 if (ln, order) < best[0][1:] else 0)
        if lim == 0:
            continue
        score = (_duct_clashes(planned, net, avoid, lim), ln, order)
        if best is None or score < best[0]:
            best = (score, net)
    return best


def _duct_clashes(planned, net, avoid, limit=None):
    """Clashes of a candidate duct layout: with the ducts already planned [(p, q, dia, box)], with itself (away from
    its fittings), with the vertical risers in `avoid`; and too-short pieces. Stops counting at `limit`."""
    if limit is None:
        limit = 1e9
    pts = net.pts
    mine = [(pts[a], pts[b], d, r, a, b, _box(pts[a], pts[b], d / 2.0)) for a, b, d, r in net.edges]
    bad = 0
    necks = [(pts[n], d) for n in net.attach for a, b, d, r in net.edges if r == "flex" and n in (a, b)]
    for p, q, d, r, _a, _b, _bx in mine:
        if r == "main":
            for t, dn in necks:                     # a main over a terminal would sit on its neck
                if min(p[2], q[2]) - d / 2.0 > t[2] + 4.0:
                    continue                        # it passes well above
                if _plan_dist(t[0], t[1], p, q) < (d + dn) / 2.0 - 1.0:       # flex gives an inch
                    bad += 1
    for i, (p, q, d, r, a, b, bx) in enumerate(mine):
        if bad >= limit:
            return bad
        x0, y0, z0, x1, y1, z1 = bx[0] - 0.5, bx[1] - 0.5, bx[2] - 0.5, bx[3] + 0.5, bx[4] + 0.5, bx[5] + 0.5
        for p2, q2, d2, o in planned:
            if x0 <= o[3] and o[0] <= x1 and y0 <= o[4] and o[1] <= y1 and z0 <= o[5] and o[2] <= z1 and \
                    _seg_dist(p, q, p2, q2) < (d + d2) / 2.0:
                bad += 1
        for p2, q2, d2, r2, a2, b2, o in mine[i + 1:]:
            if x0 <= o[3] and o[0] <= x1 and y0 <= o[4] and o[1] <= y1 and z0 <= o[5] and o[2] <= z1 and \
                    a2 != a and a2 != b and b2 != a and b2 != b and \
                    _seg_dist(p, q, p2, q2) < (d + d2) / 2.0 - (1.0 if "flex" in (r, r2) else 0.5):
                bad += 1
        if r == "riser":
            continue
        for u, v, rr, za, zb in avoid:
            pad = rr + 1.0
            if z0 <= zb and za <= z1 and x0 - pad <= u <= x1 + pad and y0 - pad <= v <= y1 + pad and _plan_dist(u, v, p, q) < d / 2.0 + pad:
                bad += 1
    if bad >= limit:
        return bad

    class _One(object):
        nets = [net]
    return bad + 3 * len(problems(_One, clash=False, kinds=(DUCT,)))     # short pieces, crossings, >3 meeting


def _plan_dist(u, v, p, q):
    """Distance in plan from (u, v) to the segment pq."""
    dx, dy = q[0] - p[0], q[1] - p[1]
    e = dx * dx + dy * dy
    t = max(0.0, min(1.0, ((u - p[0]) * dx + (v - p[1]) * dy) / e)) if e > 1e-12 else 0.0
    x, y = p[0] + dx * t - u, p[1] + dy * t - v
    return math.sqrt(x * x + y * y)


# ---------------------------------------------------------------------------
# Geometry check (offline tests and the builder's notes)
# ---------------------------------------------------------------------------
def merged(mp, kind):
    """All nets of a kind as one graph by point: [(p)], [(a, b, dia, role, net_key)] - pipes of different systems
    meet (a vent on a drain, the hand sink drain on the interceptor outlet)."""
    pts, edges = [], []
    look, cells = {}, {}
    tol = TOL * 2

    def node(p):
        x, y, z = p
        key = (int(round(x * 4)), int(round(y * 4)), int(round(z * 4)))
        got = look.get(key)
        if got is not None:
            return got
        near = []                                   # points in the 1" cells it touches
        for cx in set((math.floor(x - tol), math.floor(x + tol))):
            for cy in set((math.floor(y - tol), math.floor(y + tol))):
                for cz in set((math.floor(z - tol), math.floor(z + tol))):
                    near += cells.get((cx, cy, cz), ())
        near = [i for i in near if _dist(p, pts[i]) < tol]
        if near:
            i = min(near)
        else:
            i = len(pts)
            pts.append(p)
            cells.setdefault((math.floor(x), math.floor(y), math.floor(z)), []).append(i)
        look[key] = i
        return i
    for n in mp.nets:
        if n.kind != kind:
            continue
        for a, b, d, r in n.edges:
            edges.append((node(n.pts[a]), node(n.pts[b]), d, r, n.key))
    return pts, edges


def _unit2(d):
    """Plan unit vector of a direction (u, v[, z])."""
    n = math.hypot(d[0], d[1]) or 1.0
    return (d[0] / n, d[1] / n)


def _dot2(a, b):
    return a[0] * b[0] + a[1] * b[1]


def _no_inline(pts):
    """Plan points without repeats and without the ones in line with their neighbours (no fitting there)."""
    out = []
    for p in pts:
        if out and _dist(out[-1][:2], p[:2]) < TOL:
            continue
        if len(out) >= 2:
            a, b = out[-2], out[-1]
            u, v = _unit2((b[0] - a[0], b[1] - a[1])), _unit2((p[0] - b[0], p[1] - b[1]))
            if _dot2(u, v) > 1.0 - 1e-6:
                out[-1] = p
                continue
        out.append(p)
    return out


def _unit(p, q):
    x, y, z = q[0] - p[0], q[1] - p[1], q[2] - p[2]
    L = math.sqrt(x * x + y * y + z * z) or 1.0
    return (x / L, y / L, z / L)


def _dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _seg_dist(p1, q1, p2, q2):
    """Smallest distance between segments p1q1 and p2q2 (3D)."""
    d1 = (q1[0] - p1[0], q1[1] - p1[1], q1[2] - p1[2])
    d2 = (q2[0] - p2[0], q2[1] - p2[1], q2[2] - p2[2])
    r = (p1[0] - p2[0], p1[1] - p2[1], p1[2] - p2[2])
    a = d1[0] * d1[0] + d1[1] * d1[1] + d1[2] * d1[2]
    e = d2[0] * d2[0] + d2[1] * d2[1] + d2[2] * d2[2]
    f = d2[0] * r[0] + d2[1] * r[1] + d2[2] * r[2]
    eps = 1e-12
    if a <= eps and e <= eps:
        s = t = 0.0
    elif a <= eps:
        s, t = 0.0, max(0.0, min(1.0, f / e))
    else:
        c = d1[0] * r[0] + d1[1] * r[1] + d1[2] * r[2]
        if e <= eps:
            t, s = 0.0, max(0.0, min(1.0, -c / a))
        else:
            b = d1[0] * d2[0] + d1[1] * d2[1] + d1[2] * d2[2]
            den = a * e - b * b
            s = max(0.0, min(1.0, (b * f - c * e) / den)) if den > eps else 0.0
            t = (b * s + f) / e
            if t < 0.0:
                t, s = 0.0, max(0.0, min(1.0, -c / a))
            elif t > 1.0:
                t, s = 1.0, max(0.0, min(1.0, (b - c) / a))
    x = (p1[0] + d1[0] * s - p2[0] - d2[0] * t, p1[1] + d1[1] * s - p2[1] - d2[1] * t,
         p1[2] + d1[2] * s - p2[2] - d2[2] * t)
    return math.sqrt(x[0] * x[0] + x[1] * x[1] + x[2] * x[2])


def _box(p, q, pad):
    return (min(p[0], q[0]) - pad, min(p[1], q[1]) - pad, min(p[2], q[2]) - pad,
            max(p[0], q[0]) + pad, max(p[1], q[1]) + pad, max(p[2], q[2]) + pad)


def _meeting(boxes):
    """Pairs (i, j), i < j, of boxes that meet, in order (swept along u)."""
    out, live = [], []
    for i in sorted(range(len(boxes)), key=lambda k: boxes[k][0]):
        a = boxes[i]
        x0, y0, z0, y1, z1 = a[0], a[1], a[2], a[4], a[5]
        live = [j for j in live if boxes[j][3] >= x0]
        for j in live:
            b = boxes[j]
            if y0 <= b[4] and b[1] <= y1 and z0 <= b[5] and b[2] <= z1:
                out.append((i, j) if i < j else (j, i))
        live.append(i)
    out.sort()
    return out


def _pipe_takes(pts, edges, adj, n):
    """{edge: inches of it the fitting at node n takes}, from the measured lengths (fittings.py), joined as the builder joins
    them; None when that fitting was not measured."""
    es = adj[n]
    if len(es) < 2 or len(es) > 3:
        return {}                                                           # problems() tells four pipes at a point
    u = dict((i, _unit(pts[n], pts[edges[i][1] if edges[i][0] == n else edges[i][0]])) for i in es)
    dia = lambda i: edges[i][2]
    net = edges[es[0]][4]
    if len(es) == 2:
        i, j = sorted(es, key=lambda e: -dia(e))
        dot = _dot(u[i], u[j])
        if dot < -0.999:
            got = FT.straight(net, dia(i), dia(j))
        else:
            got = FT.bend(net, dia(i), dia(j), 180.0 - math.degrees(math.acos(max(-1.0, min(1.0, dot)))))
        return None if got is None else {i: got[0], j: got[1]}
    for i, j, k in ((es[0], es[1], es[2]), (es[0], es[2], es[1]), (es[1], es[2], es[0])):
        if _dot(u[i], u[j]) < -0.97:
            break
    else:
        return {}                                                           # problems() tells: no straight run
    drain = all([edges[e][4] in ("grease", "san", "indirect") for e in es])
    up, dn = (i, j) if u[i][2] > u[j][2] else (j, i)
    if drain and abs(dia(up) - dia(dn)) < 0.01 and 0.6 < _dot(u[k], u[up]) < 0.8:
        got = FT.wye(dia(up), dia(k))
        return None if got is None else {up: got[0], dn: got[1], k: got[2]}
    if not (drain and abs(dia(i) - dia(j)) < 0.01):
        up, dn = (i, j) if dia(i) >= dia(j) else (j, i)
    got = FT.tee(net, dia(up), dia(dn), dia(k))
    if got is None:
        return None
    out = {up: got[0], dn: got[1], k: got[2]}
    if abs(dia(i) - dia(j)) < 0.01 and (not drain or abs(u[i][2] - u[j][2]) < 0.001):
        out[i] = out[j] = max(got[0], got[1])                               # either way round
    return out


def short_pipes(pts, edges):
    """Pipes shorter than the fittings at their ends take, and fittings nobody measured: ([(edge, length, needed)],
    [node]). A pipe is one piece as the builder draws it: straight on through a point where nothing joins."""
    adj = {}
    for i, e in enumerate(edges):
        if e[0] != e[1]:
            adj.setdefault(e[0], []).append(i)
            adj.setdefault(e[1], []).append(i)

    def through(n):
        es = adj[n]
        if len(es) != 2 or abs(edges[es[0]][2] - edges[es[1]][2]) > 0.01 or edges[es[0]][4] != edges[es[1]][4]:
            return False
        a, b = [edges[i][1] if edges[i][0] == n else edges[i][0] for i in es]
        return _dot(_unit(pts[n], pts[a]), _unit(pts[n], pts[b])) < -0.999
    takes, unknown = {}, []
    for n in adj:
        if not through(n):
            t = _pipe_takes(pts, edges, adj, n)
            if t is None:
                unknown.append(n)
            for i, x in (t or {}).items():
                takes[(n, i)] = x
    out, seen = [], set()
    for i, e in enumerate(edges):
        if e[0] == e[1] or i in seen:
            continue
        seen.add(i)
        L, need = _dist(pts[e[0]], pts[e[1]]), 0.0
        for n in e[:2]:
            j = i
            while through(n):
                j = [k for k in adj[n] if k != j][0]
                if j in seen:
                    break                                                   # round in a circle
                seen.add(j)
                L += _dist(pts[edges[j][0]], pts[edges[j][1]])
                n = edges[j][1] if edges[j][0] == n else edges[j][0]
            need += takes.get((n, j), 0.0)
        if need > 0 and L < need - 0.05:                                    # ends that just touch are joined (heal)
            out.append((i, L, need))
    return out, unknown


def short_edges(pts, edges, kind):
    """Ducts (a, b, dia, role) shorter than the fittings at their ends take: [(index, length, needed)]. An elbow takes
    fit_len, a tee 0.6 dia, a reducer three quarters of a diameter; a flex duct joins a duct end with no fitting. Pipes:
    short_pipes."""
    if kind == PIPE:
        return short_pipes(pts, edges)[0]
    adj = {}
    for i, e in enumerate(edges):
        a, b, d, r = e[:4]
        if a != b and r != "flex":
            adj.setdefault(a, []).append(i)
            adj.setdefault(b, []).append(i)

    def alloc(n, i):
        es = adj.get(n, [])
        d = edges[i][2]
        if len(es) < 2:
            return 0.0
        if len(es) == 2:
            o = edges[es[0] if es[1] == i else es[1]]
            u1 = _unit(pts[n], pts[edges[i][1] if edges[i][0] == n else edges[i][0]])
            u2 = _unit(pts[n], pts[o[1] if o[0] == n else o[0]])
            if _dot(u1, u2) < -0.97:              # straight: a union or a transition
                return 0.0 if abs(o[2] - d) < 0.01 else 0.75 * max(d, o[2])
            return fit_len(d, kind)                                         # elbow
        return 0.6 * d + 1.0                                                # tee
    out = []
    for i, e in enumerate(edges):
        a, b, d, r = e[:4]
        if r == "flex" or a == b:
            continue
        need = alloc(a, i) + alloc(b, i)
        L = _dist(pts[a], pts[b])
        if need > 0 and L < need - 0.1:
            out.append((i, L, need))
    return out


def cleanouts(mp, keys=("grease", "san"), access=()):
    """Cleanouts on the horizontal drains (IPC 708.1.1, 708.1.4): {net key: {"n": how many, "far": the most developed
    length (in) from a point of the horizontal drain to a cleanout, "bend": the most from a change of direction over
    45 degrees to one, "where": that bend}}. access: scene indices whose connectors are access points too (the
    interceptor's and the sampling chamber's manholes)."""
    import heapq
    out = {}
    seen = {}                                       # net key -> {node: developed length to a cleanout}
    nets = [n for n in mp.nets if n.key in keys and n.kind == PIPE]
    joins = mp.data.get("joins", [])
    nets.sort(key=lambda n: [j[0] for j in joins].count(n.key))     # a net others join first
    for n in nets:
        cos = [i for i, k in n.ends.items() if k == "cap"]
        acc = [i for i, refs in n.attach.items() if any([r[0] == "port" and r[1] in access for r in refs])]
        if not n.edges:
            continue
        adj = {}
        for a, b, _d, _r in [e[:4] for e in n.edges]:
            w = _dist(n.pts[a], n.pts[b])
            adj.setdefault(a, []).append((b, w))
            adj.setdefault(b, []).append((a, w))
        dist = dict((c, 0.0) for c in cos + acc)
        for src, dst, jp in joins:                  # where it joins another drain: that drain's cleanouts serve it
            if src == n.key and dst in seen:
                o = [m for m in mp.nets if m.key == dst][0]
                k = o.node(jp) if any([_dist(jp, q_) < 0.1 for q_ in o.pts]) else None
                i = n.node(jp) if any([_dist(jp, q_) < 0.1 for q_ in n.pts]) else None
                if k is not None and i is not None and k in seen[dst]:
                    dist[i] = min(dist.get(i, 1e18), seen[dst][k])
        q = [(d_, c) for c, d_ in dist.items()]
        heapq.heapify(q)
        while q:
            d, u = heapq.heappop(q)
            if d > dist.get(u, 1e18):
                continue
            for v, w in adj.get(u, []):
                if d + w < dist.get(v, 1e18):
                    dist[v] = d + w
                    heapq.heappush(q, (d + w, v))

        def level(e):
            a, b = n.pts[e[0]], n.pts[e[1]]
            return abs(a[2] - b[2]) < 0.5 * math.hypot(a[0] - b[0], a[1] - b[1])
        hz = [e for e in n.edges if level(e) and e[3] not in ("branch", "trap arm", "cleanout", "indirect")]
        nodes = set([e[0] for e in hz] + [e[1] for e in hz])
        far = max([dist.get(i, 1e9) for i in nodes] or [0.0])
        bend, where = 0.0, None
        for i in nodes:
            es = [e for e in hz if i in (e[0], e[1])]
            if len(es) != 2:
                continue
            ds = []
            for e in es:
                o = n.pts[e[1] if e[0] == i else e[0]]
                ds.append(_unit2((o[0] - n.pts[i][0], o[1] - n.pts[i][1])))
            if _dot2(ds[0], ds[1]) > -0.7072 and dist.get(i, 1e9) > bend:
                bend, where = dist.get(i, 1e9), n.pts[i]
        seen[n.key] = dist
        out[n.key] = {"n": len(cos), "far": far, "bend": bend, "where": where, "label": n.label}
    return out


def _trap_clashes(mp, pts, edges, adj):
    """Pipes running into a P-trap's body (inlet down to its bend, across to the outlet), not the pipes it joins."""
    out = []
    for dv in mp.devices:
        ports = [S.local_to_room(dv.base, *pr[2]) for pr in dv.ports if pr[0] == "Sanitary"]
        if len(ports) < 2:
            continue
        dia = max(pr[1] for pr in dv.ports)
        top, outl = ports[0], ports[1]
        bend = (top[0], top[1], outl[2])
        segs = [(top, bend), (bend, outl)]
        mine = set()
        for n, q in enumerate(pts):
            if n in adj and min(_dist(q, top), _dist(q, outl)) < 0.6:
                for i in adj[n]:
                    mine.add(i)
                    for m in (edges[i][0], edges[i][1]):
                        mine.update(adj.get(m, ()))
        for i, (a, b, d, r, k) in enumerate(edges):
            if a == b or i in mine:
                continue
            for p, q in segs:
                if _seg_dist(p, q, pts[a], pts[b]) - (d + dia) / 2.0 - 0.5 < 0:
                    out.append(u"pipe clash: %s %s / P-trap at %s" % (k, r, _fmt(top)))
                    break
    return out


def problems(mp, clash=True, kinds=(PIPE, DUCT), limit=None):
    """What the builder could not make or what runs into something, as text. Stops once `limit` are found."""
    out = []
    for kind in kinds:
        pts, edges = merged(mp, kind)
        adj = {}
        for i, (a, b, d, r, k) in enumerate(edges):
            if a == b:
                out.append(u"%s %s: zero-length %s" % (kind, k, r))
                continue
            adj.setdefault(a, []).append(i)
            adj.setdefault(b, []).append(i)
        for n, es in adj.items():
            dirs = []
            for i in es:
                a, b = edges[i][0], edges[i][1]
                dirs.append(_unit(pts[n], pts[b if a == n else a]))
            if len(es) > 3:
                out.append(u"%s: %d pipes meet at %s (%s)" % (kind, len(es), _fmt(pts[n]),
                                                              sorted(set(edges[i][4] for i in es))))
            elif len(es) == 3:
                pairs = [(i, j) for i in range(3) for j in range(i + 1, 3)
                         if _dot(dirs[i], dirs[j]) < -0.97]
                if not pairs:
                    out.append(u"%s: tee without a straight run at %s (%s)" % (kind, _fmt(pts[n]),
                                                                             [edges[i][3] for i in es]))
            elif len(es) == 2 and not any(edges[i][3] == "flex" for i in es):
                if _dot(dirs[0], dirs[1]) > 0.5:
                    out.append(u"%s: %s pipe doubles back at %s (%s)" % (kind, edges[es[0]][4], _fmt(pts[n]),
                                                                       [edges[i][3] for i in es]))
        # a node in the middle of another edge (should be split into a tee)
        for i, (a, b, d, r, k) in enumerate(edges):
            if a == b or r == "flex":
                continue
            x0, y0, z0, x1, y1, z1 = _box(pts[a], pts[b], 0.2)
            for n in adj:
                q = pts[n]
                if x0 <= q[0] <= x1 and y0 <= q[1] <= y1 and z0 <= q[2] <= z1 and n != a and n != b and \
                        _seg_dist(q, q, pts[a], pts[b]) < 0.1:
                    out.append(u"%s: %s %s passes through a joint at %s" % (kind, k, r, _fmt(pts[n])))
        # room for the fittings at both ends
        if kind == PIPE:
            short, unknown = short_pipes(pts, edges)
            for n in unknown:
                out.append(u"%s: %s fitting %s at %s: its length was not measured, so its room is not checked" % (
                    kind, edges[adj[n][0]][4], u" x ".join(["%g\"" % edges[i][2] for i in adj[n]]), _fmt(pts[n])))
        else:
            short = short_edges(pts, edges, kind)
        for i, L, need in short:
            a, b, d, r, k = edges[i]
            out.append(u"%s: %s %s only %.1f\" between fittings at %s, which need %.1f\"" % (kind, k, r, L, _fmt(pts[a]), need))
        if not clash:
            continue
        if limit is not None and len(out) >= limit:
            return out
        near = {}

        def joined(i, j):
            """Edge j meets edge i, or one piece lies between them. A flex only where they meet: it must not go up
            through the main its branch comes from, to a diffuser under it."""
            if "flex" in (edges[i][3], edges[j][3]):
                return j in adj.get(edges[i][0], []) or j in adj.get(edges[i][1], [])
            if i not in near:
                n1 = set(adj.get(edges[i][0], []) + adj.get(edges[i][1], []))
                n2 = set(n1)
                for m in n1:
                    n2.update(adj.get(edges[m][0], ()))
                    n2.update(adj.get(edges[m][1], ()))
                near[i] = n2
            return j in near[i]
        boxes = [_box(pts[e[0]], pts[e[1]], e[2] / 2.0 + 0.5) for e in edges]
        for i, j in _meeting(boxes):
            a1, b1, d1, r1, k1 = edges[i]
            a2, b2, d2, r2, k2 = edges[j]
            if a1 == b1 or a2 == b2 or joined(i, j):
                continue
            gap = _seg_dist(pts[a1], pts[b1], pts[a2], pts[b2]) - (d1 + d2) / 2.0 - (0.5 if kind == PIPE else 0)
            if k1 == k2 and "flex" in (r1, r2):
                gap += 1.0                          # flex gives an inch
            if gap < 0:
                out.append(u"%s clash: %s %s / %s %s at %s (%.1f\")" % (kind, k1, r1, k2, r2, _fmt(pts[a1]), gap))
                if limit is not None and len(out) >= limit:
                    return out
        if kind == PIPE:
            for msg in _trap_clashes(mp, pts, edges, adj):
                out.append(msg)
                if limit is not None and len(out) >= limit:
                    return out
    return out


def _fmt(p):
    return u"(%.1f, %.1f, %.1f)" % tuple(p)
