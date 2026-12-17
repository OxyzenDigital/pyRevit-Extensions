# -*- coding: utf-8 -*-
"""The basic MEP rough-in of a row of restrooms, planned so that nothing in it collides. (Pure Python, inches.)

Every system is a comb: one straight main that ends at its cut-off point, and one branch from the main to each
fixture's connection point on the wall, floor or ceiling. Coordinates are the row's: a along the wet wall, p into the
room from the finished wet wall (negative: inside the wall), z above the floor.

  san   drain main under the floor, falling to the cut-off; each fixture drops, then runs level-ish across to it
  cw    cold main above the ceiling, straight over the wet wall
  hw    hot main above the ceiling, beside it and lower
  exh / sup   ducts above the ceiling
  el    conduit stub-ups from the wall boxes to above the ceiling (no main)

solve() places the systems one after the other. Each tries its main positions (the stored cut-off's line first, so an
update keeps it) and, per branch, the straight way first, then ways round; a way is taken only when it is clear of
everything placed before. What finds no clear way is reported and not drawn: nothing is ever drawn through another."""

import math

from odishared import flow as FL

SYSTEMS = ("san", "exh", "sup", "hw", "cw")
LABEL = {"san": u"Drain", "cw": u"Cold water", "hw": u"Hot water", "exh": u"Exhaust duct", "sup": u"Supply duct",
         "el": u"Conduit stub-ups"}
KIND = {"san": "pipe", "cw": "pipe", "hw": "pipe", "exh": "duct", "sup": "duct", "el": "conduit"}
INSULATION = {"cw": 1.0, "hw": 1.0}             # in: room kept round water pipes for their insulation
HUB = {"san": 0.3, "cw": 0.15, "hw": 0.15, "pr": 0.15, "exh": 0.25, "sup": 0.25, "el": 0.1}   # a fitting is fatter than its pipe
GAP = 0.25                                      # in: least air between two finished surfaces
SQUARE = 0.05                                    # a direction this near square to the row points to neither end


def row_exit(flow, along, across, lead=(), default="hi"):
    """flow.Exit of the waste water's direction in the model for a row: the end it leaves from and the turn after it.
    The compass is clicked one step at a time (south, then west: south first, then west): a direction square to the
    row points to neither end, so the latest earlier one that does (lead, latest first) picks the end, else default;
    the leg then turns toward the direction."""
    a, b = FL.local(flow, along, across)
    if abs(a) >= SQUARE:
        return FL.row_outlet(flow, along, across)
    side = default or "hi"
    for w in lead or ():
        la = FL.local(w, along, across)[0]
        if abs(la) >= SQUARE:
            side = "hi" if la > 0.0 else "lo"
            break
    k = 1.0 if side == "hi" else -1.0
    turn, off = FL.snap_turn(math.degrees(math.atan2(b * k, a * k)))
    return FL.Exit(side, turn * k, off)


def outlet_side(flow, along, across, default="hi", lead=()):
    """The end of the row ('hi' / 'lo') the systems leave from for the waste water's direction in the model (None:
    default). Square to the row: the earlier direction that points to an end (row_exit), else default."""
    if flow is None:
        return default or "hi"
    return row_exit(flow, along, across, lead, default).side


def lead_after(was, lead, now):
    """The earlier directions (latest first, three kept) once the compass turns from was to now: each click goes on
    from the last; Auto (now None) starts again."""
    if now is None:
        return []
    if was is None or abs(FL.signed(now - was)) < 0.5:
        return list(lead or [])
    return ([was] + [w for w in (lead or []) if abs(FL.signed(w - was)) >= 0.5])[:3]


PAST = 12.0                                     # in: the cut-off stands this far past the row's end
COVER = 8.0                                     # in: a drain's centre is at least this far below the floor
SPARE = 1.5                                     # in: a new drain main lies this much lower than it must, so fixtures
                                                # can move later without its cut-off having to
EPS = 1e-6

# above the ceiling, in: where the mains run, tried in this order
DUCT_Z = (18.0, 22.0, 26.0, 30.0)
HW_Z = (18.0, 24.0, 27.0, 30.0, 33.0)
CW_OVER_HW = 5.0


class Point(object):
    """A connection point. out: unit vector from the fixture into the wall / floor / ceiling. depth: how far into
    the wall the riser stands. dia: nominal size; od: outside."""

    def __init__(self, key, sys, at, out, dia, od=None, depth=3.5, load=0.0, ref=None):
        self.key, self.sys, self.dia, self.depth, self.load, self.ref = key, sys, float(dia), float(depth), load, ref
        self.at = tuple(float(x) for x in at)
        self.out = tuple(float(x) for x in out)
        self.od = float(od or dia)

    @property
    def in_wall(self):
        return abs(self.out[2]) < 0.7


class Cut(object):
    """A cut-off point: where the system stops and the building's begins. out: the way on. fixed: an existing pipe
    goes on there (or it was set by hand), so the system must come to it."""

    def __init__(self, at, out, dia=None, fixed=True):
        self.at, self.out, self.dia, self.fixed = tuple(at), tuple(out), dia, fixed


class Branch(object):
    def __init__(self, point, pts, joint):
        self.point, self.pts = point, pts            # pts: connection point ... the joint on the main
        self.joint = joint                           # a on the main, or None


class System(object):
    def __init__(self, sys, dia, od):
        self.sys, self.dia, self.od = sys, dia, od
        self.branches, self.missed, self.main, self.leg = [], [], [], []
        self.cut = None
        self.free = 0.0                              # +1 / -1: no cut-off given, the main ends past the row there
        self.end = None
        self.slope = 0.0
        self.note = []

    def ok(self):
        return not self.missed

    def runs(self):
        """[(p, q, od, owner)] of every straight piece; owner: pieces of one owner may touch."""
        out = []
        for b in self.branches:
            out += [(p, q, b.point.od, b.point.key) for p, q in zip(b.pts, b.pts[1:])]
        for p, q in zip(self.main, self.main[1:]):
            out.append((p, q, self.od, "main"))
        for p, q in zip(self.leg, self.leg[1:]):
            out.append((p, q, self.od, "main"))
        return out


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------
def _dot(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _sub(a, b):
    return (a[0] - b[0], a[1] - b[1], a[2] - b[2])


def dist(a, b):
    d = _sub(a, b)
    return math.sqrt(_dot(d, d))


def seg_dist(p1, q1, p2, q2):
    """Least distance between two segments."""
    d1, d2, r = _sub(q1, p1), _sub(q2, p2), _sub(p1, p2)
    a, e, f = _dot(d1, d1), _dot(d2, d2), _dot(d2, r)

    def cl(v):
        return max(0.0, min(1.0, v))
    if a < EPS and e < EPS:
        return dist(p1, p2)
    if a < EPS:
        s, t = 0.0, cl(f / e)
    else:
        c = _dot(d1, r)
        if e < EPS:
            s, t = cl(-c / a), 0.0
        else:
            b = _dot(d1, d2)
            den = a * e - b * b
            s = cl((b * f - c * e) / den) if den > 1e-9 else 0.0
            t = (b * s + f) / e
            if t < 0.0:
                s, t = cl(-c / a), 0.0
            elif t > 1.0:
                s, t = cl((b - c) / a), 1.0
    v = [r[i] + d1[i] * s - d2[i] * t for i in range(3)]
    return math.sqrt(sum(x * x for x in v))


def need(s1, od1, s2, od2):
    """Centre to centre room two pieces need. Beside a vent that stands already no room is asked for insulation: it
    often shares its stud space with the fixture's water pipes."""
    ins = 0.0 if "vent" in (s1, s2) else INSULATION.get(s1, 0.0) + INSULATION.get(s2, 0.0)
    return (od1 + od2) / 2.0 + ins + HUB.get(s1, 0.0) + \
        HUB.get(s2, 0.0) + GAP


SPREAD = [1.0]       # widened (roughin.build_row) when the project's own fittings turn out longer than these


def takeoff(sys, dia):
    """Centre to end of an elbow of that size (a drain tee or any other tee: tee())."""
    if sys in ("exh", "sup"):
        return 1.5 * dia * SPREAD[0]
    return (1.5 * dia + 0.15 if sys == "san" else 1.2 * dia + 0.6) * SPREAD[0]


def tee(sys, main, branch=None):
    """Centre of a tee to the end of what it needs: on the main, or on the branch with its reducer (measured on
    Revit's own Schedule 40 DWV and generic fittings)."""
    if sys in ("exh", "sup"):
        return 1.5 * main * SPREAD[0]
    t = (1.25 * main + 0.9) if sys == "san" else (1.2 * main + 0.6)
    if branch is not None and branch < main - 0.01:
        t += 1.1 * main if sys == "san" else 1.6 * main
    return t * SPREAD[0]


def least(sys, d1, d2):
    """Shortest straight piece between two fittings."""
    return takeoff(sys, d1) + takeoff(sys, d2) + 0.25


# ---------------------------------------------------------------------------
# Sizes
# ---------------------------------------------------------------------------
def drain_size(dfu, wcs, biggest):
    """Drain main: no less than its largest branch, 3" with a water closet, 4" past 20 DFU or 2 WCs (IPC 710.1(2),
    horizontal branch; 2 WCs on 3" is the usual local limit)."""
    d = max(biggest, 2.0, 3.0 if wcs else 0.0)
    if (d <= 2.0 and dfu > 6) or (d <= 2.5 and dfu > 12):
        d = 3.0
    if d <= 3.0 and (dfu > 20 or wcs > 2):
        d = 4.0
    if d <= 4.0 and dfu > 160:
        d = 6.0
    return d


# ---------------------------------------------------------------------------
# Ways of one branch
# ---------------------------------------------------------------------------
SHIFTS = (0.0, 4.0, -4.0, 6.0, -6.0, 8.0, -8.0)
JOGS = (0.0, 5.0, -5.0, 7.0, -7.0, 9.0, -9.0, 12.0, -12.0, 15.0, -15.0, 18.0, -18.0, 24.0, -24.0)


def _tidy(pts):
    out = []
    for q in pts:
        if not out or dist(out[-1], q) > 0.01:
            out.append(tuple(q))
    return out


def _long_enough(sys, pts, dia, main_dia):
    n = len(pts)
    for i in range(n - 1):
        L = dist(pts[i], pts[i + 1])
        lo = takeoff(sys, dia)                                       # an elbow at the far end (or the tee)
        hi = 0.0 if i == 0 else takeoff(sys, dia)
        if i == n - 2:
            lo = tee(sys, main_dia, dia)
        if L < lo + hi + (0.25 if i else 0.1):
            return False
    return True


def ways(pt, pm, zmain, main_dia, slope=0.0, row=None, free=None):
    """Every way from a connection point to the main at p = pm (zmain(a): its height), simplest first. row: (lo, hi)
    along the wall: joints past it cost more, so the mains end with the row. free(a): whether a joint may stand at a."""
    found = []
    along = (-pt.out[1], pt.out[0], 0.0) if pt.in_wall else None
    ex = slope / 12.0
    for depth in ((pt.depth, pt.depth - 1.5, pt.depth + 1.5) if pt.in_wall else (0.0,)):
        if pt.in_wall and depth < takeoff(pt.sys, pt.dia) + 0.1:
            continue
        w = tuple(pt.at[i] + pt.out[i] * depth for i in range(3)) if pt.in_wall else pt.at
        for shift in (SHIFTS if pt.in_wall else (0.0,)):
            r = tuple(w[i] + along[i] * shift for i in range(3)) if shift else w
            lp = abs(r[1] - pm)
            if lp < 0.5 and slope:                  # straight down on a falling main: a tee takes 90 deg only
                continue
            direct = lp < 0.5
            for jog in ((0.0,) if direct else JOGS):
                a = r[0] + jog
                if free is not None and not free(a):
                    continue
                cost = abs(shift) + abs(jog) + lp + (12.0 if shift else 0.0) + (12.0 if jog else 0.0) + \
                    (6.0 if abs(depth - pt.depth) > 0.1 else 0.0)
                if row is not None:
                    cost += 4.0 * max(row[0] - 4.0 - a, a - row[1] - 4.0, 0.0)
                found.append((cost, len(found), w, r, shift, jog, a, lp, direct))
    found.sort()
    for _cost, _i, w, r, shift, jog, a, lp, direct in found:
        z = zmain(a)
        pts = [pt.at] + ([w] if shift else [])
        if direct:
            if shift:
                pts[-1] = (w[0], pm, w[2])
            pts += [(r[0], pm, r[2]), (a, pm, z)]
        else:
            zk = z + ex * lp
            pts += [r, (r[0], r[1], zk + ex * abs(jog))]
            if jog:
                pts.append((a, r[1], zk))
            pts.append((a, pm, z))
        pts = _tidy(pts)
        if len(pts) > 1 and _long_enough(pt.sys, pts, pt.dia, main_dia):
            yield pts, a


def clear(pts, od, sys, others, skip=None):
    """The first piece of `others` [(p, q, od, sys, owner)] in the way of pts, or None. skip: owner not looked at."""
    for p, q in zip(pts, pts[1:]):
        for o in others:
            if skip is not None and o[4] == skip:
                continue
            if seg_dist(p, q, o[0], o[1]) < need(sys, od, o[3], o[2]) - EPS:
                return o
    return None


class Room(object):
    """What is placed already, asked segment by segment; an answer is kept, as the same riser is tried many times."""

    def __init__(self, others):
        self.others = [(o, min(o[0][0], o[1][0]), max(o[0][0], o[1][0]), min(o[0][1], o[1][1]), max(o[0][1], o[1][1]),
                        min(o[0][2], o[1][2]), max(o[0][2], o[1][2])) for o in others]
        self.known = {}

    def blocked(self, pts, od, sys):
        for p, q in zip(pts, pts[1:]):
            k = (p, q, od, sys)
            if k not in self.known:
                self.known[k] = self._hit(p, q, od, sys)
            if self.known[k]:
                return True
        return False

    def _hit(self, p, q, od, sys):
        a0, a1, b0, b1 = min(p[0], q[0]), max(p[0], q[0]), min(p[1], q[1]), max(p[1], q[1])
        c0, c1 = min(p[2], q[2]), max(p[2], q[2])
        for o, x0, x1, y0, y1, z0, z1 in self.others:
            n = need(sys, od, o[3], o[2]) - EPS
            if x0 - a1 >= n or a0 - x1 >= n or y0 - b1 >= n or b0 - y1 >= n or z0 - c1 >= n or c0 - z1 >= n:
                continue
            if seg_dist(p, q, o[0], o[1]) < n:
                return True
        return False


# ---------------------------------------------------------------------------
# One system
# ---------------------------------------------------------------------------
def _flat(system):
    return [(p, q, od, system.sys, system.sys + ":" + own) for p, q, od, own in system.runs()]


def reserved(points, env):
    """The straight riser each connection point would like, kept free while other systems are placed: {sys: [...]}."""
    out = {}
    for pt in points:
        if not pt.in_wall:
            continue
        w = tuple(pt.at[i] + pt.out[i] * pt.depth for i in range(3))
        z = -COVER if pt.sys == "san" else env["ceiling"] + (6.0 if pt.sys == "el" else HW_Z[-1])
        out.setdefault(pt.sys, []).extend([(pt.at, w, pt.od, pt.sys, "kept"),
                                           (w, (w[0], w[1], z), pt.od, pt.sys, "kept")])
    return out


def _try(sys, points, pm, zmain, dia, od, slope, placed, cut_a, leg, side, order, kept=(), row=None, most=None):
    """The System with the branches that find a way, for one main position and one order of the branches. cut_a: where
    a given cut-off stands along the main (None: the end is free); leg: it stands beside the main, not on its line."""
    s = System(sys, dia, od)
    s.slope = slope
    gap = 2.0 * tee(sys, dia) + 0.25
    joints = [cut_a] if cut_a is not None and leg else []
    end = None if cut_a is None or leg else side * cut_a - tee(sys, dia) - 1.0
    mine = []

    def free(a):
        return not any(abs(a - x) < gap - EPS for x in joints) and (end is None or side * a <= end)
    for i in order:
        pt = points[i]
        got = second = None
        for pts, a in ways(pt, pm, zmain, dia, slope, row, free):
            if placed.blocked(pts, pt.od, sys) or clear(pts, pt.od, sys, mine):
                continue
            if kept.blocked(pts, pt.od, sys):         # clear, but where another fixture's riser wants to be
                second = second or (pts, a)
                continue
            got = (pts, a)
            break
        got = got or second
        if got is None:
            s.missed.append((pt, u"no clear way to the main"))
            if most is not None and len(s.missed) >= most:       # no better than what was found already
                return None
            continue
        b = Branch(pt, got[0], got[1])
        s.branches.append(b)
        joints.append(got[1])
        mine += [(p, q, pt.od, sys, pt.key) for p, q in zip(b.pts, b.pts[1:])]
    s.branches.sort(key=lambda b: b.joint)
    return s


def _finish(s, pm, zmain, cut_a, leg):
    """The main's line from its far joint(s) to the cut-off."""
    js = [b.joint for b in s.branches]
    if not js:
        return
    if s.free:                                       # the end is free: past the row, and past the last joint
        out = max(s.free * j for j in js) + tee(s.sys, s.dia) + 6.0
        cut_a = s.free * max(s.free * cut_a, out)
    s.end = cut_a
    lo, hi = min(js + [cut_a]), max(js + [cut_a])
    if abs(zmain(lo) - zmain(hi)) < EPS or cut_a in (lo, hi):
        s.main = [(lo, pm, zmain(lo)), (hi, pm, zmain(hi))]
    else:                                            # it falls to a cut-off between its ends
        s.main = [(lo, pm, zmain(lo)), (cut_a, pm, zmain(cut_a)), (hi, pm, zmain(hi))]
    s.leg = leg


def _main_hits(s, placed):
    """What the main (or its leg to the cut-off) is in the way of: other systems, or its own branches away from
    their joints."""
    for line in (s.main, s.leg):
        if len(line) > 1 and placed.blocked(line, s.od, s.sys):
            return True
    for b in s.branches:
        for line in (s.main, s.leg):
            for p, q in zip(line, line[1:]):
                for u, v in list(zip(b.pts, b.pts[1:]))[:-1]:
                    if seg_dist(u, v, p, q) < (b.point.od + s.od) / 2.0 + GAP:
                        return True
    return False


def _drain_top(points, pm, slope):
    """Highest the drain main may lie at its joint with each fixture: {key: z}."""
    out = {}
    for pt in points:
        fall = slope / 12.0 * abs(pt.at[1] + pt.out[1] * (pt.depth if pt.in_wall else 0.0) - pm)
        z = -COVER
        if not pt.in_wall:
            z = min(z, pt.at[2] - takeoff("san", pt.dia) - 0.1)
        out[pt.key] = z - fall
    return out


def _mains(sys, points, env, cut, dia, od):
    """Main positions to try: [(pm, zmain, cut_a, leg)]."""
    side = 1.0 if env["side"] != "lo" else -1.0
    end = (env["a_hi"] + PAST) if side > 0 else (env["a_lo"] - PAST)
    slope = env["slope"] if sys == "san" else 0.0
    ps = [p.at[1] + p.out[1] * (p.depth if p.in_wall else 0.0) for p in points]
    ceil = env["ceiling"]
    w = env["p_wall"]
    leg_min = 2.0 * tee(sys, dia) + 0.25
    if sys == "san":
        step = [12.0 + 1.5 * k for k in range(0, 60)]
        hi = max([env.get("depth", 96.0) - 6.0, 24.0])
        pms = [p for p in step if p <= hi and all(abs(p - x) >= leg_min for x in ps)] or [24.0]
        pms.sort(key=lambda p: sum(abs(p - x) for x in ps))
        pms = pms[:12]
        zs = [None]
    elif sys == "cw":
        pms = [w, w + 6.0, w + 9.0, w + 12.0]
        zs = [ceil + z + CW_OVER_HW for z in HW_Z]
    elif sys == "hw":
        pms = [w + 6.0, w + 7.5, w + 9.0, w + 12.0, w]
        zs = [ceil + z for z in HW_Z]
    else:
        pms = sorted(set(round(x, 3) for x in ps)) + [min(ps) + 12.0, max(ps) - 12.0]
        top = max(p.at[2] for p in points) + takeoff(sys, dia) + 0.5
        zs = [max(ceil + z, top) for z in DUCT_Z]
    out = []
    if cut is not None:
        ca, cp, cz = cut.at
        if sys != "san":
            for pm in [cp] + [p for p in pms if abs(p - cp) >= leg_min]:
                leg = [(ca, pm, cz), (ca, cp, cz)] if abs(pm - cp) > 0.01 else []
                out.append((pm, lambda a, z=cz: z, ca, leg))
        else:
            ex = slope / 12.0
            for pm in [cp] + [p for p in pms if abs(p - cp) >= leg_min]:
                z0 = cz + ex * abs(pm - cp)
                leg = [(ca, pm, z0), (ca, cp, cz)] if abs(pm - cp) > 0.01 else []
                out.append((pm, lambda a, z=z0, c=ca: z + ex * abs(a - c), ca, leg))
        return out, end
    for z in zs:
        for pm in pms:
            if sys == "san":
                tops = _drain_top(points, pm, slope)
                ex = slope / 12.0
                z_end = min(tops[p.key] - ex * abs(end - p.at[0]) for p in points) - SPARE
                if env.get("invert"):
                    z_end = min(z_end, -abs(env["invert"]) + dia / 2.0)
                out.append((pm, lambda a, z=z_end: z + ex * side * (end - a), end, []))
            else:
                out.append((pm, lambda a, z=z: z, end, []))
    return out, end


def plan_system(sys, points, env, placed, cut=None, dia=None, od=None, kept=()):
    """The best System for these points among its main positions. env: a_lo, a_hi, p_wall, ceiling, side, slope,
    depth (of the rooms), invert. placed: [(p, q, od, sys, owner)] already there."""
    slope = env["slope"] if sys == "san" else 0.0
    best = None
    placed, kept = Room(placed), Room(kept)
    side = 1.0 if env["side"] != "lo" else -1.0
    mains, end = _mains(sys, points, env, cut, dia, od)
    n = len(points)
    orders = [sorted(range(n), key=lambda i: points[i].at[0]), sorted(range(n), key=lambda i: -points[i].at[0]),
              sorted(range(n), key=lambda i: -points[i].dia)]
    for k, (pm, zmain, ca, leg) in enumerate(mains):
        tops = _drain_top(points, pm, slope) if sys == "san" else {}
        for order in orders:
            s = _try(sys, points, pm, zmain, dia, od, slope, placed, ca if cut is not None else None, leg, side, order,
                     kept, (env["a_lo"], env["a_hi"]), best[0][0] if best is not None else None)
            if s is None:
                continue
            s.free = side if cut is None else 0.0
            _finish(s, pm, zmain, ca, leg)
            high = [p.key for p in points if sys == "san" and zmain(p.at[0]) > tops[p.key] + 0.05]
            hit = _main_hits(s, placed)
            score = (len(s.missed) + (len(points) if hit or high else 0), k)
            if best is None or score < best[0]:
                best = (score, s, hit, high, pm, zmain, ca)
            if score[0] == 0:
                break
        if best[0][0] == 0:
            break
    _score, s, hit, high, pm, zmain, ca = best
    ca = s.end if s.end is not None else ca
    at = cut.at if cut is not None else (ca, pm, zmain(ca))
    if cut is not None:
        s.cut = cut
    else:
        s.cut = Cut(at, (side, 0.0, 0.0), dia, False)
    if high:
        s.missed = [(p, u"the cut-off is too high for it to drain there") for p in points if p.key in high]
        s.branches = [b for b in s.branches if b.point.key not in high]
    if hit:                                          # the main itself has no clear line: nothing of it is drawn
        s.missed = [(p, u"no clear line for the main") for p in points]
        s.branches, s.main, s.leg = [], [], []
    elif high:
        _finish(s, pm, zmain, ca, s.leg)
        if not s.branches:
            s.main, s.leg = [], []
    return s


# ---------------------------------------------------------------------------
# The floor drain's cold water (trap primer): off the nearest cold riser
# ---------------------------------------------------------------------------
def plan_primer(pt, cold, around):
    """(Branch, the branch it is teed from, the tee point) for a floor drain's cold-water point, or None: the
    nearest cold riser goes on down the wall to the drain's level and across to it."""
    best = None
    placed = [o for o in around if o[4] != "san:" + pt.key]
    for b in cold.branches if cold is not None else ():
        wall = [i for i in range(1, len(b.pts) - 1) if abs(b.pts[i][0] - b.pts[i + 1][0]) < 0.01 and
                abs(b.pts[i][1] - b.pts[i + 1][1]) < 0.01 and b.pts[i + 1][2] > b.pts[i][2]]
        if not b.point.in_wall or not wall:
            continue
        tee = b.pts[wall[0]]
        z = pt.at[2]
        if tee[2] - z < least("cw", pt.dia, pt.dia):
            continue
        low = (tee[0], tee[1], z)
        away = takeoff("cw", pt.dia) + 1.0
        for k in (away, 4.0, 6.0, 9.0, 12.0, 16.0, 20.0):
            e = tuple(pt.at[i] + pt.out[i] * k for i in range(3))
            for mid in (((e[0], low[1], z),), ((low[0], e[1], z),),
                        ((low[0], -0.5 * (low[1] - e[1]) + low[1], z), (e[0], -0.5 * (low[1] - e[1]) + low[1], z))):
                pts = _tidy([pt.at, e] + list(reversed(mid)) + [low, tee])
                if any(_dot(_sub(pts[i + 1], pts[i]), _sub(pts[i], pts[i - 1])) < -EPS for i in range(1, len(pts) - 1)):
                    continue
                pts = _straight(pts)
                if not _long_enough("cw", pts, pt.dia, pt.dia):
                    continue
                own = "cw:" + b.point.key
                if clear(pts[:-1], pt.od, "pr", placed) or clear(pts[-2:], pt.od, "pr", placed, own):
                    continue
                L = sum(dist(p, q) for p, q in zip(pts, pts[1:])) + 6.0 * len(pts)
                if best is None or L < best[0]:
                    best = (L, pts, b, tee)
    if best is None:
        return None
    _L, pts, b, tee = best
    return Branch(pt, pts, None), b, tee


def _straight(pts):
    """pts without the corners that are none."""
    out = [pts[0]]
    for i in range(1, len(pts) - 1):
        u, v = _sub(pts[i], out[-1]), _sub(pts[i + 1], pts[i])
        lu, lv = math.sqrt(_dot(u, u)), math.sqrt(_dot(v, v))
        if lu > 0.01 and lv > 0.01 and _dot(u, v) / (lu * lv) < 0.9999:
            out.append(pts[i])
    return out + [pts[-1]]


# ---------------------------------------------------------------------------
# Conduit stub-ups
# ---------------------------------------------------------------------------
def plan_stubs(points, env, placed):
    s = System("el", points[0].dia if points else 0.75, points[0].od if points else 0.92)
    top = env["ceiling"] + 6.0
    mine = []
    for pt in points:
        al = (-pt.out[1], pt.out[0], 0.0)
        got = None
        for depth in (pt.depth, pt.depth - 1.0, pt.depth + 1.0):
            for sh in (0.0, 1.25, -1.25, 2.0, -2.0, 4.0, -4.0):
                w = tuple(pt.at[i] + pt.out[i] * depth + al[i] * sh for i in range(3))
                pts = [(w[0], w[1], pt.at[2]), (w[0], w[1], top)]
                if not clear(pts, pt.od, "el", placed + mine):
                    got = pts
                    break
            if got:
                break
        if got is None:
            s.missed.append((pt, u"no clear way up the wall"))
            continue
        s.branches.append(Branch(pt, got, None))
        mine.append((got[0], got[1], pt.od, "el", "el:" + pt.key))
    return s


# ---------------------------------------------------------------------------
# All of it
# ---------------------------------------------------------------------------
class Plan(object):
    def __init__(self):
        self.systems = {}
        self.primers = []                            # (Branch, riser Branch, tee point)
        self.missed = []                             # (Point, why)

    def pieces(self):
        out = []
        for s in self.systems.values():
            out += _flat(s)
        for k, (b, _r, _t) in enumerate(self.primers):
            out += [(p, q, b.point.od, "cw", "cw:" + b.point.key) for p, q in zip(b.pts, b.pts[1:])]
        return out


GOES_ON = 36.0       # in: the way on from a cut-off that the other systems keep clear of


def _way_on(sys, cut, od):
    """The line a system goes on along past its cut-off, as a placed piece: in the way of the others, not of it."""
    end = tuple(cut.at[i] + cut.out[i] * GOES_ON for i in range(3))
    return (tuple(cut.at), end, od, sys, "goes:" + sys)


def solve(points, env, sizes, cuts=None, around=()):
    """The rough-in. points: [Point]; sizes: {sys: (nominal, outside)} of the mains; cuts: {sys: Cut} stored or set;
    around: [(p, q, od, sys, owner)] of what stands there already and is not the row's; owner "goes:<sys>": it is what
    that system goes on as past its cut-off."""
    cuts = cuts or {}
    pl = Plan()
    placed = list(around) + [_way_on(k, c, sizes[k][1]) for k, c in cuts.items() if k in sizes and c.fixed]
    keep = reserved(points, env)
    for sys in SYSTEMS:
        mine = [p for p in points if p.sys == sys and not p.key.startswith("fd") or p.sys == sys == "san"]
        if not mine or sys not in sizes:
            continue
        keep.pop(sys, None)
        s = plan_system(sys, mine, env, [o for o in placed if o[4] != "goes:" + sys], cuts.get(sys), sizes[sys][0], sizes[sys][1],
                        [x for v in keep.values() for x in v])
        pl.systems[sys] = s
        pl.missed += s.missed
        placed += _flat(s)
        if s.main and sys not in cuts:
            placed.append(_way_on(sys, s.cut, s.od))
    for pt in points:
        if pt.sys == "cw" and pt.key.startswith("fd"):
            got = plan_primer(pt, pl.systems.get("cw"), placed)
            if got is None:
                pl.missed.append((pt, u"no clear way from a cold-water riser"))
                continue
            pl.primers.append(got)
            b = got[0]
            placed += [(p, q, pt.od, "cw", "cw:" + pt.key) for p, q in zip(b.pts, b.pts[1:])]
    stubs = [p for p in points if p.sys == "el"]
    if stubs:
        s = plan_stubs(stubs, env, placed)
        pl.systems["el"] = s
        pl.missed += s.missed
    return pl


def touching(pieces, joined=None):
    """Pairs of straight pieces whose surfaces meet though they are not joined: [(i, j, gap)]. pieces: [(p, q, od,
    sys, id)] in inches; joined(i, j): True when the two are of one joint. The last word on a build, read back from
    the model."""
    bad = []
    for i in range(len(pieces)):
        for j in range(i + 1, len(pieces)):
            if joined is not None and joined(i, j):
                continue
            a, b = pieces[i], pieces[j]
            g = seg_dist(a[0], a[1], b[0], b[1]) - (a[2] + b[2]) / 2.0
            if g < -0.01:
                bad.append((i, j, g))
    return bad
