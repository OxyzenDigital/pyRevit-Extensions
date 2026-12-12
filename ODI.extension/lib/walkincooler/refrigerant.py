# -*- coding: utf-8 -*-
"""Refrigerant line set and condensate drain of a walk-in cooler as data: sizes and routes.

Each unit cooler's suction and liquid lines leave its back, turn up through the ceiling panel in the gap behind the
unit, run over the box and rise through the roof beside the condensing unit. Several unit coolers share one line
through tees. The unit coolers drain into one sloped line along the back wall, inside or outside the box, that drops at
a corner through a trap and ends open 6" above the floor, to be connected to an indirect drain.

Each wing of an L has its own line set to the shared condensing unit and its own drain, planned in the wing's frame.

Points are feet in the cooler frame (u, v as layout.py, z above the level). Pure Python (IronPython 2.7 / CPython 3).
"""

from walkincooler import catalog as C

IN = 1.0 / 12.0
MIN_LEG = 9.0 * IN            # shortest pipe between two fittings
ABOVE_BOX = {"suction": 8.0 * IN, "liquid": 14.0 * IN}      # run height over the ceiling panel
BEHIND = {"suction": 4.0 * IN, "liquid": 8.0 * IN}          # line behind the unit cooler
SIDE = {"suction": -3.0 * IN, "liquid": 3.0 * IN}           # beside the unit's centre line
WING2_ABOVE, WING2_ASIDE = 12.0 * IN, 9.0 * IN              # wing 2's lines: higher, and beside wing 1's at the unit
BESIDE_CU = 6.0 * IN
INTO_CU = 8.0 * IN            # height of the connection above the roof
DRAIN_END = 6.0 * IN          # end of the condensate drop above the floor
DRAIN_SLOPE = 0.25 * IN       # ft per ft (1/4" per ft)
DRAIN_LEG = 6.0 * IN          # shortest drain pipe between two fittings
DRAIN_STUB = 4.0 * IN         # shortest pipe from the unit cooler to the drain line
DRAIN_IN = 2.0 * IN           # drain line off the panel's inside face
DRAIN_OUT = 4.0 * IN          # ... and off its outside face
TRAP_Z = 8.0 * IN             # bottom of the trap above the floor
SINK_GAP = 2.0 * IN           # the open end stays this far above the floor at a floor sink (air gap over its rim)
TAIL_MAX = (DRAIN_END - SINK_GAP) / DRAIN_SLOPE      # longest run from the trap to a floor sink at 1/4" per ft


def nominal(od_in):
    """Nominal (water tube) size of an ACR copper OD."""
    return od_in - 0.125


def line_od(system, btuh, low_temp=False, run_ft=0.0):
    table = C.SUCTION_OD[bool(low_temp)] if system == "suction" else C.LIQUID_OD
    od = next((o for cap, o in table if btuh <= cap), table[-1][1])
    if run_ft > C.LONG_RUN_FT:
        od = next((o for o in C.ACR_OD if o > od + 1e-6), od)
    return od


class Unit(object):
    """A unit cooler: centre along its wall (a), its back toward the wall (s), connection height, capacity."""

    def __init__(self, a, s, z, length, btuh):
        self.a, self.s, self.z, self.length, self.btuh = a, s, z, length, btuh


class Net(object):
    """Pipes of one system: pts and edges (i, j, nominal size in)."""

    def __init__(self, system):
        self.system = system
        self.pts, self.edges = [], []
        self.od_in = None
        self.wing = 0
        self.tee = None                 # condensate: (P, Q, unit id): it turns down at Q into a wye at P on that drop

    def pt(self, p):
        for i, q in enumerate(self.pts):
            if max(abs(x - y) for x, y in zip(p, q)) < 1e-6:
                return i
        self.pts.append(tuple(p))
        return len(self.pts) - 1

    def add(self, p, q, size):
        i, j = self.pt(p), self.pt(q)
        if i != j:
            self.edges.append((i, j, size))

    def merge(self):
        """One pipe where two of the same size run straight on."""
        for n in range(len(self.pts)):
            es = [e for e in self.edges if n in e[:2]]
            if len(es) != 2 or es[0][2] != es[1][2]:
                continue
            i, j = [e[0] if e[1] == n else e[1] for e in es]
            d1 = [a - b for a, b in zip(self.pts[n], self.pts[i])]
            d2 = [a - b for a, b in zip(self.pts[j], self.pts[n])]
            dot = sum(a * b for a, b in zip(d1, d2))
            if dot > 0.9999 * (sum(a * a for a in d1) * sum(b * b for b in d2)) ** 0.5:
                self.edges = [e for e in self.edges if e not in es] + [(i, j, es[0][2])]

    def length(self):
        return sum(sum((x - y) ** 2 for x, y in zip(self.pts[i], self.pts[j])) ** 0.5 for i, j, _s in self.edges)


def apart(nets, others):
    """Smallest distance between the pipes (centre lines) of two lists of nets in one frame, ft."""
    def boxes(ns):
        return [[sorted(x) for x in zip(n.pts[i], n.pts[j])] for n in ns for i, j, _s in n.edges]
    out = 99.0
    for a in boxes(nets):
        for b in boxes(others):
            gap = [max(0.0, p[0] - q[1], q[0] - p[1]) for p, q in zip(a, b)]
            out = min(out, sum(g * g for g in gap) ** 0.5)
    return out


def axes(wall, ext_w):
    """(to_uv(a, s), to_as(u, v)) for the wall behind the unit coolers: a along it, s toward it."""
    if wall == "Back":
        return (lambda a, s: (a, s)), (lambda u, v: (u, v))
    if wall == "Right":
        return (lambda a, s: (s, a)), (lambda u, v: (v, u))
    return (lambda a, s: (ext_w - s, a)), (lambda u, v: (v, ext_w - u))


def _connection_along(want, lo, hi, units_a):
    """Where the riser meets the run: over the only unit if that is close, else clear of every unit's branch."""
    if len(units_a) == 1 and abs(want - units_a[0]) < MIN_LEG and lo <= units_a[0] <= hi:
        return units_a[0]
    cands = [want, lo, hi] + [a + k * MIN_LEG for a in units_a for k in (-1.0, 1.0)]
    cands = [c for c in cands if lo - 1e-9 <= c <= hi + 1e-9]
    free = [c for c in cands if all(abs(c - a) >= MIN_LEG - 1e-9 for a in units_a)]
    return min(free or cands or [want], key=lambda c: abs(c - want))


def _riser(edge, sign, trunk):
    """(edge of the condensing unit, riser beside it): in line with the run, or far enough from it for two elbows."""
    riser = edge + sign * BESIDE_CU
    if abs(riser - trunk) < MIN_LEG:
        riser = trunk if (trunk - edge) * sign >= 5.0 * IN else trunk + sign * MIN_LEG
    return edge, riser


def line_set(system, units, cu, cu_z, box_top, s_ext, low_temp, second=0.0, port=None):
    """One line (Net in a, s, z). cu: (a0, a1, s0, s1) of the condensing unit. second: beside another line set, 1 or -1 for
    which side of it (0: the only one). port: (a, s, z) of the unit's connection, facing down inside its curb: the line
    comes up into it; without one it ends at the unit's side.
    Raises ValueError when it cannot run."""
    z_run, z_in = box_top + ABOVE_BOX[system] + (WING2_ABOVE if second else 0.0), cu_z + INTO_CU
    if z_in - z_run < MIN_LEG:
        raise ValueError(u"the roof is too close to the box top for the lines")
    trunk = max(u.s for u in units) + BEHIND[system]
    a0, a1, s0, s1 = cu
    sides = [_riser(s1, 1.0, trunk), _riser(s0, -1.0, trunk)]          # beside the unit, wall side / inner side
    over = [x for x in sides if 0.0 <= x[1] <= s_ext] or sides         # over the box where there is room
    edge, riser = min(over, key=lambda x: abs(x[1] - trunk))
    ua = [u.a + SIDE[system] for u in units]
    if port is not None:
        z_in = port[2]
        jog = 1e-6 < abs(port[1] - trunk) < MIN_LEG         # too close for two elbows: go past it and come back higher
        if z_in - z_run < (2.0 if jog else 1.0) * MIN_LEG:
            raise ValueError(u"the connection is too close to the run")
        riser = edge = port[1]
    ca = port[0] if port is not None else _connection_along(0.5 * (a0 + a1) + SIDE[system] + second * WING2_ASIDE, a0 + 4.0 * IN, a1 - 4.0 * IN, ua)

    total = sum(u.btuh for u in units)
    run_ft = abs(riser - trunk) + (z_in - z_run) + max(abs(a - ca) for a in ua) + 3.0

    def size(btuh):
        return nominal(line_od(system, btuh, low_temp, run_ft))

    net = Net(system)
    net.od_in = line_od(system, total, low_temp, run_ft)
    for u, a in zip(units, ua):
        net.add((a, u.s, u.z), (a, trunk, u.z), size(u.btuh))
        net.add((a, trunk, u.z), (a, trunk, z_run), size(u.btuh))
    stops = sorted(set(ua + [ca]))
    for p, q in zip(stops, stops[1:]):
        flow = sum(u.btuh for u, a in zip(units, ua) if (a <= p + 1e-9 if q <= ca + 1e-9 else a >= q - 1e-9))
        net.add((p, trunk, z_run), (q, trunk, z_run), size(flow))
    if port is not None and jog:
        past = riser + (MIN_LEG if riser >= trunk else -MIN_LEG)
        net.add((ca, trunk, z_run), (ca, past, z_run), size(total))
        net.add((ca, past, z_run), (ca, past, z_run + MIN_LEG), size(total))
        net.add((ca, past, z_run + MIN_LEG), (ca, riser, z_run + MIN_LEG), size(total))
        net.add((ca, riser, z_run + MIN_LEG), (ca, riser, z_in), size(total))
        return net
    net.add((ca, trunk, z_run), (ca, riser, z_run), size(total))
    net.add((ca, riser, z_run), (ca, riser, z_in), size(total))
    net.add((ca, riser, z_in), (ca, edge, z_in), size(total))
    return net


class Drop(object):
    """Where the drain line comes down: side "Left" / "Right" end of the back wall, inside or outside the box."""

    def __init__(self, side, inside, toward=False):
        self.side, self.inside = side, inside
        self.toward = toward            # outside: the trap runs toward that end, so the drop is at the box's corner
        self.sink = None                # (u, v) of the floor sink the open end runs to
        self.tail = None                # ft of pipe from the trap to that sink, once drawn
        self.join = None                # (u, v, top z, low z): the drop of the unit beside, to tee into
        self.join_name = u""            # ... that unit's name
        self.join_id = None             # ... and its cooler id
        self.at = None                  # (end "Left" / "Right", ft along from that end, ft off the back wall or None)
        self.joined = False             # the drain tees into it: no trap of its own

    def text(self):
        return u"{0} the box, {1} end of the back wall".format(u"inside" if self.inside else u"outside",
                                                              self.side.lower())


def tail_to(end, sink, ahead):
    """Points from the trap's open end to over a floor sink: along the wall and square to it, sloping all the way.
    ahead: (du, dv) the trap ran in; the tail never turns back under it. None when the sink is too far or too near."""
    (eu, ev, ez), (su, sv) = end, sink
    du, dv = su - eu, sv - ev
    if abs(du) < DRAIN_LEG:
        du = 0.0
    if abs(dv) < DRAIN_LEG:
        dv = 0.0
    if abs(du) + abs(dv) < DRAIN_LEG or abs(du) + abs(dv) > TAIL_MAX + 1e-9:
        return None
    first_u = (ahead[0] != 0.0 and du * ahead[0] > 0.0) or (ahead[1] != 0.0 and dv * ahead[1] <= 0.0)
    legs = [(du, 0.0), (0.0, dv)] if first_u else [(0.0, dv), (du, 0.0)]
    pts, run = [], 0.0
    for lu, lv in legs:
        if lu or lv:
            run += abs(lu) + abs(lv)
            eu, ev = eu + lu, ev + lv
            pts.append((eu, ev, ez - run * DRAIN_SLOPE))
    return pts


WYE_IN = 6.0 * IN               # the drain's last leg turns down at 45 degrees this far (across and down) before the wye
JOIN_V_FT = 0.25                # the other unit's drop is on this drain's line behind the box within this


def _join_point(drop, v_run, ext_w):
    """drop.join when the drain can run to it: outside, behind the box, past the end it comes down at."""
    j = getattr(drop, "join", None)
    if j is None or drop.inside or abs(j[1] - v_run) > JOIN_V_FT:
        return None
    if (drop.side == "Left" and j[0] >= 0.0) or (drop.side == "Right" and j[0] <= ext_w):
        return None
    return (j[0], v_run, j[2], j[3])


def drop_for(key, frozen, entry_wall):
    """Drop for the window's choice. "auto": away from the entry door; inside a cooler, outside a freezer."""
    if key and key not in ("auto", "sink"):
        place, side = key.split("_")
        return Drop(side.capitalize(), place == "in")
    return Drop("Left" if entry_wall == "Right" else "Right", not frozen)


def condensate(units, wall, ext_w, ext_d, panel_t, drop, back=None):
    """The drain (Net in u, v, z). units: [(u, v, z) of the drain outlet at the back of each unit].
    back: (u0, u1) of the back wall's inside face when it is shorter than the box (an L with its doors outside).
    Raises ValueError when a unit cooler is too close to the wall."""
    v_run = ext_d - panel_t - DRAIN_IN if drop.inside else ext_d + DRAIN_OUT
    ends = {"Left": panel_t + DRAIN_IN, "Right": ext_w - panel_t - DRAIN_IN}
    u0, u1 = back or (panel_t, ext_w - panel_t)
    off = DRAIN_IN if drop.inside else panel_t + DRAIN_OUT          # outside, clear of the other wing's back
    foot = (ends["Left"] if u0 <= panel_t + 1e-6 else u0 + off) if drop.side == "Left" else (
        ends["Right"] if u1 >= ext_w - panel_t - 1e-6 else u1 - off)
    toward = (1.0 if drop.side == "Left" else -1.0) if getattr(drop, "toward", False) and not drop.inside else 0.0
    foot = (foot + toward * 2.0 * DRAIN_LEG, v_run)
    at = getattr(drop, "at", None)
    if at is not None:                          # Drain drop place: the user's own spot for the drop
        toward = 0.0
        drop.side = at[0]
        u = at[1] if at[0] == "Left" else ext_w - at[1]
        u = min(max(u, max(u0, ends["Left"])), min(u1, ends["Right"]))     # along this wing's own back wall
        if drop.inside:
            if at[2] is not None:
                v_run = min(max(ext_d - panel_t - at[2], ext_d - 0.5 * ext_d), ext_d - panel_t - DRAIN_IN)
        elif at[2] is not None:
            v_run = ext_d + max(at[2], DRAIN_IN)
        foot = (u, v_run)
    if wall == "Back":
        taps = [((u, v_run), (u, v, z)) for u, v, z in units]
        taps.sort(key=lambda x: -abs(x[0][0] - foot[0]))
        route = [t[0] for t in taps] + [foot]
    else:                                       # along the side wall to the back wall first
        taps = [((ends[wall], v), (u, v, z)) for u, v, z in units]
        taps.sort(key=lambda x: x[0][1])
        route = [t[0] for t in taps] + [(ends[wall], v_run)] + (
            [foot] if wall != drop.side or toward or at is not None else [])

    def gap(p, q):
        return abs(p[0] - q[0]) + abs(p[1] - q[1])

    join = _join_point(drop, v_run, ext_w)
    if join is not None:                        # on past the end, behind the shared panel, to the other unit's drop
        route.append(join[:2])

    if any(gap(t, o) < DRAIN_STUB - 1e-9 or (o[1] > t[1] if wall == "Back" else (o[0] - t[0]) * (
            1.0 if wall == "Right" else -1.0) > 0) for t, o in taps):
        raise ValueError(u"a unit cooler is too close to the wall")
    along = [0.0]
    for p, q in zip(route, route[1:]):
        along.append(along[-1] + gap(p, q))
    low = [o[2] - gap(t, o) * DRAIN_SLOPE for t, o in taps]             # each branch where it reaches the line
    top = low[0]
    if len(taps) > 1:                                                   # every branch drops into the line from above
        top = min(z - DRAIN_LEG + x * DRAIN_SLOPE for z, x in zip(low, along))
    drop.joined = False
    last = gap(route[-2], route[-1]) if join is not None else 0.0
    if join is not None and last >= WYE_IN + DRAIN_LEG:
        # its last WYE_IN turns down at 45 degrees into a wye on the other drop (IPC 706.3), between that drop's
        # top (a fitting's length below where the other line turns down) and its trap
        pz = top - along[-1] * DRAIN_SLOPE + WYE_IN * DRAIN_SLOPE - WYE_IN
        high = join[2] - DRAIN_LEG
        if pz > high:
            top -= pz - high
            pz = high
        if pz >= join[3] + DRAIN_LEG:
            drop.joined = True
        else:                                           # the outlets are too low for it: a trap of its own
            route.pop()
            along.pop()
            route.append(foot)
            along.append(along[-1] + gap(route[-2], foot))
            top = low[0]
            if len(taps) > 1:
                top = min(z - DRAIN_LEG + x * DRAIN_SLOPE for z, x in zip(low, along))
    line = [p + (top - x * DRAIN_SLOPE,) for p, x in zip(route, along)]
    for k in range(1, len(taps)):               # a tee needs its branch square to the sloped line: it leans with it
        back = (low[k] - line[k][2]) * DRAIN_SLOPE / gap(route[k - 1], route[k])
        line[k] = tuple(b + (a - b) * back for a, b in zip(line[k - 1], line[k]))
    net = Net("condensate")
    net.od_in = size = C.CONDENSATE_NOMINAL_IN
    for (t, o), z, q in zip(taps, low, line):
        net.add(o, t + (z,), size)
        net.add(t + (z,), q, size)
    if drop.joined:                             # the wye into the other unit's drop is its trap and its floor sink
        e = [(a - b) / last for a, b in zip(route[-1], route[-2])]
        qz = line[-1][2] + WYE_IN * DRAIN_SLOPE
        q = (route[-1][0] - e[0] * WYE_IN, route[-1][1] - e[1] * WYE_IN, qz)
        p = (route[-1][0], route[-1][1], qz - WYE_IN)
        line[-1] = q
        for a, b in zip(line, line[1:]):
            net.add(a, b, size)
        net.add(q, p, size)
        net.tee = (p, q, getattr(drop, "join_id", None))
        drop.tail = None
        return net
    for p, q in zip(line, line[1:]):
        net.add(p, q, size)
    # trap: down, across, up, across, down; along the side wall inside the box, along the back wall outside it
    du, dv = (0.0, -1.0) if drop.inside else ((1.0 if drop.side == "Left" else -1.0), 0.0)
    if toward:
        du = -toward
    path = [line[-1]]
    for k, z in ((0, TRAP_Z), (1, TRAP_Z), (1, TRAP_Z + DRAIN_LEG), (2, TRAP_Z + DRAIN_LEG), (2, DRAIN_END)):
        path.append((foot[0] + k * du * DRAIN_LEG, foot[1] + k * dv * DRAIN_LEG, z))
    drop.tail = None
    if getattr(drop, "sink", None):             # on to the floor sink, the open end over it
        more = tail_to(path[-1], drop.sink, (du, dv))
        if more:
            path += more
            drop.tail = sum(abs(a[0] - b[0]) + abs(a[1] - b[1]) for a, b in zip(more, [path[-len(more) - 1]] + more))
    for p, q in zip(path, path[1:]):
        net.add(p, q, size)
    return net


def plan_lines(units, wall, ext_w, ext_d, box_top, cu_rect, cu_z, low_temp=False, panel_t=4.0 * IN, drop=None,
               back=None, second=0.0, cu_ports=None):
    """(nets in u, v, z; notes). units: [(rect, z0, z1 above the level, Btu/h)] with their backs to `wall`
    ("Back", "Left", "Right"); cu_rect / cu_z: the condensing unit and its base, or None; drop: where the drain comes down;
    back: see condensate(); second: 1 or -1 for wing 2 of an L, see line_set()."""
    if not units:
        return [], []
    to_uv, to_as = axes(wall, ext_w)
    s_ext = ext_d if wall == "Back" else ext_w

    def span(r):
        p, q = to_as(r.u0, r.v0), to_as(r.u1, r.v1)
        return (min(p[0], q[0]), max(p[0], q[0]), min(p[1], q[1]), max(p[1], q[1]))

    refr, drains = [], []
    for r, z0, z1, btuh in units:
        a0, a1, _s0, s1 = span(r)
        refr.append(Unit(0.5 * (a0 + a1), s1, z0 + 0.6 * (z1 - z0), a1 - a0, btuh))
        drains.append(to_uv(0.5 * (a0 + a1), s1) + (z0 + C.DRAIN_OUTLET_IN * IN,))
    nets, notes = [], []
    if cu_rect is not None:
        ports = sorted(to_as(u, v) + (z,) for u, v, z in cu_ports or ())      # suction on the lower side, as SIDE
        ports = dict(zip(("suction", "liquid"), ports)) if len(ports) == 2 else {}
        for system in ("suction", "liquid"):
            for port in ([ports[system]] if system in ports else []) + [None]:
                try:
                    nets.append(line_set(system, refr, span(cu_rect), cu_z, box_top, s_ext, low_temp, second, port))
                    break
                except ValueError as ex:
                    if port is None:
                        notes.append(u"{0} line not drawn: {1}.".format(system.capitalize(), ex))
    for n in nets:
        n.pts = [to_uv(a, s) + (z,) for a, s, z in n.pts]
    try:
        nets.append(condensate(drains, wall, ext_w, ext_d, panel_t, drop or drop_for("auto", low_temp, None), back))
    except ValueError as ex:
        notes.append(u"Drain not drawn: {0}.".format(ex))
    for n in nets:
        n.merge()
    return nets, notes


# ---------------------------------------------------------------------------------------------------------------------
# Liquid-line accessories (accessory_family.py): where they go on a planned liquid net

ACC_END_IN = 6.0        # from the end of the run to the nearest accessory
ACC_GAP_IN = 3.0        # between two accessories


def _length(net, i, j):
    return sum((a - b) ** 2 for a, b in zip(net.pts[i], net.pts[j])) ** 0.5


def accessory_spots(net, sizes):
    """Where the liquid-line accessories go, as common practice has them: the filter-drier and then the sight glass
    near the condensing unit's outlet, on the first run from it with room; the solenoid valve near the unit cooler,
    upstream of its expansion valve, on the last run before the unit (or before the line splits to several), so
    pump-down empties the evaporator. sizes: [(name, length in)] in flow order, the valve last.
    ([(start index, end index, ft from start to the centre, name)], fallback): fallback is True when the valve has no
    run of its own near the unit and goes on after the sight glass instead."""
    if not net.edges:
        return [], False
    adj = {}
    for i, j, _s in net.edges:
        adj.setdefault(i, []).append(j)
        adj.setdefault(j, []).append(i)
    ends = [k for k in adj if len(adj[k]) == 1] or list(adj)
    top = max(ends, key=lambda k: net.pts[k][2])      # the condensing unit's connection
    parent, order = {top: None}, [top]
    for k in order:
        for m in adj[k]:
            if m not in parent:
                parent[m] = k
                order.append(m)
    # the main path from the condensing unit to the first split (or to the unit cooler)
    path, k = [top], top
    while True:
        nxt = [m for m in adj[k] if parent.get(m) == k]
        if len(nxt) != 1:
            break
        k = nxt[0]
        path.append(k)
    runs = list(zip(path, path[1:]))
    IN_ = 1.0 / 12.0
    first, valve = sizes[:-1], sizes[-1]
    need1 = (ACC_END_IN + sum(l for _n, l in first) + ACC_GAP_IN * (len(first) - 1) + ACC_END_IN) * IN_
    need2 = (ACC_END_IN + valve[1] + ACC_END_IN) * IN_
    out, used = [], None
    for a, b in runs:
        if _length(net, a, b) >= need1:
            at = ACC_END_IN
            for name, l in first:
                out.append((a, b, (at + 0.5 * l) * IN_, name))
                at += l + ACC_GAP_IN
            used = (a, b, at - ACC_GAP_IN)
            break
    if not out:
        return [], True
    for a, b in reversed(runs):
        length = _length(net, a, b)
        room = length - (used[2] * IN_ if (a, b) == used[:2] else 0.0)
        if room >= need2:
            out.append((a, b, length - (ACC_END_IN + 0.5 * valve[1]) * IN_, valve[0]))
            return out, False
    a, b, end = used
    if _length(net, a, b) >= (end + ACC_GAP_IN + valve[1] + ACC_END_IN) * IN_:
        out.append((a, b, (end + ACC_GAP_IN + 0.5 * valve[1]) * IN_, valve[0]))
    return out, True
