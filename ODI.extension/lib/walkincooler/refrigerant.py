# -*- coding: utf-8 -*-
"""Refrigerant line set and condensate stubs of a walk-in cooler as data: sizes and routes.

Each unit cooler's suction and liquid lines leave its back, turn up through the ceiling panel in the gap behind the
unit, run over the box and rise through the roof beside the condensing unit. Several unit coolers share one line
through tees. The condensate drain leaves through the panel behind the unit and drops to 6" above the floor, to be
piped to an indirect receptor.

Points are feet in the cooler frame (u, v as layout.py, z above the level). Pure Python (IronPython 2.7 / CPython 3).
"""

from walkincooler import catalog as C

IN = 1.0 / 12.0
MIN_LEG = 9.0 * IN            # shortest pipe between two fittings
ABOVE_BOX = {"suction": 8.0 * IN, "liquid": 14.0 * IN}      # run height over the ceiling panel
BEHIND = {"suction": 4.0 * IN, "liquid": 8.0 * IN}          # line behind the unit cooler
SIDE = {"suction": -3.0 * IN, "liquid": 3.0 * IN}           # beside the unit's centre line
BESIDE_CU = 6.0 * IN
INTO_CU = 8.0 * IN            # height of the connection above the roof
DRAIN_END = 6.0 * IN          # end of the condensate drop above the floor
DRAIN_SLOPE = 0.25 * IN       # ft per ft (1/4" per ft)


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


def line_set(system, units, cu, cu_z, box_top, s_ext, low_temp):
    """One line (Net in a, s, z). cu: (a0, a1, s0, s1) of the condensing unit. Raises ValueError when it cannot run."""
    z_run, z_in = box_top + ABOVE_BOX[system], cu_z + INTO_CU
    if z_in - z_run < MIN_LEG:
        raise ValueError(u"the roof is too close to the box top for the lines")
    trunk = max(u.s for u in units) + BEHIND[system]
    a0, a1, s0, s1 = cu
    sides = [_riser(s1, 1.0, trunk), _riser(s0, -1.0, trunk)]          # beside the unit, wall side / inner side
    over = [x for x in sides if 0.0 <= x[1] <= s_ext] or sides         # over the box where there is room
    edge, riser = min(over, key=lambda x: abs(x[1] - trunk))
    ua = [u.a + SIDE[system] for u in units]
    ca = _connection_along(0.5 * (a0 + a1) + SIDE[system], a0 + 4.0 * IN, a1 - 4.0 * IN, ua)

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
    net.add((ca, trunk, z_run), (ca, riser, z_run), size(total))
    net.add((ca, riser, z_run), (ca, riser, z_in), size(total))
    net.add((ca, riser, z_in), (ca, edge, z_in), size(total))
    return net


def condensate(u, s_ext):
    """Drain of one unit cooler (Net in a, s, z): out through the panel behind it, then down to 6" above the floor."""
    net = Net("condensate")
    a, out = u.a + 0.5 * u.length - 4.0 * IN, s_ext + 4.0 * IN
    z1 = u.z - (out - u.s) * DRAIN_SLOPE
    net.add((a, u.s, u.z), (a, out, z1), C.CONDENSATE_NOMINAL_IN)
    net.add((a, out, z1), (a, out, DRAIN_END), C.CONDENSATE_NOMINAL_IN)
    net.od_in = C.CONDENSATE_NOMINAL_IN
    return net


def plan_lines(units, wall, ext_w, ext_d, box_top, cu_rect, cu_z, low_temp=False):
    """(nets in u, v, z; notes). units: [(rect, z0, z1 above the level, Btu/h)] with their backs to `wall`
    ("Back", "Left", "Right"); cu_rect / cu_z: the condensing unit and its base, or None."""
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
        drains.append(Unit(0.5 * (a0 + a1), s1, z0 + 2.0 * IN, a1 - a0, btuh))
    nets, notes = [], []
    if cu_rect is not None:
        for system in ("suction", "liquid"):
            try:
                nets.append(line_set(system, refr, span(cu_rect), cu_z, box_top, s_ext, low_temp))
            except ValueError as ex:
                notes.append(u"{0} line not drawn: {1}.".format(system.capitalize(), ex))
    nets += [condensate(u, s_ext) for u in drains]
    for n in nets:
        n.merge()
        n.pts = [to_uv(a, s) + (z,) for a, s, z in n.pts]
    return nets, notes
