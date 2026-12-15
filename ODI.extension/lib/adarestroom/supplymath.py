# -*- coding: utf-8 -*-
"""The domestic water network of a row of restrooms, as geometry: cold and hot water mains above the ceiling along
the wet wall, and from each a branch to every fixture (a short jog over to the wall, down the wall to the
connector's height, out to the connector). Pure Python, row coordinates in inches, as dwvmath:

    a   along the row (the wet wall)
    p   across it, + into the rooms; the wet wall's chase centre is p_main (negative, behind the finish)
    z   above the level

Every piece of main is sized for the water supply fixture units it carries (IPC E103.3, Hunter's curve, as
plumbing.calculate does for one room): cold water for the total WSFU of the fixtures downstream (the cold main also
feeds the water heater upstream), hot water for their hot WSFU. Branches keep the fixture's own branch size
(IPC 604.5). supply.py supplies each selected pipe type's routed dimensions and draws the result in Revit."""

from adarestroom import plumbing as P
from adarestroom import pipegraph as G
from odishared import flow as F

KEYS = ("cw", "hw")
MAIN_ABOVE = {"cw": 6.0, "hw": 10.5}     # above the plenum line (ceiling + 12"): HW passes over CW
MAIN_OUT = {"cw": 6.0, "hw": 10.0}       # mains this far into the plenum from the wet wall's chase centre
FEED_PAST = 12.0                         # the main goes on this far past the first branch, open for the supply
MIN_GAP = 10.0                           # tees on one main at least this far apart (fittings of a 1-1/2" main)
OFFSET_MIN = 6.0                         # a branch moved along the main: its run back to the riser at least this
MIN_MAIN = {"cw": 0.75, "hw": 0.5}       # IPC 604: 3/4" building supply; hot main as its branches
MAX_VEL = {"cw": P.MAX_VEL_COLD, "hw": P.MAX_VEL_HOT}
WATER_INSULATION = 1.5                   # inches radially on each water pipe; insulation surfaces may touch


def feed_side(outlet, flow, along, across):
    """Use the drain's compass-selected end for the water mains."""
    if flow is not None:
        return F.row_outlet(flow, along, across).side
    return "hi" if outlet == "hi" else "lo"


class Fixture(object):
    """One fixture's water connections. con: {key: ((a, p, z) connector, (a, p) riser in the wall)} for the waters
    it has; wsfu / wsfu_h; branch: {key: branch size, in}; valve: flush valve (the demand curve)."""

    def __init__(self, key, con, wsfu, wsfu_h, branch, valve=False):
        self.key = key
        self.con = con
        self.wsfu = float(wsfu or 0.0)
        self.wsfu_h = float(wsfu_h or 0.0)
        self.branch = branch
        self.valve = bool(valve)


def size_main(key, fixtures, sizes=None):
    """Main size (in) for the fixtures it serves, and the demand (gpm)."""
    if not fixtures:
        return None, 0.0
    valve = key == "cw" and any(f.valve for f in fixtures)
    wsfu = sum(f.wsfu if key == "cw" else f.wsfu_h for f in fixtures)
    if wsfu > (P.DEMAND_VALVE if valve else P.DEMAND_TANK)[-1][0]:
        raise ValueError(u"{0} demand exceeds the implemented WSFU table; size it separately.".format(key.upper()))
    gpm = P.demand_gpm(wsfu, valve)
    least = max([MIN_MAIN[key]] + [f.branch.get(key) or 0.0 for f in fixtures])
    sizes = P.AQUAPEX if sizes is None else sizes
    size = next((nom for nom, inside, _outside in sorted(sizes)
                 if nom >= least - 1e-6 and gpm <= 2.448 * inside * inside * MAX_VEL[key] + 1e-9), None)
    if size is None:
        raise ValueError(u"{0} demand or branch size exceeds the selected pipe type's sizing range; "
                         u"a separately designed larger supply is required.".format(key.upper()))
    return size, gpm


class Plan(object):
    def __init__(self, sizes=None):
        self.runs = []          # (key, a, b, dia, role): a, b row points
        self.joints = []        # (kind, key, at, role, (run, run, branch)): elbow (2 runs) / tee, run indexes
        self.ends = []          # (key, connector point, fixture key): where a branch ends on a fixture
        self.feed = {}          # key -> the main's open end (row point), for the building supply
        self.lines = []         # what the report says
        self.problems = []
        self.sizes = sizes if sizes is not None else dict((k, P.AQUAPEX) for k in KEYS)

    def run(self, key, a, b, dia, role):
        self.runs.append((key, a, b, dia, role))
        return len(self.runs) - 1

    def joint(self, kind, key, at, role, pieces):
        self.joints.append((kind, key, at, role, tuple(pieces)))


def build_errors(plan, failed, ids):
    """Problems that must prevent a water network from being committed."""
    errors = list(plan.problems) + list(failed)
    if not plan.runs:
        errors.append(u"No water network was planned.")
    if not ids:
        errors.append(u"No water elements were created.")
    return errors


def clearance_errors(plan):
    """Check planned pipe-to-pipe clearance; intended fitting connections are exempt."""
    joined, errors = set(), []
    for kind, key, at, _role, pieces in plan.joints:
        expected = 2 if kind == "elbow" else 3 if kind == "tee" else 0
        if len(pieces) != expected or not expected or any(
                not isinstance(i, int) or i < 0 or i >= len(plan.runs) or plan.runs[i][0] != key or
                min(G._dist(at, p) for p in plan.runs[i][1:3]) > 0.05 for i in pieces):
            errors.append(u"{0} {1}: fitting does not join its planned pipe ends.".format(key.upper(), kind))
            continue
        for i in range(len(pieces)):
            for j in range(i + 1, len(pieces)):
                joined.add(tuple(sorted((pieces[i], pieces[j]))))
    outside = dict((key, dict((nom, od) for nom, _inside, od in pl_sizes))
                   for key, pl_sizes in plan.sizes.items())
    for i, (key, a, b, dia, _role) in enumerate(plan.runs):
        if G._dist(a, b) < 0.24:
            errors.append(u"{0} run {1}: pipe is too short for Revit.".format(key.upper(), i + 1))
        if dia not in outside.get(key, {}):
            errors.append(u'{0} run {1}: outside diameter for {2:g}" is not available in the selected pipe type.'.format(
                key.upper(), i + 1, dia))
            continue
        for j in range(i + 1, len(plan.runs)):
            other, c, d, other_dia, _other_role = plan.runs[j]
            if other_dia not in outside.get(other, {}):
                continue
            if (i, j) in joined:
                if G._collinear_overlap((a, b), (c, d)) > 1e-6:
                    errors.append(u"{0} run {1} overlaps joined {2} run {3}.".format(
                        key.upper(), i + 1, other.upper(), j + 1))
                continue
            required = (outside[key][dia] + outside[other][other_dia]) / 2.0 + 2.0 * WATER_INSULATION
            distance = G.segment_distance(a, b, c, d)
            if distance < required - 1e-6:
                errors.append(u'{0} run {1} and {2} run {3}: {4:.3f}" centre spacing; {5:.3f}" required '
                              u'for 1-1/2" insulation on each pipe.'
                              .format(key.upper(), i + 1, other.upper(), j + 1, distance, required))
    return errors


def _risers(key, fixtures):
    """Fixtures grouped by the riser they hang on: back-to-back fixtures on the two faces of one wall share it.
    [(riser (a, p), [Fixture])], in no particular order."""
    out = []
    for f in fixtures:
        ra, rp = f.con[key][1]
        for (qa, qp), group in out:
            if abs(qa - ra) < 1.0 and abs(qp - rp) < 1.0:
                group.append(f)
                break
        else:
            out.append(((ra, rp), [f]))
    return out


def _drop(pl, key, a, rp, z, group, above, tee_with=None):
    """The riser of one tap down the wall from (a, rp, z), and the stubs out to the fixtures on it. above: the run it
    hangs from (a jog along the plenum). tee_with: the next jog piece when the jog goes on past this riser (the
    riser is then the branch of a tee), else the riser turns off the jog's end with an elbow."""
    size = size_main(key, group, pl.sizes[key])[0] if len(group) > 1 else group[0].branch[key]
    levels = sorted(set(round(f.con[key][0][2], 2) for f in group), reverse=True)
    top, prev_stub = (a, rp, z), None
    for n, lz in enumerate(levels):
        here = [f for f in group if abs(f.con[key][0][2] - lz) < 0.01]
        low = (a, rp, lz)
        riser = pl.run(key, top, low, size, "sup_branch")
        if n == 0:
            if tee_with is None:
                pl.joint("elbow", key, top, "sup_branch", (above, riser))
            else:
                pl.joint("tee", key, top, "sup_branch", (above, tee_with, riser))
        else:
            pl.joint("tee", key, top, "sup_branch", (above, riser, prev_stub))
        stubs = []
        for f in here:
            c = f.con[key][0]
            if abs(c[0] - a) > 0.1 or abs(c[1] - rp) > 0.1:
                stubs.append(pl.run(key, low, c, f.branch[key], "sup_branch"))
            pl.ends.append((key, c, f.key))
        last = n == len(levels) - 1
        if len(stubs) > 2 or (not last and len(stubs) > 1):
            pl.problems.append(u"{0}: more than two fixtures on one riser at {1:g}\" - joined by hand".format(
                key.upper(), lz))
            stubs = stubs[:1]
        if last:
            if len(stubs) == 1:
                pl.joint("elbow", key, low, "sup_branch", (riser, stubs[0]))
            elif len(stubs) == 2:
                pl.joint("tee", key, low, "sup_branch", (stubs[0], stubs[1], riser))
        else:
            above, top, prev_stub = riser, low, stubs[0] if stubs else None


def _taps(key, fixtures, sign):
    """Where branches leave the main: [(a, [(rp, [Fixture])])], risers of one tap ordered out from the main."""
    taps = []
    for r, g in sorted(_risers(key, fixtures), key=lambda t: sign * t[0][0]):
        if taps and abs(taps[-1][0] - r[0]) < 1.0:
            taps[-1][1].append((r[1], g))
        else:
            taps.append((r[0], [(r[1], g)]))
    return taps


def _tap_positions(taps, sign):
    """Keep flow order while giving shared risers and then lavatories first choice of tee positions."""
    def priority(index):
        risers = taps[index][1]
        keys = [f.key.lower() for _rp, group in risers for f in group]
        rank = min([0 if k.startswith("lav") else 1 if k.startswith("wc") else
                    2 if k.startswith(("ur", "urinal")) else 3 for k in keys])
        return (0 if len(risers) > 1 else 1, rank, index)

    positions = {}
    for i in sorted(range(len(taps)), key=priority):
        target = sign * taps[i][0]
        lower = [p + (i - j) * MIN_GAP for j, p in positions.items() if j < i]
        upper = [p - (j - i) * MIN_GAP for j, p in positions.items() if j > i]
        lo, hi = max(lower) if lower else None, min(upper) if upper else None
        candidates = [target, target - OFFSET_MIN, target + OFFSET_MIN]
        if lo is not None:
            candidates.append(lo)
        if hi is not None:
            candidates.append(hi)
        valid = [x for x in candidates if (lo is None or x >= lo - 1e-6) and
                 (hi is None or x <= hi + 1e-6) and
                 (abs(x - target) < 0.1 or abs(x - target) >= OFFSET_MIN - 1e-6)]
        if not valid:
            raise ValueError(u"Water tee positions could not be separated while preserving flow order.")
        positions[i] = min(valid, key=lambda x: (abs(x - target), x))
    return [sign * positions[i] for i in range(len(taps))]


def plan(fixtures, p_main, ceiling_h, a_lo, a_hi, feed="lo", reach=None, main_z_offset=0.0, sizes=None):
    """The network for these fixtures (Fixture). feed: 'lo' / 'hi', the end of the row the supply comes from.
    reach: {key: a} - the main starts at least that far out (the tie-in it is routed to).
    main_z_offset: common vertical adjustment to both mains, in inches."""
    reach = reach or {}
    pl = Plan(sizes)
    above = ceiling_h + 12.0
    for key in KEYS:
        mine = [f for f in fixtures if key in f.con and f.branch.get(key)]
        if not mine:
            continue
        z, pm = above + MAIN_ABOVE[key] + main_z_offset, p_main + MAIN_OUT[key]
        sign = 1.0 if feed != "hi" else -1.0                  # + : the water flows toward higher a
        taps = _taps(key, mine, sign)
        positions = _tap_positions(taps, sign)
        start = positions[0] - sign * FEED_PAST
        start = min(start, a_lo - FEED_PAST) if feed != "hi" else max(start, a_hi + FEED_PAST)
        if key in reach and sign * (positions[0] - reach[key]) > 0.5:
            start = reach[key]                                # to the tie-in, not past it
        pl.feed[key] = (start, pm, z)
        prev, before = start, None
        for i, (a_r, risers) in enumerate(taps):
            served = [f for _a, rs in taps[i:] for _r, g in rs for f in g]
            dia, gpm = size_main(key, served, pl.sizes[key])
            # the tee on the main: under the riser, or moved on along the main when the last tee is too close (the
            # branch then runs back along the wall to its riser)
            a = positions[i]
            if len(risers) > 1 and abs(a - a_r) > 0.1:
                pl.problems.append(u'{0}: shared risers at {1:g}" cannot be offset safely.'.format(key.upper(), a_r))
            main = pl.run(key, (prev, pm, z), (a, pm, z), dia, "sup_main")
            if before is not None:
                j = pl.joints[before[0]]
                pl.joints[before[0]] = j[:4] + ((before[1], main, before[2]),)
            inside = next(d for n, d, _od in pl.sizes[key] if abs(n - dia) < 1e-6)
            pl.lines.append(u"{0} main to {1}: {2} ({3:.1f} gpm, {4:.1f} fps)".format(
                key.upper(), u" + ".join(f.key for _r, g in risers for f in g), P.fmt_pipe(dia), gpm,
                gpm / (2.448 * inside * inside)))
            prev = a
            last = i == len(taps) - 1
            at = (a, pm, z)
            # the jog out over the wall, through every riser of this tap, farthest last
            risers = sorted(risers, key=lambda r: abs(r[0] - pm))
            if abs(risers[0][0] - pm) <= 0.5:
                pl.problems.append(u"{0}: a riser right under the main at {1:g}\" - joined by hand".format(
                    key.upper(), a))
                continue
            here, jogs = (a, pm, z), []
            for k, (rp, g) in enumerate(risers):
                served = [f for _r, gg in risers[k:] for f in gg]
                size = size_main(key, served, pl.sizes[key])[0] if len(served) > 1 else served[0].branch[key]
                jogs.append(pl.run(key, here, (a, rp, z), size, "sup_branch"))
                here = (a, rp, z)
            first = jogs[0]
            if abs(a - a_r) > 0.1:                      # moved: back along the wall to the riser
                back = pl.run(key, here, (a_r, risers[0][0], z), size, "sup_branch")
                pl.joint("elbow", key, here, "sup_branch", (jogs[-1], back))
                jogs[-1] = back
            if last:
                pl.joint("elbow", key, at, "sup_main", (main, first))
            else:
                pl.joints.append(("tee", key, at, "sup_main", (main, None, first)))
                before = (len(pl.joints) - 1, main, first)
            for k, (rp, g) in enumerate(risers):
                _drop(pl, key, a_r, rp, z, g, jogs[k], jogs[k + 1] if k + 1 < len(jogs) else None)
    return pl


def total_length_ft(pl, key=None):
    n = 0.0
    for k, a, b, _d, _r in pl.runs:
        if key is None or k == key:
            n += sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5
    return n / 12.0
