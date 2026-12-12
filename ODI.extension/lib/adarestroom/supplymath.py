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
(IPC 604.5). supply.py draws what plan() returns in Revit."""

from adarestroom import plumbing as P

KEYS = ("cw", "hw")
MAIN_ABOVE = {"cw": 6.0, "hw": 9.0}      # above the plenum line (ceiling + 12"): HW passes over CW
MAIN_OUT = {"cw": 6.0, "hw": 10.0}       # mains this far into the plenum from the wet wall's chase centre
FEED_PAST = 12.0                         # the main goes on this far past the first branch, open for the supply
MIN_GAP = 4.0                            # branches closer than this along one main cannot each have a tee
MIN_MAIN = {"cw": 0.75, "hw": 0.5}       # IPC 604: 3/4" building supply; hot main as its branches
MAX_VEL = {"cw": P.MAX_VEL_COLD, "hw": P.MAX_VEL_HOT}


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


def size_main(key, fixtures):
    """Main size (in) for the fixtures it serves, and the demand (gpm)."""
    if not fixtures:
        return None, 0.0
    valve = key == "cw" and any(f.valve for f in fixtures)
    wsfu = sum(f.wsfu if key == "cw" else f.wsfu_h for f in fixtures)
    gpm = P.demand_gpm(wsfu, valve)
    least = max([MIN_MAIN[key]] + [f.branch.get(key) or 0.0 for f in fixtures])
    return P.pipe_for_flow(gpm, MAX_VEL[key], min_size=least), gpm


class Plan(object):
    def __init__(self):
        self.runs = []          # (key, a, b, dia, role): a, b row points
        self.joints = []        # (kind, key, at, role, (run, run, branch)): elbow (2 runs) / tee, run indexes
        self.ends = []          # (key, connector point, fixture key): where a branch ends on a fixture
        self.feed = {}          # key -> the main's open end (row point), for the building supply
        self.lines = []         # what the report says
        self.problems = []

    def run(self, key, a, b, dia, role):
        self.runs.append((key, a, b, dia, role))
        return len(self.runs) - 1

    def joint(self, kind, key, at, role, pieces):
        self.joints.append((kind, key, at, role, tuple(pieces)))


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
    size = size_main(key, group)[0] if len(group) > 1 else group[0].branch[key]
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


def plan(fixtures, p_main, ceiling_h, a_lo, a_hi, feed="lo"):
    """The network for these fixtures (Fixture). feed: 'lo' / 'hi', the end of the row the supply comes from."""
    pl = Plan()
    above = ceiling_h + 12.0
    for key in KEYS:
        mine = [f for f in fixtures if key in f.con and f.branch.get(key)]
        if not mine:
            continue
        z, pm = above + MAIN_ABOVE[key], p_main + MAIN_OUT[key]
        sign = 1.0 if feed != "hi" else -1.0                  # + : the water flows toward higher a
        taps = _taps(key, mine, sign)
        for (x, g), (y, h) in zip(taps, taps[1:]):
            if abs(y - x) < MIN_GAP:
                pl.problems.append(u"{0}: branches of {1} closer than {2:g}\" along the main".format(
                    key.upper(), u" and ".join(f.key for _r, gg in g + h for f in gg), MIN_GAP))
        start = taps[0][0] - sign * FEED_PAST
        start = min(start, a_lo - FEED_PAST) if feed != "hi" else max(start, a_hi + FEED_PAST)
        pl.feed[key] = (start, pm, z)
        prev, before = start, None
        for i, (a, risers) in enumerate(taps):
            served = [f for _a, rs in taps[i:] for _r, g in rs for f in g]
            dia, gpm = size_main(key, served)
            main = pl.run(key, (prev, pm, z), (a, pm, z), dia, "sup_main")
            if before is not None:
                j = pl.joints[before[0]]
                pl.joints[before[0]] = j[:4] + ((before[1], main, before[2]),)
            pl.lines.append(u"{0} main to {1}: {2} ({3:.1f} gpm, {4:.1f} fps)".format(
                key.upper(), u" + ".join(f.key for _r, g in risers for f in g), P.fmt_pipe(dia), gpm,
                P.velocity(gpm, dia)))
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
                size = size_main(key, served)[0] if len(served) > 1 else served[0].branch[key]
                jogs.append(pl.run(key, here, (a, rp, z), size, "sup_branch"))
                here = (a, rp, z)
            if last:
                pl.joint("elbow", key, at, "sup_main", (main, jogs[0]))
            else:
                pl.joints.append(("tee", key, at, "sup_main", (main, None, jogs[0])))
                before = (len(pl.joints) - 1, main, jogs[0])
            for k, (rp, g) in enumerate(risers):
                _drop(pl, key, a, rp, z, g, jogs[k], jogs[k + 1] if k + 1 < len(jogs) else None)
    return pl


def total_length_ft(pl, key=None):
    n = 0.0
    for k, a, b, _d, _r in pl.runs:
        if key is None or k == key:
            n += sum((x - y) ** 2 for x, y in zip(a, b)) ** 0.5
    return n / 12.0
