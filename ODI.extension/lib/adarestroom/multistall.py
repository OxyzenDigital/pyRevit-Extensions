# -*- coding: utf-8 -*-
"""A multi-user (multi-stall) toilet room: an accessible stall, an ambulatory stall where the room needs one, more
stalls, urinals with screens, and a row of lavatories. Pure Python, inches, the restroom frame of layout.py:

    u   along the back wall, from the left wall (0) to the right wall (W)
    v   from the back wall (0) to the front wall (D); the entry door is in the front wall, at its right end

    back wall    [accessible stall][ambulatory stall][stalls...][urinals with screens]
                 aisle: 60" turning space, the stall doors swing into it
    front wall   [lavatories...]                                       [entry door]

The size follows from what is in it (plan()), or is given (a room you have) and checked. The rules, marked as in
docs/ADARestroom/01_Design.md section 4:

    ADA 604.8.1.1   accessible stall 60" wide, 56" deep (wall-hung WC) / 59" (floor-mounted) minimum
    ADA 604.8.1.2   its door 32" clear, in the front partition within 4" of the side away from the WC, out-swing
    ADA 604.8.1.4   toe clearance 9" high under the partitions (they stand 12" off the floor)
    ADA 604.8.2     ambulatory stall 35"-37" wide, 60" deep, out-swing door, grab bars both sides
    ADA 604.2       WC centreline 16"-18" from the side wall; 17"-19" in an ambulatory stall
    ADA 213.3.1     an ambulatory stall as well where a room has 6 or more WCs and urinals
    ADA 213.3.3     one urinal at 17" rim where there is more than one; ADA 605.2
    ADA 213.3.4     one lavatory at 34" rim with knee clearance; ADA 606
    ADA 304.3       60" turning space; ADA 404.2.4 entry door maneuvering clearance
    IPC 405.3.1     WC / urinal 15" to a side wall or partition, 30" centre to centre
    IPC 405.3.3     WC compartment 30" x 60" at least
    IPC 405.3.4     screens between urinals, 18" from the wall (check your edition)"""

from adarestroom import catalog as C
from adarestroom import rules as R
from adarestroom.layout import Clearance, Item, Rect

Check = R.Check

PANEL = 1.0                    # partition panel / pilaster thickness
OFF_FLOOR = 12.0               # partitions stand this far off the floor (toe clearance)
PART_H = 70.0                  # partition top above that
ACC_W = 60.0                   # accessible stall width
AMB_W = 36.0                   # ambulatory stall width (35-37)
STD_W = 36.0                   # other stalls
STALL_D = 60.0                 # stall depth (front of the partitions), at least the accessible minimum
ACC_DOOR = 36.0                # accessible stall door leaf (32" clear)
AMB_DOOR = 34.0                # ambulatory stall door leaf (32" clear)
STD_DOOR = 24.0                # other stalls, in-swing
DOOR_STOP = 2.0                # leaf minus clear opening, partition doors
SCREEN_D = 18.0                # urinal screen depth from the wall
AISLE = 60.0                   # stall fronts to the lavatories: the turning space
URINAL_CC = 30.0
SIDE_MIN = 15.0
LAV_GAP = 6.0                  # between lavatory bodies
ENTRY_LEAF = 36.0
ENTRY_HINGE = 4.0              # entry door hinge jamb to the right wall
LATCH_PUSH = 12.0              # push side latch clearance with closer and latch (ADA 404.2.4.1)
PUSH_DEPTH = 48.0


class Counts(object):
    """What one room holds: from fixturecount.Count, or typed."""

    def __init__(self, wc, urinals=0, lav=1, ambulatory=None):
        self.wc = max(1, int(wc))
        self.urinals = max(0, int(urinals))
        self.lav = max(1, int(lav))
        if ambulatory is None:
            ambulatory = 1 if self.wc + self.urinals >= 6 and self.wc >= 2 else 0
        self.ambulatory = 1 if ambulatory and self.wc >= 2 else 0

    @classmethod
    def of(cls, count):
        return cls(count.wc, count.urinals, count.lav, count.ambulatory)


class MultiLayout(object):
    """A planned multi-stall room. Mirrors layout.Layout where the window and the builder read it."""

    multi = True

    def __init__(self, counts, W, D, wc, lav, urinal, sex):
        self.counts = counts
        self.W, self.D = float(W), float(D)
        self.wc_spec, self.lav_spec, self.urinal_spec = wc, lav, urinal
        self.sex = sex
        self.stalls = []          # dict(kind, u0, u1, depth, wc_u, door=(u0, u1, swing, hinge_u))
        self.urinals = []         # u of each urinal centreline
        self.screens = []         # u of each screen
        self.lavs = []            # u of each lavatory centreline
        self.door = None          # entry: dict(u0, u1, swing, man=Rect)
        self.turning = None       # (u, v)
        self.items = []
        self.clearances = []
        self.checks = []

    @property
    def area_sf(self):
        return self.W * self.D / 144.0

    @property
    def passed(self):
        return all(c.ok or c.severity == "warn" for c in self.checks)

    @property
    def failures(self):
        return [c for c in self.checks if not c.ok and c.severity == "fail"]

    @property
    def warnings(self):
        return [c for c in self.checks if not c.ok and c.severity == "warn"]

    def item(self, key):
        for it in self.items:
            if it.key == key:
                return it
        return None

    def describe(self):
        bits = [u"{0} stall{1} ({2})".format(len(self.stalls), u"" if len(self.stalls) == 1 else u"s",
                                             u", ".join(s["kind"] for s in self.stalls))]
        if self.urinals:
            bits.append(u"{0} urinal{1}".format(len(self.urinals), u"" if len(self.urinals) == 1 else u"s"))
        bits.append(u"{0} lavator{1}".format(len(self.lavs), u"y" if len(self.lavs) == 1 else u"ies"))
        return u"{0} x {1} clear ({2:.1f} sf), {3}'s room: {4}".format(
            C.fmt_ft_in(self.W), C.fmt_ft_in(self.D), self.area_sf, self.sex.capitalize() if self.sex else u"Multi-user",
            u", ".join(bits))


def _stall_widths(counts):
    out = [("accessible", ACC_W)]
    if counts.ambulatory:
        out.append(("ambulatory", AMB_W))
    out += [("standard", STD_W)] * (counts.wc - 1 - counts.ambulatory)
    return out


DRAIN_CLEAR = 15.0             # a lavatory's drain this far along the row from a back-wall fixture's: the wyes fit


def _wc_u(kind, u0, w):
    return u0 + 17.0 if kind == "accessible" else u0 + w / 2.0


def back_fixtures(counts):
    """u of the WCs and urinals along the back wall (their drains join the main there)."""
    out, u = [], 0.0
    for kind, w in _stall_widths(counts):
        out.append(_wc_u(kind, u, w))
        u += w
    out += [u + SIDE_MIN + URINAL_CC * i for i in range(counts.urinals)]
    return out, u


def lav_positions(counts, lav):
    """Lavatory centrelines on the front wall: 30" apart or more, set along the row so that no lavatory's drain
    meets the main within DRAIN_CLEAR of a WC's or urinal's (the wyes on the main need the room), as short a row
    as that allows."""
    back, _end = back_fixtures(counts)
    base = max(URINAL_CC, lav.width + LAV_GAP)
    first = max(SIDE_MIN, lav.width / 2.0 + 2.0)
    best = None
    for step in [base + 2.0 * i for i in range(13)]:
        for s in [first + float(i) for i in range(61)]:
            pos = [s + step * k for k in range(counts.lav)]
            near = min([abs(a - b) for a in pos for b in back] or [DRAIN_CLEAR])
            key = (-min(near, DRAIN_CLEAR), pos[-1])
            if best is None or key < best[0]:
                best = (key, pos)
        if best[0][0] <= -DRAIN_CLEAR:
            break
    return best[1]


def needed_size(counts, wc=None, lav=None, urinal=None):
    """(W, D) the room needs for these counts."""
    lav = lav or C.LAVATORIES[0]
    _b, back = back_fixtures(counts)
    if counts.urinals:
        back += SIDE_MIN + URINAL_CC * (counts.urinals - 1) + SIDE_MIN
    last_edge = lav_positions(counts, lav)[-1] + lav.width / 2.0
    front = last_edge + LATCH_PUSH + ENTRY_LEAF + ENTRY_HINGE
    return max(back, front), STALL_D + AISLE + lav.depth


def plan(counts, W=None, D=None, wc=None, lav=None, urinal=None, sex="men"):
    """The room for these Counts, at the size it needs or at (W, D) when given (then checked against it)."""
    wc = wc or C.WATER_CLOSETS[0]
    lav = lav or C.LAVATORIES[0]
    urinal = urinal or (C.URINALS[0] if counts.urinals else None)
    nW, nD = needed_size(counts, wc, lav, urinal)
    lay = MultiLayout(counts, W or nW, D or nD, wc, lav, urinal, sex)
    W, D = lay.W, lay.D
    # stalls along the back wall, from the left
    u = 0.0
    for n, (kind, w) in enumerate(_stall_widths(counts)):
        u0, u1 = u, u + w
        wc_u = _wc_u(kind, u0, w)
        if kind == "accessible":                          # WC 16-18 from the side wall
            door = (u1 - PANEL - ACC_DOOR, u1 - PANEL, "out", u1 - PANEL)
        elif kind == "ambulatory":                        # WC 17-19 from either side
            door = (u0 + PANEL, u0 + PANEL + AMB_DOOR, "out", u0 + PANEL)
        else:
            a = u0 + (w - STD_DOOR) / 2.0
            door = (a, a + STD_DOOR, "in", a)
        lay.stalls.append({"kind": kind, "u0": u0, "u1": u1, "depth": STALL_D, "wc_u": wc_u, "door": door,
                           "key": "stall{0}".format(n + 1)})
        u = u1
    stalls_end = u
    for i in range(counts.urinals):
        lay.urinals.append(stalls_end + SIDE_MIN + URINAL_CC * i)
    lay.screens = [(a + b) / 2.0 for a, b in zip(lay.urinals, lay.urinals[1:])]
    lay.lavs = lav_positions(counts, lav)
    e1 = W - ENTRY_HINGE
    e0 = e1 - ENTRY_LEAF
    lay.door = {"u0": e0, "u1": e1, "swing": "in", "leaf": ENTRY_LEAF,
                "man": Rect(e0 - LATCH_PUSH, D - PUSH_DEPTH, e1, D)}
    lay.turning = ((W / 2.0), STALL_D + AISLE / 2.0)
    _items(lay)
    lay.checks = checks(lay)
    return lay


def _items(lay):
    W, D = lay.W, lay.D
    wc, lav, ur = lay.wc_spec, lay.lav_spec, lay.urinal_spec
    for s in lay.stalls:
        k = s["key"]
        it = Item(k + "_wc", wc.Label, wc.family, wall="back", along=s["wc_u"], width=wc.width, proj=wc.depth,
                  z0=0.0, z1=wc.seat, plane="wall", stall=k, kind=s["kind"])
        it.u, it.v = s["wc_u"], 0.0
        it.rect = Rect(s["wc_u"] - wc.width / 2.0, 0.0, s["wc_u"] + wc.width / 2.0, wc.depth)
        lay.items.append(it)
        # partitions: the side panel at the stall's right edge (the room's walls close the ends), the front
        if s["u1"] < W - 0.5:                         # the room's walls close the ends
            p = Item(k + "_panel", u"Partition panel", "ODI - Toilet Partition", u=s["u1"], v=s["depth"] / 2.0,
                     plane="floor", kind="panel", length=s["depth"], dir="v")
            p.rect = Rect(s["u1"] - PANEL / 2.0, 0.0, s["u1"] + PANEL / 2.0, s["depth"])
            lay.items.append(p)
        d0, d1, swing, hinge = s["door"]
        for a, b, part in ((s["u0"], d0, "front_a"), (d1, s["u1"], "front_b")):
            if b - a > 0.5:
                f = Item(k + "_" + part, u"Partition front", "ODI - Toilet Partition", u=(a + b) / 2.0,
                         v=s["depth"], plane="floor", kind="pilaster", length=b - a, dir="u")
                f.rect = Rect(a, s["depth"] - PANEL / 2.0, b, s["depth"] + PANEL / 2.0)
                lay.items.append(f)
        dr = Item(k + "_door", u"Stall door", "ODI - Toilet Partition", u=(d0 + d1) / 2.0, v=s["depth"],
                  plane="floor", kind="door", length=d1 - d0, swing=swing, hinge=hinge, dir="u")
        dr.rect = Rect(d0, s["depth"] - PANEL / 2.0, d1, s["depth"] + PANEL / 2.0)
        lay.items.append(dr)
        # grab bars: accessible - side wall 42" + rear 36"; ambulatory - both sides 42"
        if s["kind"] == "accessible":
            lay.items.append(Item(k + "_grab_side", u"Grab bar 42\"", "ODI - ADA Grab Bar", wall="left",
                                  along=12.0 + 21.0, width=42.0, proj=3.0, z0=33.0, z1=36.0, plane="wall"))
            lay.items.append(Item(k + "_grab_rear", u"Grab bar 36\"", "ODI - ADA Grab Bar", wall="back",
                                  along=s["wc_u"] + 6.0, width=36.0, proj=3.0, z0=33.0, z1=36.0, plane="wall"))
            lay.clearances.append(Clearance("wc_clear", u"WC clearance 60\" x 56\" (ADA 604.3)",
                                            rect=Rect(s["u0"], 0.0, s["u0"] + 60.0, 56.0), owner=k + "_wc"))
        elif s["kind"] == "ambulatory":
            for side, uu in (("a", s["u0"] + PANEL / 2.0), ("b", s["u1"] - PANEL / 2.0)):
                g = Item(k + "_grab_" + side, u"Grab bar 42\"", "ODI - ADA Grab Bar", u=uu, v=33.0, plane="floor",
                         kind="grab_partition", length=42.0, dir="v", z0=33.0, z1=36.0)
                lay.items.append(g)
    for i, a in enumerate(lay.urinals):
        it = Item("urinal{0}".format(i + 1), ur.Label, ur.family, wall="back", along=a, width=ur.width,
                  proj=ur.depth, z0=0.0, z1=ur.rim, plane="wall")
        it.u, it.v = a, 0.0
        it.rect = Rect(a - ur.width / 2.0, 0.0, a + ur.width / 2.0, ur.depth)
        lay.items.append(it)
        lay.clearances.append(Clearance("urinal{0}_cfs".format(i + 1), u"Urinal clear floor space 30\" x 48\" (ADA 605.3)",
                                        rect=Rect(a - 15.0, ur.depth, a + 15.0, ur.depth + 48.0), owner=it.key))
    for i, a in enumerate(lay.screens):
        sc = Item("screen{0}".format(i + 1), u"Urinal screen", "ODI - Toilet Partition", u=a, v=SCREEN_D / 2.0,
                  plane="floor", kind="screen", length=SCREEN_D, dir="v")
        sc.rect = Rect(a - PANEL / 2.0, 0.0, a + PANEL / 2.0, SCREEN_D)
        lay.items.append(sc)
    for i, a in enumerate(lay.lavs):
        it = Item("lav{0}".format(i + 1), lav.Label, lav.family, wall="front", along=a, width=lav.width,
                  proj=lav.depth, z0=0.0, z1=lav.rim, plane="wall")
        it.u, it.v = a, D
        it.rect = Rect(a - lav.width / 2.0, D - lav.depth, a + lav.width / 2.0, D)
        lay.items.append(it)
        lay.clearances.append(Clearance("lav{0}_cfs".format(i + 1), u"Lavatory clear floor space 30\" x 48\" (ADA 606.2)",
                                        rect=Rect(a - 15.0, D - lav.depth + 17.0 - 48.0, a + 15.0, D - lav.depth + 17.0),
                                        owner=it.key))
    lay.clearances.append(Clearance("turning", u"60\" turning space (ADA 304.3)", circle=(lay.turning[0],
                                                                                         lay.turning[1], 30.0)))


def _ok_between(x, lo, hi):
    return lo - R.TOL <= x <= hi + R.TOL


def checks(lay):
    ch = []
    W, D = lay.W, lay.D
    wc = lay.wc_spec
    nW, nD = needed_size(lay.counts, wc, lay.lav_spec, lay.urinal_spec)
    ch.append(Check(W >= nW - R.TOL and D >= nD - R.TOL, "Size",
                    u"Room {0} x {1}; what it holds needs {2} x {3}".format(
                        C.fmt_ft_in(W), C.fmt_ft_in(D), C.fmt_ft_in(nW), C.fmt_ft_in(nD))))
    need_d = 56.0 if wc.wall_hung else 59.0
    for s in lay.stalls:
        w, d = s["u1"] - s["u0"], s["depth"]
        d0, d1, swing, _h = s["door"]
        clear = d1 - d0 - DOOR_STOP
        k = (s["key"] + "_wc",)
        if s["kind"] == "accessible":
            ch.append(Check(w >= ACC_W - R.TOL and d >= need_d - R.TOL, "ADA 604.8.1.1",
                            u"Accessible stall {0:g}\" wide x {1:g}\" deep ({2:g}\" x {3:g}\" min)".format(
                                w, d, ACC_W, need_d), keys=k))
            ch.append(Check(_ok_between(s["wc_u"] - s["u0"], 16.0, 18.0), "ADA 604.2",
                            u"Accessible stall: WC centreline {0:g}\" from the side wall (16\"-18\")".format(
                                s["wc_u"] - s["u0"]), keys=k))
            ch.append(Check(clear >= C.DOOR_CLEAR_MIN - R.TOL and s["u1"] - d1 <= 4.0 + R.TOL and swing == "out",
                            "ADA 604.8.1.2",
                            u"Accessible stall door: {0:g}\" clear, {1:g}\" from the side away from the WC (4\" max), "
                            u"swings {2}".format(clear, s["u1"] - d1, swing), keys=(s["key"] + "_door",)))
            ch.append(Check(s["u0"] < R.TOL, "ADA 604.8.1.1", u"Accessible stall in the corner: the room's wall is "
                                                               u"its side wall for the grab bar", keys=k))
        elif s["kind"] == "ambulatory":
            ch.append(Check(_ok_between(w, 35.0, 37.0) and d >= 60.0 - R.TOL, "ADA 604.8.2",
                            u"Ambulatory stall {0:g}\" wide (35\"-37\") x {1:g}\" deep (60\" min)".format(w, d), keys=k))
            ch.append(Check(_ok_between(s["wc_u"] - s["u0"], 17.0, 19.0), "ADA 604.2",
                            u"Ambulatory stall: WC centreline {0:g}\" from the partition (17\"-19\")".format(
                                s["wc_u"] - s["u0"]), keys=k))
            ch.append(Check(clear >= C.DOOR_CLEAR_MIN - R.TOL and swing == "out", "ADA 604.8.2",
                            u"Ambulatory stall door {0:g}\" clear, swings {1}".format(clear, swing),
                            keys=(s["key"] + "_door",)))
        else:
            ch.append(Check(w >= 30.0 - R.TOL and d >= 60.0 - R.TOL, "IPC 405.3.3",
                            u"Stall {0:g}\" x {1:g}\" (30\" x 60\" min)".format(w, d), keys=k))
            ch.append(Check(w - (s["wc_u"] - s["u0"]) >= SIDE_MIN - R.TOL and s["wc_u"] - s["u0"] >= SIDE_MIN - R.TOL,
                            "IPC 405.3.1", u"Stall WC 15\" or more from each partition", keys=k))
    ch.append(Check(OFF_FLOOR >= 9.0, "ADA 604.8.1.4", u"Partitions {0:g}\" off the floor: toe clearance 9\" "
                                                        u"high".format(OFF_FLOOR)))
    if lay.counts.wc + lay.counts.urinals >= 6 and lay.counts.wc >= 2:
        ch.append(Check(any(s["kind"] == "ambulatory" for s in lay.stalls), "ADA 213.3.1",
                        u"6 or more WCs and urinals: an ambulatory stall as well as the accessible one"))
    stalls_end = lay.stalls[-1]["u1"] if lay.stalls else 0.0
    for i, a in enumerate(lay.urinals):
        prev = stalls_end if i == 0 else lay.urinals[i - 1]
        gap = a - prev
        need = SIDE_MIN if i == 0 else URINAL_CC
        ch.append(Check(gap >= need - R.TOL, "IPC 405.3.1",
                        u"Urinal {0}: {1:g}\" from the {2} ({3:g}\" min)".format(
                            i + 1, gap, u"stall partition" if i == 0 else u"next urinal", need),
                        keys=("urinal{0}".format(i + 1),)))
    if lay.urinals:
        ch.append(Check(W - lay.urinals[-1] >= SIDE_MIN - R.TOL, "IPC 405.3.1",
                        u"Last urinal {0:g}\" from the side wall (15\" min)".format(W - lay.urinals[-1]),
                        keys=("urinal{0}".format(len(lay.urinals)),)))
        if len(lay.urinals) > 1:
            ch.append(Check(lay.urinal_spec.rim <= C.URINAL_RIM_MAX + R.TOL, "ADA 213.3.3",
                            u"An accessible urinal: rim {0:g}\" (17\" max)".format(lay.urinal_spec.rim)))
            ch.append(Check(len(lay.screens) == len(lay.urinals) - 1, "IPC 405.3.4",
                            u"Screens between the urinals, {0:g}\" from the wall".format(SCREEN_D)))
    ch.append(Check(lay.lav_spec.rim <= C.LAV_RIM_MAX + R.TOL and lay.lav_spec.knee >= C.LAV_KNEE_MIN - R.TOL,
                    "ADA 213.3.4", u"An accessible lavatory: rim {0:g}\" (34\" max), knee clearance {1:g}\"".format(
                        lay.lav_spec.rim, lay.lav_spec.knee)))
    aisle = D - lay.lav_spec.depth - STALL_D
    ch.append(Check(aisle >= 60.0 - R.TOL, "ADA 304.3",
                    u"Aisle {0:g}\" between the stall fronts and the lavatories: the 60\" turning space".format(aisle)))
    man = lay.door["man"]
    hit = [it.key for it in lay.items if it.rect is not None and R.overlaps(it.rect, man)]
    ch.append(Check(not hit, "ADA 404.2.4", u"Entry door maneuvering clearance (48\" push side, 12\" latch side) "
                                             u"clear" + (u": " + u", ".join(hit) if hit else u""), keys=tuple(hit)))
    lav_end = max(lay.lavs) + lay.lav_spec.width / 2.0 if lay.lavs else 0.0
    ch.append(Check(lav_end <= lay.door["u0"] - LATCH_PUSH + R.TOL, "ADA 404.2.4",
                    u"Lavatories clear of the entry door's latch side"))
    acc = [s for s in lay.stalls if s["kind"] == "accessible"]
    if acc:
        s = acc[0]
        d0 = s["door"][0]
        ch.append(Check(D - lay.lav_spec.depth - s["depth"] >= 60.0 - R.TOL and d0 - 18.0 >= -R.TOL, "ADA 404.2.4",
                        u"Accessible stall door: 60\" deep and 18\" past the latch clear in front of it (pull side)",
                        keys=(s["key"] + "_door",)))
    return ch
