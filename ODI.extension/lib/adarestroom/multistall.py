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
    IPC 405.3.5     a wall or partition at each side of a urinal, 18" from the wall or 6" past the urinal, whichever is
                    more, from 12" to 60" off the floor (2024 numbering)
    Privacy         no urinal in view from the corridor when the entry door opens (good practice, a warning)
    ODI             a baby changing station on a wall of the walkway (not in a stall row), its 30" x 48" clear floor
                    space (ADA 305, parallel approach) clear and out of the entry door's maneuvering clearance; where
                    no wall has room, the walkway is made deeper for it: a space of its own"""

import copy

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import rules as R
from adarestroom import sprites as SP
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
LATCH_PULL = 18.0              # pull side, the entry door swinging into the room (ADA 404.2.4.1, front approach)
PULL_DEPTH = 60.0
EYE_OUT = 48.0                 # someone passing in the corridor, this far from the entry door


PARTITION = "ODI - Toilet Partition"
BABY_CFS = (48.0, 30.0)        # baby station: clear floor space along the wall x deep, in front of the open table
BABY_STEP = 3.0                # spots tried along a wall
BABY_GROW = (6.0, 60.0)        # a deeper walkway for it, in steps up to this much: its own space


class Counts(object):
    """What one room holds: from fixturecount.Count, or the stall setup. std_w: width of the other stalls; depth: of all."""

    def __init__(self, wc, urinals=0, lav=1, ambulatory=None, std_w=STD_W, depth=STALL_D):
        self.std_w, self.depth = float(std_w), float(depth)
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
    """A multi-stall room made from a state (start_state / multiedit): items, clearances and checks for what is
    where. The state is the room as arranged - by plan() or by hand - and is never re-planned here."""

    multi = True

    def __init__(self, state):
        self.state = state
        self.W, self.D = float(state["W"]), float(state["D"])
        self.wc_spec = C.by_key(C.WATER_CLOSETS, state["wc"], C.WATER_CLOSETS[0])
        self.lav_spec = C.by_key(C.LAVATORIES, state["lav"], C.LAVATORIES[0])
        self.urinal_spec = C.by_key(C.URINALS, state.get("urinal"), C.URINALS[0])
        self.sex = state.get("sex")
        self.counts = Counts(*state["need"])            # what the fixture count asks for
        self.stalls = []          # dict(key, kind, u0, u1, depth, wc_u, hand, door=(u0, u1, swing, hinge_u))
        self.urinals = []         # u of each urinal centreline (keys: urinal_keys)
        self.urinal_keys = []
        self.screens = []         # u of each screen
        self.lavs = []            # dict(key, wall, along)
        self.door = None          # entry: dict(wall, along, u0, u1 (along the wall), swing, hinge, leaf, man=Rect)
        self.turning = None       # (u, v) of the 60" circle, None when there is no room for one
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
    out += [("standard", counts.std_w)] * (counts.wc - 1 - counts.ambulatory)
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
    front = last_edge + LATCH_PULL + ENTRY_LEAF + ENTRY_HINGE
    return max(back, front), counts.depth + AISLE + lav.depth


def start_state(counts, W=None, D=None, wc=None, lav=None, urinal=None, sex="men"):
    """The starting arrangement (a state) for these Counts: stalls from the left of the back wall, the accessible
    one in the corner, urinals past them, lavatories on the front wall, the entry door at its right end. At the
    size it needs, or at (W, D) when given."""
    wc = wc or C.WATER_CLOSETS[0]
    lav = lav or C.LAVATORIES[0]
    urinal = urinal or (C.URINALS[0] if counts.urinals else None)
    nW, nD = needed_size(counts, wc, lav, urinal)
    W, D = float(W or nW), float(D or nD)
    st = {"W": W, "D": D, "sex": sex, "wc": wc.Key, "lav": lav.Key, "urinal": urinal.Key if urinal else None,
          "need": [counts.wc, counts.urinals, counts.lav, counts.ambulatory],
          "stalls": [], "urinals": [], "lavs": [], "door": None, "n": {}}
    u = 0.0
    for n, (kind, w) in enumerate(_stall_widths(counts)):
        st["stalls"].append({"key": "stall{0}".format(n + 1), "kind": kind, "u0": u, "w": w, "depth": counts.depth,
                             "hand": "left"})
        u += w
    for i in range(counts.urinals):
        st["urinals"].append({"key": "urinal{0}".format(i + 1), "u": u + SIDE_MIN + URINAL_CC * i})
    for i, a in enumerate(lav_positions(counts, lav)):
        st["lavs"].append({"key": "lav{0}".format(i + 1), "wall": "front", "along": a})
    st["door"] = {"wall": "front", "along": W - ENTRY_HINGE - ENTRY_LEAF / 2.0, "swing": "in", "hinge": "hi",
                  "leaf": ENTRY_LEAF}
    st["n"] = {"stall": len(st["stalls"]), "urinal": len(st["urinals"]), "lav": len(st["lavs"])}
    return st


def mirrored(state):
    """The arrangement the other way round, left for right."""
    st = copy.deepcopy(state)
    W, other = float(st["W"]), {"left": "right", "right": "left"}
    for s in st["stalls"]:
        s["u0"], s["hand"] = W - s["u0"] - s["w"], other[s.get("hand", "left")]
    for x in st["urinals"]:
        x["u"] = W - x["u"]
    for x in st["lavs"] + ([st["door"]] if st.get("door") else []) + ([st["baby"]] if st.get("baby") else []):
        if x["wall"] in ("back", "front"):
            x["along"] = W - x["along"]
            if "hinge" in x:
                x["hinge"] = "lo" if x["hinge"] == "hi" else "hi"
        else:
            x["wall"] = other[x["wall"]]
    return st


def entry_door(W, end, leaf=ENTRY_LEAF):
    """The entry door in the front wall, its hinge by the right ("hi") or left ("lo") corner."""
    a = ENTRY_HINGE + leaf / 2.0
    return {"wall": "front", "along": W - a if end == "hi" else a, "swing": "in", "hinge": end, "leaf": leaf}


def _lav_row(n, lav, lo, hi, avoid, from_hi):
    """n lavatory centres between lo and hi, packed from one end, off the back wall's drains where that fits."""
    step, first = max(URINAL_CC, lav.width + LAV_GAP), max(SIDE_MIN, lav.width / 2.0 + 2.0)
    best = None
    for s in range(0, int(hi - lo - 2 * first - step * (n - 1)) + 1):
        pos = [(hi - first - s - step * k) if from_hi else (lo + first + s + step * k) for k in range(n)]
        near = min([abs(a - b) for a in pos for b in avoid] or [DRAIN_CLEAR])
        if best is None or min(near, DRAIN_CLEAR) > best[0]:
            best = (min(near, DRAIN_CLEAR), pos)
        if near >= DRAIN_CLEAR:
            break
    return best[1] if best else None


def _lav_sets(st, lav, n):
    """Ways to stand n lavatories with the stalls and the entry door where they are: [[(wall, along)]]: in a row on the
    front wall, on a side wall in front of the stalls, or on both."""
    W, D, d = float(st["W"]), float(st["D"]), st["door"]
    back = [_stall(s, W)["wc_u"] for s in st["stalls"]] + [x["u"] for x in st["urinals"]]
    a0, a1 = d["along"] - d["leaf"] / 2.0, d["along"] + d["leaf"] / 2.0
    latch = LATCH_PULL if d["swing"] == "in" else LATCH_PUSH
    lo, hi = (a0 - latch, a1) if d["hinge"] == "hi" else (a0, a1 + latch)
    runs = [(0.0, lo, False), (hi, W, True)] if d["wall"] == "front" else [(0.0, W, False)]
    front = max(s["depth"] for s in st["stalls"])
    out, pad = [], lav.width / 2.0 + 2.0 - SIDE_MIN
    for k in range(n, -1, -1):                          # k of them on the front wall
        rows = []
        for r0, r1, from_hi in runs:
            row = _lav_row(k, lav, r0 - (max(0.0, pad) if from_hi else 0.0), r1 + (max(0.0, pad) if not from_hi else 0.0),
                           back, from_hi) if k else []
            if row is not None and [("front", a) for a in row] not in rows:
                rows.append([("front", a) for a in row])
        sides = [[]] if k == n else []
        if k < n:
            for w in ("left", "right"):
                row = _lav_row(n - k, lav, front, D, (), True)
                if row:
                    sides.append([(w, a) for a in row])
        out += [a + b for a in rows for b in sides]
    return out


SMALLER = {"men": ((2, 1, 2), (2, 1, 1), (1, 1, 1), (1, 0, 1)), "women": ((3, 0, 2), (2, 0, 2), (2, 0, 1), (1, 0, 1))}


def first_counts(sex, **kw):
    """A room to start from when no occupant load is typed."""
    n = SMALLER.get(sex, SMALLER["men"])[0]
    return Counts(n[0], n[1], n[2], **kw)


def arrange(counts, W=None, D=None, wc=None, lav=None, urinal=None, sex="men", door=None, obstacles=(), ends=("hi", "lo"),
            sides=(0, 1), baby=False):
    """The best arrangement (a state) of these Counts: the stalls from either end of the back wall, the entry door at either
    end of the front one (ends), the accessible stall at the left (sides 0), the right (1) or either, the lavatories where they fit. The fewest failing checks first, then the fewest
    warnings (a urinal in view from the corridor). W, D: a size that is there; door: the door that is there. baby: a baby
    changing station on a wall of the walkway (place_baby)."""
    lav = lav or C.LAVATORIES[0]
    base = start_state(counts, W, D, wc, lav, urinal, sex)
    base["obstacles"] = [list(o[:2]) for o in obstacles]
    best = None
    for i, st0 in [(i, st) for i, st in enumerate((base, mirrored(base))) if i in sides]:
        for d in ([dict(door)] if door else [entry_door(st0["W"], e) for e in ends]):
            s1 = dict(st0, door=d)
            for j, row in enumerate(_lav_sets(s1, lav, counts.lav) or [[(x["wall"], x["along"]) for x in st0["lavs"]]]):
                st = copy.deepcopy(s1)
                st["lavs"] = [{"key": "lav{0}".format(n + 1), "wall": w, "along": a} for n, (w, a) in
                              enumerate(sorted(row, key=lambda x: (x[0] != "front", x)))]
                lay = realize(st)
                score = (len(lay.failures), sum(len(c.keys) for c in lay.warnings), j, i)
                if best is None or score < best[0]:
                    best = (score, st)
                if not lay.failures and not lay.warnings:
                    break                               # the later rows only move lavatories off this wall
    st = best[1]
    if baby:
        st = place_baby(st, grow=not (W and D))
    st["baby_on"] = bool(baby)
    return st


def walkway_walls(st):
    """[(wall, lo, hi)]: the walls of the walkway, where a baby station may go: the front wall, and the side walls in
    front of the stalls (not the back wall, the stalls' and urinals')."""
    W, D = float(st["W"]), float(st["D"])
    front = max([float(s["depth"]) for s in st["stalls"]] + [SCREEN_D if st.get("urinals") else 0.0])
    out = [("front", 0.0, W)]
    if D - front > C.ACC["baby"].width:
        out += [("left", front, D), ("right", front, D)]
    return out


def _baby_hits(lay):
    return [c for c in conflicts(lay) if "baby" in c[:2]]


def place_baby(state, grow=False):
    """The state with a baby changing station on a wall of the walkway: where it is clear of everything and its clear
    floor space too, no check fails that did not fail without it, farthest from the entry door (out of the way). With
    grow, where no wall has room the walkway is made deeper (a space of its own); else it stands where it is least in
    the way, and the checks say what is wrong."""
    b = C.ACC["baby"]
    st = copy.deepcopy(state)
    st["baby"] = None
    grows = [0.0] + ([BABY_GROW[0] * (i + 1) for i in range(int(BABY_GROW[1] / BABY_GROW[0]))] if grow else [])
    least = None
    for g in grows:
        s0 = copy.deepcopy(st)
        s0["D"] = float(st["D"]) + g
        base = realize(s0)
        nf, turn = len(base.failures), base.turning is not None
        d = s0.get("door")
        dpt = L.wall_point(d["wall"], d["along"], 0.0, s0["W"], s0["D"]) if d else (s0["W"] / 2.0, s0["D"])
        clear = []
        for wall, lo, hi in walkway_walls(s0):
            a = lo + b.width / 2.0
            while a <= hi - b.width / 2.0 + 1e-6:
                s1 = dict(s0, baby={"key": "baby", "wall": wall, "along": a})
                hits = len(_baby_hits(realize(s1, quick=True)))
                p = L.wall_point(wall, a, 0.0, s0["W"], s0["D"])
                far = -((p[0] - dpt[0]) ** 2 + (p[1] - dpt[1]) ** 2) ** 0.5
                if least is None or (hits, g, far) < least[0]:
                    least = ((hits, g, far), s1)
                if not hits:
                    clear.append((far, s1))
                a += BABY_STEP
        clear.sort(key=lambda x: x[0])
        for _far, s1 in clear[:12]:
            lay = realize(s1)
            if len(lay.failures) <= nf and (lay.turning is not None or not turn):
                return copy.deepcopy(s1)
    return copy.deepcopy(least[1]) if least is not None else st


def plan(counts, W=None, D=None, wc=None, lav=None, urinal=None, sex="men"):
    """The room for these Counts as first arranged (start_state), with its items and checks."""
    return realize(start_state(counts, W, D, wc, lav, urinal, sex))


def wall_len(wall, W, D):
    return W if wall in ("back", "front") else D


def stall_hand(s, W):
    """The side of the stall its WC stands on: the room wall it touches, else what the state says."""
    if s["u0"] < R.TOL:
        return "left"
    if s["u0"] + s["w"] > W - R.TOL:
        return "right"
    return s.get("hand", "left")


def _stall(s, W):
    """A state stall as the layout reads it: WC and door from its kind and the side its WC is on."""
    kind, u0, w = s["kind"], float(s["u0"]), float(s["w"])
    u1 = u0 + w
    hand = stall_hand(s, W)
    if kind == "accessible":
        wc_u = u0 + 17.0 if hand == "left" else u1 - 17.0       # 16-18 from the side wall
        door = (u1 - PANEL - ACC_DOOR, u1 - PANEL, "out", u1 - PANEL) if hand == "left" else \
            (u0 + PANEL, u0 + PANEL + ACC_DOOR, "out", u0 + PANEL)
    elif kind == "ambulatory":
        wc_u = u0 + w / 2.0                                        # 17-19 from either side
        door = (u0 + PANEL, u0 + PANEL + AMB_DOOR, "out", u0 + PANEL) if hand == "left" else \
            (u1 - PANEL - AMB_DOOR, u1 - PANEL, "out", u1 - PANEL)
    else:
        wc_u = u0 + w / 2.0
        a = u0 + (w - STD_DOOR) / 2.0
        door = (a, a + STD_DOOR, "in", a)
    return {"key": s["key"], "kind": kind, "u0": u0, "u1": u1, "depth": float(s["depth"]), "wc_u": wc_u,
            "hand": hand, "door": door}


def realize(state, quick=False):
    """The MultiLayout of a state: what stands where, its clearances and its checks. quick: no turning-space
    search and no checks (what the fix search needs: conflicts())."""
    lay = MultiLayout(state)
    W, D = lay.W, lay.D
    lay.stalls = [_stall(s, W) for s in sorted(state["stalls"], key=lambda x: x["u0"])]
    urs = sorted(state["urinals"], key=lambda x: x["u"])
    lay.urinals = [float(x["u"]) for x in urs]
    lay.urinal_keys = [x["key"] for x in urs]
    lay.screens = _screens(lay)
    lay.lavs = [dict(x) for x in state["lavs"]]
    d = state.get("door")
    if d is not None:
        a0, a1 = d["along"] - d["leaf"] / 2.0, d["along"] + d["leaf"] / 2.0
        latch_lo = d["hinge"] == "hi"                 # the latch at the low end of the opening
        latch, depth = (LATCH_PULL, PULL_DEPTH) if d["swing"] == "in" else (LATCH_PUSH, PUSH_DEPTH)
        m0, m1 = (a0 - latch, a1) if latch_lo else (a0, a1 + latch)
        lay.door = {"wall": d["wall"], "along": d["along"], "u0": a0, "u1": a1, "swing": d["swing"],
                    "hinge": d["hinge"], "leaf": d["leaf"],
                    "man": Rect(*SP.wall_rect(d["wall"], m0, m1, 0.0, depth, W, D))}
    _items(lay)
    _baby_item(lay)
    if quick:
        return lay
    lay.turning = find_turning(lay)
    if lay.turning is not None:
        lay.clearances.append(Clearance("turning", u"60\" turning space (ADA 304.3)",
                                        circle=(lay.turning[0], lay.turning[1], 30.0)))
    lay.checks = checks(lay)
    return lay


def _screens(lay):
    """u of the urinal screens: one between two urinals side by side, and at a side where no wall or stall is near."""
    out, edges = [], [0.0, lay.W] + [s[k] for s in lay.stalls for k in ("u0", "u1")]
    for i, a in enumerate(lay.urinals):
        for s, o in ((-1.0, lay.urinals[i - 1] if i else None), (1.0, lay.urinals[i + 1] if i + 1 < len(lay.urinals) else None)):
            if any(-0.01 <= (e - a) * s <= SIDE_MIN + 3.0 for e in edges):
                continue
            at = (a + o) / 2.0 if o is not None and abs(o - a) <= SIDE_MIN * 2.0 + 6.0 else a + s * SIDE_MIN
            if not any(abs(at - x) < 1.0 for x in out):
                out.append(at)
    return sorted(out)


def screen_depth(lay):
    return max(SCREEN_D, lay.urinal_spec.depth + 6.0)


def _crosses(p, q, rc):
    """Does the line from p to q pass through the rectangle."""
    t0, t1 = 0.0, 1.0
    for i in (0, 1):
        d = q[i] - p[i]
        lo, hi = rc[i] + 0.05, rc[i + 2] - 0.05
        if hi < lo:
            lo = hi = (lo + hi) / 2.0
        if abs(d) < 1e-9:
            if not lo <= p[i] <= hi:
                return False
            continue
        a, b = sorted(((lo - p[i]) / d, (hi - p[i]) / d))
        t0, t1 = max(t0, a), min(t1, b)
    return t0 <= t1


def urinals_seen(lay):
    """The urinals someone passing in the corridor sees through the entry door when it opens, over or past everything that
    is not a partition (the leaf itself is not counted on)."""
    d = lay.door
    if d is None or not lay.urinals:
        return []
    W, D = lay.W, lay.D
    walls = [Rect(s["u0"] - PANEL / 2.0, 0.0, s["u1"] + PANEL / 2.0, s["depth"]) for s in lay.stalls]
    walls += [Rect(x - PANEL / 2.0, 0.0, x + PANEL / 2.0, screen_depth(lay)) for x in lay.screens]
    walls += [rc for k, rc in obstacle_rects(lay) if k[1]]
    eyes = []
    a = d["u0"] - 60.0
    while a <= d["u1"] + 60.0:
        eyes.append(a)
        a += 12.0
    out = []
    for key, u in zip(lay.urinal_keys, lay.urinals):
        for t in (-6.0, 0.0, 6.0):
            q = (u + t, lay.urinal_spec.depth)
            # how far along the entry wall, and how far in from it, the urinal is
            along, deep = {"front": (q[0], D - q[1]), "back": (q[0], q[1]), "left": (q[1], q[0]),
                           "right": (q[1], W - q[0])}[d["wall"]]
            for e in eyes:
                at = e + (along - e) * EYE_OUT / (EYE_OUT + deep)          # where that line passes the entry wall
                if deep > 0.1 and d["u0"] + 1.0 <= at <= d["u1"] - 1.0 and not any(
                        _crosses(L.wall_point(d["wall"], at, 0.0, W, D), q, rc) for rc in walls):
                    out.append(key)
                    break
            if out and out[-1] == key:
                break
    return out


def obstacle_rects(lay):
    """[((name, tall), rect)] of what stands in the room already (columns, shafts), lower than headroom."""
    out = []
    for name, b in lay.state.get("obstacles") or ():
        if b[4] < C.HEADROOM and b[5] > 0.5:
            out.append(((name, b[5] >= 60.0), Rect(max(b[0], 0.0), max(b[1], 0.0), min(b[2], lay.W), min(b[3], lay.D))))
    return out


def _items(lay):
    W, D = lay.W, lay.D
    wc, lav, ur = lay.wc_spec, lay.lav_spec, lay.urinal_spec
    edges = set()
    for s in lay.stalls:
        edges.add(round(s["u0"], 2))
        edges.add(round(s["u1"], 2))
    for s in lay.stalls:
        k = s["key"]
        it = Item(k + "_wc", wc.Label, wc.family, wall="back", along=s["wc_u"], width=wc.width, proj=wc.depth,
                  z0=0.0, z1=wc.seat, plane="wall", stall=k, kind=s["kind"])
        it.u, it.v = s["wc_u"], 0.0
        it.rect = Rect(s["wc_u"] - wc.width / 2.0, 0.0, s["wc_u"] + wc.width / 2.0, wc.depth)
        lay.items.append(it)
        # side panels: where no room wall closes the stall; one panel between two stalls side by side
        for side, at in (("a", s["u0"]), ("b", s["u1"])):
            if at < R.TOL or at > W - R.TOL:
                continue
            if side == "a" and any(abs(o["u1"] - at) < 0.01 for o in lay.stalls if o is not s):
                continue                               # the stall to the left has this panel
            p = Item(k + "_panel_" + side, u"Partition panel", PARTITION, u=at, v=s["depth"] / 2.0,
                     plane="floor", kind="panel", length=s["depth"], dir="v")
            p.rect = Rect(at - PANEL / 2.0, 0.0, at + PANEL / 2.0, s["depth"])
            lay.items.append(p)
        d0, d1, swing, hinge = s["door"]
        for a, b, part in ((s["u0"], d0, "front_a"), (d1, s["u1"], "front_b")):
            if b - a > 0.5:
                f = Item(k + "_" + part, u"Partition front", PARTITION, u=(a + b) / 2.0,
                         v=s["depth"], plane="floor", kind="pilaster", length=b - a, dir="u")
                f.rect = Rect(a, s["depth"] - PANEL / 2.0, b, s["depth"] + PANEL / 2.0)
                lay.items.append(f)
        dr = Item(k + "_door", u"Stall door", PARTITION, u=(d0 + d1) / 2.0, v=s["depth"],
                  plane="floor", kind="door", length=d1 - d0, swing=swing, hinge=hinge, dir="u")
        dr.rect = Rect(d0, s["depth"] - PANEL / 2.0, d1, s["depth"] + PANEL / 2.0)
        lay.items.append(dr)
        # grab bars: accessible - side wall 42" + rear 36"; ambulatory - both sides 42"
        if s["kind"] == "accessible":
            side_wall = "left" if s["hand"] == "left" else "right"
            if (side_wall == "left" and s["u0"] < R.TOL) or (side_wall == "right" and s["u1"] > W - R.TOL):
                g = Item(k + "_grab_side", u"Grab bar 42\"", "ODI - ADA Grab Bar", wall=side_wall,
                         along=12.0 + 21.0, width=42.0, proj=3.0, z0=33.0, z1=36.0, plane="wall")
            else:                                       # not in a corner: on the partition (fails ADA 604.8.1.1)
                uu = s["u0"] + PANEL / 2.0 if s["hand"] == "left" else s["u1"] - PANEL / 2.0
                g = Item(k + "_grab_side", u"Grab bar 42\"", "ODI - ADA Grab Bar", u=uu, v=33.0, plane="floor",
                         kind="grab_partition", length=42.0, dir="v", z0=33.0, z1=36.0)
            lay.items.append(g)
            rear = s["wc_u"] + (6.0 if s["hand"] == "left" else -6.0)
            lay.items.append(Item(k + "_grab_rear", u"Grab bar 36\"", "ODI - ADA Grab Bar", wall="back",
                                  along=rear, width=36.0, proj=3.0, z0=33.0, z1=36.0, plane="wall"))
            lay.clearances.append(Clearance("wc_clear", u"WC clearance 60\" x 56\" (ADA 604.3)",
                                            rect=Rect(s["u0"], 0.0, s["u0"] + 60.0, 56.0), owner=k + "_wc"))
        elif s["kind"] == "ambulatory":
            for side, uu in (("a", s["u0"] + PANEL / 2.0), ("b", s["u1"] - PANEL / 2.0)):
                g = Item(k + "_grab_" + side, u"Grab bar 42\"", "ODI - ADA Grab Bar", u=uu, v=33.0, plane="floor",
                         kind="grab_partition", length=42.0, dir="v", z0=33.0, z1=36.0)
                lay.items.append(g)
    for key, a in zip(lay.urinal_keys, lay.urinals):
        it = Item(key, ur.Label, ur.family, wall="back", along=a, width=ur.width,
                  proj=ur.depth, z0=0.0, z1=ur.rim, plane="wall")
        it.u, it.v = a, 0.0
        it.rect = Rect(a - ur.width / 2.0, 0.0, a + ur.width / 2.0, ur.depth)
        lay.items.append(it)
        lay.clearances.append(Clearance(key + "_cfs", u"Urinal clear floor space 30\" x 48\" (ADA 605.3)",
                                        rect=Rect(a - 15.0, ur.depth, a + 15.0, ur.depth + 48.0), owner=key))
    deep = screen_depth(lay)
    for i, a in enumerate(lay.screens):
        sc = Item("screen{0}".format(i + 1), u"Urinal screen", PARTITION, u=a, v=deep / 2.0,
                  plane="floor", kind="screen", length=deep, dir="v")
        sc.rect = Rect(a - PANEL / 2.0, 0.0, a + PANEL / 2.0, deep)
        lay.items.append(sc)
    for x in lay.lavs:
        it = Item(x["key"], lav.Label, lav.family, wall=x["wall"], along=x["along"], width=lav.width,
                  proj=lav.depth, z0=0.0, z1=lav.rim, plane="wall")
        it.u, it.v = L.wall_point(x["wall"], x["along"], 0.0, W, D)
        it.rect = Rect(*SP.wall_rect(x["wall"], x["along"] - lav.width / 2.0, x["along"] + lav.width / 2.0,
                                     0.0, lav.depth, W, D))
        lay.items.append(it)
        knee = lav.depth - 17.0                  # 17" of the 48" under the lavatory (ADA 306.3)
        lay.clearances.append(Clearance(x["key"] + "_cfs", u"Lavatory clear floor space 30\" x 48\" (ADA 606.2)",
                                        rect=Rect(*SP.wall_rect(x["wall"], x["along"] - 15.0, x["along"] + 15.0,
                                                                knee, knee + 48.0, W, D)),
                                        owner=x["key"]))


def _baby_item(lay):
    """The baby changing station, its plan the open table, and its clear floor space."""
    x = lay.state.get("baby")
    if not x:
        return
    b, W, D = C.ACC["baby"], lay.W, lay.D
    a, wall = float(x["along"]), x["wall"]
    it = Item("baby", b.Label, b.family, wall=wall, along=a, width=b.width, proj=b.proj, z0=b.z0, z1=b.z1, plane="wall")
    it.u, it.v = L.wall_point(wall, a, 0.0, W, D)
    it.rect = Rect(*SP.wall_rect(wall, a - b.width / 2.0, a + b.width / 2.0, 0.0, b.proj_open, W, D))
    lay.items.append(it)
    la, dp = BABY_CFS
    lay.clearances.append(Clearance("baby_cfs", u"Baby station clear floor space 30\" x 48\" (ADA 305)",
                                    rect=Rect(*SP.wall_rect(wall, a - la / 2.0, a + la / 2.0, b.proj_open,
                                                            b.proj_open + dp, W, D)), owner="baby"))


def _circle_hits(u, v, r, rect):
    du = max(rect[0] - u, 0.0, u - rect[2])
    dv = max(rect[1] - v, 0.0, v - rect[3])
    return du * du + dv * dv < (r - R.TOL) ** 2


def solid_rects(lay):
    """(key, rect) of everything that stands on the floor: fixtures, partitions, stall doors, screens."""
    return [(it.key, it.rect) for it in lay.items if it.rect is not None and "grab" not in it.key]


def find_turning(lay, r=30.0):
    """A 60" circle clear of everything and inside the room, as near the room's middle as it goes (2" grid);
    knee and toe space under lavatories counts (ADA 304.3: their front 17" of depth is free to the circle)."""
    W, D = lay.W, lay.D
    if W < 2 * r - R.TOL or D < 2 * r - R.TOL:
        return None
    lav_keys = set(x["key"] for x in lay.lavs)
    rects = []
    for key, rc in solid_rects(lay):
        if key in lav_keys:
            x = [l for l in lay.lavs if l["key"] == key][0]
            a = x["along"]
            rc = Rect(*SP.wall_rect(x["wall"], a - lay.lav_spec.width / 2.0, a + lay.lav_spec.width / 2.0, 0.0,
                                    max(lay.lav_spec.depth - 17.0, 0.0), W, D))
        rects.append(rc)
    rects += [rc for _k, rc in obstacle_rects(lay)]
    cu, cv = W / 2.0, D / 2.0
    n_u, n_v = int((W - 2 * r) / 2.0) + 1, int((D - 2 * r) / 2.0) + 1
    spots = set()
    for i in range(n_u + 1):
        for j in range(n_v + 1):
            spots.add((min(r + 2.0 * i, W - r), min(r + 2.0 * j, D - r)))
    for u, v in sorted(spots, key=lambda p: ((p[0] - cu) ** 2 + (p[1] - cv) ** 2, p)):     # nearest the middle first
        hit = False
        for rc in rects:
            if _circle_hits(u, v, r, rc):
                hit = True
                break
        if not hit:
            return (u, v)
    return None


def _ok_between(x, lo, hi):
    return lo - R.TOL <= x <= hi + R.TOL


NICE = {"wc": u"WC", "urinal": u"urinal", "lav": u"lavatory", "panel": u"partition", "front": u"stall front",
        "door": u"stall door", "screen": u"urinal screen"}


def nice(key):
    """A short name for an item key: 'stall2 WC', 'urinal1', 'lav2', 'stall1 partition'."""
    if key == "baby":
        return u"baby station"
    for part, word in (("_wc", u"WC"), ("_panel", u"partition"), ("_front", u"stall front"), ("_door", u"door"),
                       ("_grab", u"grab bar")):
        if part in key:
            return u"{0} {1}".format(key.split("_")[0], word)
    return key


def owner(key):
    """The item a user moves for this key: a stall's parts move with the stall."""
    if key.startswith("stall"):
        return key.split("_")[0]
    if key.startswith(("screen", "obstacle")):
        return None
    return key


def is_partition(key):
    return key.startswith("screen") or any(p in key for p in ("_panel", "_front", "_door"))


def conflicts(lay):
    """[(key a, key b, text)] of things that overlap: solid on solid (not two parts of one stall), and a clear
    floor space or the entry door's maneuvering clearance with something standing in it."""
    out = []
    sol = solid_rects(lay)
    for i in range(len(sol)):
        ka, ra = sol[i]
        for kb, rb in sol[i + 1:]:
            if owner(ka) is not None and owner(ka) == owner(kb):
                continue
            if is_partition(ka) and is_partition(kb):
                continue                                # partitions join each other
            if R.overlaps(ra, rb):
                out.append((ka, kb, u"{0} overlaps {1}".format(nice(ka), nice(kb))))
    for cl in lay.clearances:
        if cl.rect is None or not cl.owner:
            continue
        mine = owner(cl.owner)
        for k, rc in sol:
            if owner(k) == mine:
                continue
            if is_partition(k):                         # its centreline: a panel may stand on the edge
                rc = Rect(rc[0] + PANEL / 2.0, rc[1] + PANEL / 2.0, rc[2] - PANEL / 2.0, rc[3] - PANEL / 2.0) \
                    if rc[2] - rc[0] > PANEL + 0.01 and rc[3] - rc[1] > PANEL + 0.01 else \
                    Rect((rc[0] + rc[2]) / 2.0, rc[1], (rc[0] + rc[2]) / 2.0, rc[3]) if rc[2] - rc[0] <= PANEL + 0.01 \
                    else Rect(rc[0], (rc[1] + rc[3]) / 2.0, rc[2], (rc[1] + rc[3]) / 2.0)
            if R.overlaps(cl.rect, rc):
                out.append((cl.owner, k, u"{0} stands in the clear floor space of {1}".format(nice(k), nice(cl.owner))))
    if lay.door is not None:
        for k, rc in sol:
            if R.overlaps(lay.door["man"], rc):
                out.append(("door", k, u"{0} stands in the entry door's maneuvering clearance".format(nice(k))))
        for cl in lay.clearances:                       # someone changing a baby stands in the door's way
            if cl.owner == "baby" and cl.rect is not None and R.overlaps(lay.door["man"], cl.rect):
                out.append(("door", "baby", u"The baby station's clear floor space is in the entry door's maneuvering "
                                            u"clearance"))
    for (name, _tall), ro in obstacle_rects(lay):
        hit = {}
        for s in lay.stalls:
            if R.overlaps(Rect(s["u0"], 0.0, s["u1"], s["depth"]), ro):
                hit[s["key"]] = s["key"]
        for k, rc in sol + [(cl.owner, cl.rect) for cl in lay.clearances if cl.rect is not None and cl.owner]:
            if R.overlaps(rc, ro):
                hit.setdefault(owner(k) or k, k)
        for o, k in sorted(hit.items()):
            out.append((k if k != o else o, "obstacle:" + name, u"{0}: {1} stands in the way".format(nice(o), name)))
        if lay.door is not None and R.overlaps(lay.door["man"], ro):
            out.append(("door", "obstacle:" + name, u"{0} stands in the entry door's maneuvering clearance".format(name)))
    return out


COUNT_REF = "IBC 2902.1"       # what the count asks: adding is how it comes to pass, so it never stops an add


def checks(lay):
    ch = []
    W, D = lay.W, lay.D
    wc = lay.wc_spec
    need = lay.counts
    n_amb = sum(1 for s in lay.stalls if s["kind"] == "ambulatory")
    have = (len(lay.stalls), len(lay.urinals), len(lay.lavs))
    if not lay.state.get("assumed"):                    # an occupant load was typed
        enough = have[0] >= need.wc and have[0] + have[1] >= need.wc + need.urinals and have[2] >= need.lav
        ch.append(Check(enough, COUNT_REF,
                        u"Fixtures: {0} WC, {1} urinal, {2} lavatory (the count asks {3}, {4}, {5})".format(
                            have[0], have[1], have[2], need.wc, need.urinals, need.lav)))
    out_of = [it.key for it in lay.items if it.rect is not None and not it.rect.inside(W, D)]
    ch.append(Check(not out_of, "Size", u"Room {0} x {1}: {2}".format(
        C.fmt_ft_in(W), C.fmt_ft_in(D), u"everything inside" if not out_of else
        u"outside it: " + u", ".join(nice(k) for k in out_of)), keys=tuple(out_of)))
    need_d = 56.0 if wc.wall_hung else 59.0
    acc = [s for s in lay.stalls if s["kind"] == "accessible"]
    ch.append(Check(bool(acc), "ADA 213.3.1", u"An accessible stall (wheelchair compartment)"))
    for s in lay.stalls:
        w, d = s["u1"] - s["u0"], s["depth"]
        d0, d1, swing, _h = s["door"]
        clear = d1 - d0 - DOOR_STOP
        k = (s["key"] + "_wc",)
        side = s["wc_u"] - s["u0"] if s["hand"] == "left" else s["u1"] - s["wc_u"]
        if s["kind"] == "accessible":
            ch.append(Check(w >= ACC_W - R.TOL and d >= need_d - R.TOL, "ADA 604.8.1.1",
                            u"Accessible stall {0:g}\" wide x {1:g}\" deep ({2:g}\" x {3:g}\" min)".format(
                                w, d, ACC_W, need_d), keys=k))
            ch.append(Check(_ok_between(side, 16.0, 18.0), "ADA 604.2",
                            u"Accessible stall: WC centreline {0:g}\" from the side wall (16\"-18\")".format(side),
                            keys=k))
            far = s["u1"] - d1 if s["hand"] == "left" else d0 - s["u0"]
            ch.append(Check(clear >= C.DOOR_CLEAR_MIN - R.TOL and far <= 4.0 + R.TOL and swing == "out",
                            "ADA 604.8.1.2",
                            u"Accessible stall door: {0:g}\" clear, {1:g}\" from the side away from the WC (4\" max), "
                            u"swings {2}".format(clear, far, swing), keys=(s["key"] + "_door",)))
            corner = s["u0"] < R.TOL or s["u1"] > W - R.TOL
            ch.append(Check(corner, "ADA 604.8.1.1", u"Accessible stall in a corner: the room's wall is its side "
                                                     u"wall for the grab bar", keys=k))
            # pull side of its out-swing door: 60" deep, 18" past the latch (ADA 404.2.4.1)
            pull = Rect(d0 - 18.0, d, d1, d + 60.0) if s["hand"] == "left" else Rect(d0, d, d1 + 18.0, d + 60.0)
            hit = [kk for kk, rc in solid_rects(lay) if R.overlaps(rc, pull) and owner(kk) != s["key"]]
            ok = pull.inside(W, D) and not hit
            ch.append(Check(ok, "ADA 404.2.4", u"Accessible stall door: 60\" deep and 18\" past the latch clear in "
                                               u"front of it (pull side)" +
                            (u": " + u", ".join(nice(x) for x in hit) if hit else u""),
                            keys=(s["key"] + "_door",) + tuple(hit)))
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
    if have[0] + have[1] >= 6 and have[0] >= 2:
        ch.append(Check(n_amb > 0, "ADA 213.3.1",
                        u"6 or more WCs and urinals: an ambulatory stall as well as the accessible one"))
    # urinals: 15" to a partition or wall, 30" apart
    walls_u = [0.0, W] + [s["u0"] for s in lay.stalls] + [s["u1"] for s in lay.stalls]
    for i, (key, a) in enumerate(zip(lay.urinal_keys, lay.urinals)):
        side = min(abs(a - x) for x in walls_u)
        ch.append(Check(side >= SIDE_MIN - R.TOL, "IPC 405.3.1",
                        u"{0}: {1:g}\" from the nearest partition or wall (15\" min)".format(nice(key), side),
                        keys=(key,)))
        if i:
            gap = a - lay.urinals[i - 1]
            ch.append(Check(gap >= URINAL_CC - R.TOL, "IPC 405.3.1",
                            u"{0}: {1:g}\" from the next urinal (30\" min)".format(nice(key), gap), keys=(key,)))
    if len(lay.urinals) > 1:
        ch.append(Check(lay.urinal_spec.rim <= C.URINAL_RIM_MAX + R.TOL, "ADA 213.3.3",
                        u"An accessible urinal: rim {0:g}\" (17\" max)".format(lay.urinal_spec.rim)))
    if lay.urinals:
        ch.append(Check(True, "IPC 405.3.5", u"Each urinal between walls or partitions: screens {0:g}\" from the wall, 6\" past "
                                             u"the urinal, 12\" to 60\" off the floor".format(screen_depth(lay))))
        seen = urinals_seen(lay)
        ch.append(Check(not seen, "Privacy", u"No urinal in view from the corridor when the entry door opens" if not seen else
                        u"{0} in view from the corridor when the entry door opens: the entry door at the other end from the "
                        u"urinals, or the urinals behind the stalls".format(u", ".join(nice(k) for k in seen)), "warn",
                        keys=tuple(seen) + (("door",) if seen else ())))
    if lay.lavs:
        ch.append(Check(lay.lav_spec.rim <= C.LAV_RIM_MAX + R.TOL and lay.lav_spec.knee >= C.LAV_KNEE_MIN - R.TOL,
                        "ADA 213.3.4", u"An accessible lavatory: rim {0:g}\" (34\" max), knee clearance {1:g}\"".format(
                            lay.lav_spec.rim, lay.lav_spec.knee)))
    ch.append(Check(lay.turning is not None, "ADA 304.3",
                    u"60\" turning space" + (u" clear of everything" if lay.turning is not None else
                                             u": no room for a 60\" circle - widen the aisle")))
    x = lay.state.get("baby")
    if x:
        on = any(w == x["wall"] and lo - R.TOL <= x["along"] - C.ACC["baby"].width / 2.0 and
                 x["along"] + C.ACC["baby"].width / 2.0 <= hi + R.TOL for w, lo, hi in walkway_walls(lay.state))
        ch.append(Check(on, "ODI", u"Baby station on a wall of the walkway" if on else
                        u"Baby station on a stall row's wall: it goes on a wall of the walkway, or in a space of its own",
                        keys=("baby",)))
    if lay.door is None:
        ch.append(Check(False, "ADA 404.2.4", u"An entry door"))
    for a, b, text in conflicts(lay):
        zone = "door" if a == "door" else None
        ch.append(Check(False, "Overlap" if zone is None else "ADA 404.2.4", text, keys=(a, b), zone=zone))
    return ch
