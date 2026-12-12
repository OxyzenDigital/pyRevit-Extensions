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


PARTITION = "ODI - Toilet Partition"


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
        st["stalls"].append({"key": "stall{0}".format(n + 1), "kind": kind, "u0": u, "w": w, "depth": STALL_D,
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
    lay.screens = [(a + b) / 2.0 for a, b in zip(lay.urinals, lay.urinals[1:]) if b - a <= URINAL_CC * 2.0]
    lay.lavs = [dict(x) for x in state["lavs"]]
    d = state.get("door")
    if d is not None:
        a0, a1 = d["along"] - d["leaf"] / 2.0, d["along"] + d["leaf"] / 2.0
        latch_lo = d["hinge"] == "hi"                 # the latch at the low end of the opening
        m0, m1 = (a0 - LATCH_PUSH, a1) if latch_lo else (a0, a1 + LATCH_PUSH)
        lay.door = {"wall": d["wall"], "along": d["along"], "u0": a0, "u1": a1, "swing": d["swing"],
                    "hinge": d["hinge"], "leaf": d["leaf"],
                    "man": Rect(*SP.wall_rect(d["wall"], m0, m1, 0.0, PUSH_DEPTH, W, D))}
    _items(lay)
    if quick:
        return lay
    lay.turning = find_turning(lay)
    if lay.turning is not None:
        lay.clearances.append(Clearance("turning", u"60\" turning space (ADA 304.3)",
                                        circle=(lay.turning[0], lay.turning[1], 30.0)))
    lay.checks = checks(lay)
    return lay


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
    for i, a in enumerate(lay.screens):
        sc = Item("screen{0}".format(i + 1), u"Urinal screen", PARTITION, u=a, v=SCREEN_D / 2.0,
                  plane="floor", kind="screen", length=SCREEN_D, dir="v")
        sc.rect = Rect(a - PANEL / 2.0, 0.0, a + PANEL / 2.0, SCREEN_D)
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
    for part, word in (("_wc", u"WC"), ("_panel", u"partition"), ("_front", u"stall front"), ("_door", u"door"),
                       ("_grab", u"grab bar")):
        if part in key:
            return u"{0} {1}".format(key.split("_")[0], word)
    return key


def owner(key):
    """The item a user moves for this key: a stall's parts move with the stall."""
    if key.startswith("stall"):
        return key.split("_")[0]
    if key.startswith("screen"):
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
    return out


def checks(lay):
    ch = []
    W, D = lay.W, lay.D
    wc = lay.wc_spec
    need = lay.counts
    n_amb = sum(1 for s in lay.stalls if s["kind"] == "ambulatory")
    have = (len(lay.stalls), len(lay.urinals), len(lay.lavs))
    ch.append(Check(have[0] >= need.wc and have[1] >= need.urinals and have[2] >= need.lav, "IPC 2902.1",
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
    if need.wc + need.urinals >= 6 and need.wc >= 2:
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
        ch.append(Check(len(lay.screens) == len(lay.urinals) - 1, "IPC 405.3.4",
                        u"Screens between the urinals, {0:g}\" from the wall".format(SCREEN_D)))
    if lay.lavs:
        ch.append(Check(lay.lav_spec.rim <= C.LAV_RIM_MAX + R.TOL and lay.lav_spec.knee >= C.LAV_KNEE_MIN - R.TOL,
                        "ADA 213.3.4", u"An accessible lavatory: rim {0:g}\" (34\" max), knee clearance {1:g}\"".format(
                            lay.lav_spec.rim, lay.lav_spec.knee)))
    ch.append(Check(lay.turning is not None, "ADA 304.3",
                    u"60\" turning space" + (u" clear of everything" if lay.turning is not None else
                                             u": no room for a 60\" circle - widen the aisle")))
    if lay.door is None:
        ch.append(Check(False, "ADA 404.2.4", u"An entry door"))
    for a, b, text in conflicts(lay):
        zone = "door" if a == "door" else None
        ch.append(Check(False, "Overlap" if zone is None else "ADA 404.2.4", text, keys=(a, b), zone=zone))
    return ch
