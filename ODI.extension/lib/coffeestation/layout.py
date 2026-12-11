# -*- coding: utf-8 -*-
"""Coffee station layout engine: a straight counter, or an L of two, with everything on, under, behind and above.

Frame (inches): x along the counter from its left end as the customer facing it sees it, y out from the wall face
toward the customer, z above the floor.

Order (each step sees what came before):
  1. the counter items in the order a customer uses them: cups, coffee, cappuccino, hot water, cold beverages, the
     condiment space with the creamer, lids, trash, microwave. Flow right to left mirrors it
  2. the counter length: what they take, rounded up to 6"; the rest goes to the condiment space
  3. the floor sink: under the counter in an open utility bay below the wettest machines (or at the end asked for), or
     in the floor in front. The water filter hangs in the same bay
  4. the base cabinets: the utility bay, the trash cabinet under the chute, drawers under cups, condiments, lids and
     the microwave (supplies where they are used), doors elsewhere. They stand off the wall: the chase behind them
     holds the pipes
  5. indirect waste: every drip tray on its own line down through the top into the chase, along it at 1/4" per ft and
     out over the floor sink, ending an air gap above its rim. Lines from farther away run lower, so none crosses
  6. cold water: from the filter along the chase just under the top, a riser to each machine
  7. a receptacle behind every powered machine, lights over the counter's front edge, the clear floor in front

An L is two straight runs: the main run on the wall line, and the return on the wall that meets it at one end. Each
is a Station in its own frame; the main one holds the return as .ret, and the return's .leg turns its frame into the
main run's. At an INSIDE corner the return comes toward the customer and the main run owns the corner (a blind corner
cabinet, nothing on the top). At an OUTSIDE corner the return goes round the end of the wall, away from the customer,
and owns the corner square, which is open on two sides. Each run has its own floor sink, filter and pipes.

Pure Python (CPython-testable). Inches.
"""

import math

from coffeestation import catalog as C
from coffeestation import own as OWN

END = 3.0                    # counter left clear at each end
GAP = 2.0                    # between items
MW_AIR = 2.0                 # around a microwave
PREP_MIN = 18.0
RUN_TOP_BELOW = 4.0          # the highest drain line, below the underside of the top
RUN_STEP = 2.5               # between drain lines one under the other
LANE0, LANE = 1.5, 1.75      # where the lines come out over the floor sink, from its centre
CW_BELOW = 1.5               # the water header below the underside of the top
STUB_Z = 2.0                 # a machine's drain and water connections above the counter
DRAIN_STUB, CW_STUB = 0.75, 2.25      # behind the machine's back
FS_INSET = 10.0              # floor sink centre behind the cabinet face line
FS_FRONT = 10.0              # or in front of the counter's edge
FS_HALF = 6.0                # half a 12" floor sink
CORNER_KEEP = 12.0           # machines stand this far from an inside corner: two customers meet there
RET_MIN = 24.0               # the least a return is worth building, clear of the corner


class Config(object):
    def __init__(self, **kw):
        self.flow = "lr"
        self.coffee_kind, self.n_coffee = "btc", 2
        self.n_capp = 1
        self.hot_water = False
        self.bev_kind, self.n_bev = "iced", 1
        self.n_microwave = 1
        self.cups = "cup_tubes"
        self.creamer = True
        self.prep_len = 30.0
        self.trash = True
        self.counter_h, self.counter_d = 34.0, 30.0
        self.top_t, self.splash_h, self.overhang = 1.5, 4.0, 1.0
        self.back_gap = 4.0                # machines stand this far off the wall: hoses, cords, air
        self.chase = 5.0                   # cabinets stand this far off the wall
        self.top_mat, self.cab_mat = "solid", "laminate"
        self.backing = "wall"
        self.half_h = C.HALF_WALL_H
        self.host_h = None                 # the height of the wall that is there, when it stops short of the ceiling
        self.finish = "frp"
        self.ceiling_h = 120.0
        self.floor_sink = "auto"           # auto | under | front | left | right
        self.fs_anchor = None              # {"from": "auto" | "start" | "end", "along", "back"} (odishared.ui anchor):
        #                                    the floor sink's centre from an end of the run and from the wall's face
        self.ell = None                    # None: one straight run | "in": an L at an inside corner | "out": outside
        self.ell_at = "end"                # the end of the main run the return is at: "start" is the customer's
        #                                    left as they face the counter, "end" their right
        self.ell_len = 72.0                # the return, from the corner of the walls along its own wall
        self.ret_order = None              # [key] along the return, once arranged by hand
        self.ret_of = None                 # set on the return's own Config: {"side", "corner", "keep", "fixed"}
        self.ret_backing = None            # what the return stands against, once it was looked for in the model:
        #                                    "wall" (one is there) | "new" | "half" (one is built); None: as the main run
        self.ret_host_h = None             # the height of the return's wall that is there, when it stops short
        self.ret_near = None               # inches to a wall that runs along the return but not on its line, or None
        self.lights, self.light_h = "pendant", 84.0
        self.aisle = 60.0
        self.service = "120/208"
        self.max_len = None                # the wall there is; None: as long as it takes
        self.order = None                  # [key] along the counter in the order a customer walks it, once it was
        #                                    arranged by hand; None: the usual order of the counts above
        self.gaps = None                   # [inches] more than the usual gap before each item of the order and after
        #                                    the last (one more than there are items), once one was moved by the inch
        self.ret_gaps = None               # the same along the return
        self.own = {}                      # {key: a downloaded family in place of the generated one} (own.py)
        for k, v in kw.items():
            if not hasattr(self, k):
                raise AttributeError(k)
            setattr(self, k, v)

    def copy(self, **kw):
        c = Config(**dict((k, v) for k, v in self.__dict__.items()))
        if c.order is not None:
            c.order = list(c.order)
        if c.ret_order is not None:
            c.ret_order = list(c.ret_order)
        if c.gaps is not None:
            c.gaps = list(c.gaps)
        if c.ret_gaps is not None:
            c.ret_gaps = list(c.ret_gaps)
        c.own = dict(c.own or {})
        for k, v in kw.items():
            setattr(c, k, v)
        return c

    @property
    def cab_d(self):
        return self.counter_d - self.overhang - self.chase

    @property
    def cab_h(self):
        return self.counter_h - self.top_t

    @property
    def wall_h(self):
        """How high the wall behind is finished."""
        if self.backing == "half":
            return self.half_h
        if self.backing == "wall" and self.host_h:
            return min(self.host_h, self.ceiling_h)
        return self.ceiling_h


class Inst(object):
    """One placed item. x: its centre along the counter; y: its back, from the wall; z: its base above the floor."""

    def __init__(self, key, x, y, z, zone=u"", of=None, w=None, d=None, h=None, label=None, turn=0):
        self.key, self.eq = key, C.EQUIP[key]
        self.x, self.y, self.z = float(x), float(y), float(z)
        self.w = self.eq.w if w is None else float(w)
        self.d = self.eq.d if d is None else float(d)
        self.h = self.eq.h if h is None else float(h)
        self.zone, self.of, self.turn = zone, of, turn
        self.label = label or self.eq.short
        self.n = 0                         # its number among its kind, from the left
        self.slot = None                   # its place in the order along the counter (arrange moves it by this)
        self.leg = 0                       # 0: on the main run, 1: on the return of an L
        self.s0, self.s1 = self.x0, self.x1          # the stretch of counter that is its own

    @property
    def x0(self):
        return self.x - self.w / 2.0

    @property
    def x1(self):
        return self.x + self.w / 2.0

    @property
    def front(self):
        return self.y + self.d

    @property
    def name(self):
        return u"{0} {1}".format(self.label, self.n) if self.n else self.label

    @property
    def sel(self):
        """What picks it out in the window: its slot on the main run, (1, slot) on the return; None: not in the row."""
        if self.slot is None:
            return None
        return (1, self.slot) if self.leg else self.slot

    def __repr__(self):
        return "<{0} x={1:g}>".format(self.key, self.x)


class Cab(object):
    def __init__(self, kind, x0, w):
        self.kind, self.x0, self.w = kind, float(x0), float(w)

    @property
    def x1(self):
        return self.x0 + self.w

    @property
    def x(self):
        return self.x0 + self.w / 2.0

    def __repr__(self):
        return "<{0} {1:g} at {2:g}>".format(self.kind, self.w, self.x0)


class Net(object):
    """Pipes of one system as straight edges between points. ends: {point: Inst} where an edge ends at an item's
    connector; every other loose end is open (the air gap over the floor sink)."""

    def __init__(self, system, label, of=None):
        self.system, self.label, self.of = system, label, of      # system: indirect | cw
        self.edges = []                    # (p, q, dia)
        self.ends = {}

    def add(self, pts, dia):
        pts = [tuple(round(c, 3) for c in p) for p in pts]
        pts = [p for i, p in enumerate(pts) if i == 0 or _dist(p, pts[i - 1]) > 0.05]
        k = 1
        while k < len(pts) - 1:                # a point on a straight run is no bend
            if _dist(pts[k - 1], pts[k]) + _dist(pts[k], pts[k + 1]) - _dist(pts[k - 1], pts[k + 1]) < 1e-4:
                del pts[k]
            else:
                k += 1
        for a, b in zip(pts, pts[1:]):
            self.edges.append((a, b, dia))
        return pts

    @property
    def horizontal(self):
        return sum(math.hypot(b[0] - a[0], b[1] - a[1]) for a, b, _d in self.edges)

    @property
    def developed(self):
        return sum(_dist(a, b) for a, b, _d in self.edges)

    @property
    def dia(self):
        return max(d for _a, _b, d in self.edges) if self.edges else 0.0


class Zone(object):
    def __init__(self, name, kind, x0, x1, y0, y1, code=u"", of=None):
        self.name, self.kind, self.x0, self.x1, self.y0, self.y1, self.code, self.of = name, kind, x0, x1, y0, y1, code, of


class Leg(object):
    """The return's frame in the main run's: a quarter turn q (+1 or -1) about (ox, oy)."""

    def __init__(self, q, ox, oy):
        self.q, self.ox, self.oy = q, float(ox), float(oy)

    def pt(self, x, y):
        return (self.ox - self.q * y, self.oy + self.q * x)


class Station(object):
    def __init__(self, cfg):
        self.cfg = cfg
        self.L = 0.0
        self.ret, self.leg = None, None    # the return of an L (a Station); on the return: its Leg
        self.corner = (0.0, 0.0)           # the corner's width at the left and the right end: nothing stands there
        self.front = (0.0, 0.0)            # the stretch a customer can stand in front of
        self.wall = (0.0, 0.0)             # the stretch with a wall behind: finish, backsplash
        self.wall_ext = (0, 0)             # a new wall behind is this many thicknesses longer (+) or shorter at each end
        self.want = None                   # the length asked for (a return)
        self.fs_at = None                  # (x, y) of the floor sink when the user placed it; fs_straddle: on the
        self.fs_straddle = False           # cabinet face line
        self.items, self.cabs, self.nets, self.zones, self.notes = [], [], [], [], []
        self.bay, self.bays = None, []      # the utility bays (Cab); the first holds the filter
        self.fs_mode = None                # under | front | None

    @property
    def D(self):
        return self.cfg.counter_d

    def of(self, *keys):
        return [i for i in self.items if i.key in keys]

    @property
    def fs(self):
        got = self.of("floor_sink")
        return got[0] if got else None

    @property
    def counter(self):
        return [i for i in self.items if i.eq.mount in (C.COUNTER, C.INCOUNTER)]

    @property
    def row(self):
        """What stands along the counter, clear stretches too, in the order of the slots."""
        return sorted([i for i in self.items if i.slot is not None], key=lambda i: i.slot)

    @property
    def machines(self):
        return [i for i in self.items if i.eq.mount == C.COUNTER and (i.eq.powered or i.eq.cw or i.eq.drain)]

    def drains(self):
        return [n for n in self.nets if n.system == "indirect"]

    @property
    def legs(self):
        """The runs: this one, and the return of an L."""
        return [self] + ([self.ret] if self.ret is not None else [])

    @property
    def phys(self):
        """The runs from the customer's left to their right."""
        return self.legs[::-1] if (self.ret is not None and self.cfg.ell_at == "start") else self.legs

    def box(self):
        """(x0, y0, x1, y1) of the counters of every run, in this run's frame."""
        pts = [(0.0, 0.0), (self.L, self.D)]
        if self.ret is not None:
            pts += [self.ret.leg.pt(0.0, 0.0), self.ret.leg.pt(self.ret.L, self.ret.D)]
        return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


def _dist(a, b):
    return math.sqrt(sum((p - q) ** 2 for p, q in zip(a, b)))


def _up(v, m):
    return math.ceil(v / m - 1e-9) * m


# ---------------------------------------------------------------------------------------------------------------------
# 1-2. The counter
# ---------------------------------------------------------------------------------------------------------------------
def default_order(cfg):
    """[key] in the order a customer uses them, from the counts."""
    seq = [cfg.cups]
    seq += [cfg.coffee_kind] * max(0, int(cfg.n_coffee))
    seq += ["capp"] * max(0, int(cfg.n_capp))
    if cfg.hot_water:
        seq.append("hot_water")
    seq += [cfg.bev_kind] * max(0, int(cfg.n_bev))
    if cfg.creamer:
        seq.append("creamer")
    seq += ["condiment", "lid_rack"]
    if cfg.trash:
        seq.append("trash")
    seq += ["microwave"] * max(0, int(cfg.n_microwave))
    return seq


def _keys(seq):
    return [k for k in seq if k in C.EQUIP and C.EQUIP[k].mount in C.ON_TOP]


def ret_first(cfg):
    """True when a customer walking the station comes to the return before the main run."""
    return (cfg.ell_at == "start") == (cfg.flow != "rl")


def ret_len(cfg):
    """The return's counter, clear of an inside corner or with the square of an outside one: rounded to 6\"."""
    n = cfg.ell_len - cfg.counter_d if cfg.ell == "in" else cfg.ell_len + cfg.counter_d
    floor = RET_MIN + (cfg.counter_d if cfg.ell == "out" else 0.0)
    return max(_up(n, 6.0), _up(floor, 6.0))


def side_of(cfg):
    """The end of the main run the return is at, as the customer faces it: "left" (the start) or "right"."""
    return "left" if cfg.ell_at == "start" else "right"


def anchor_of(cfg):
    """(from, along, back) of the floor sink the user placed, or None when the tool places it."""
    a = cfg.fs_anchor or {}
    if a.get("from") not in ("start", "end"):
        return None
    return a["from"], float(a.get("along") or 36.0), float(a.get("back") or 14.0)


def _ends(cfg):
    """(corner at the left end, at the right end, counter kept clear beside it at the left, at the right)."""
    c = k = 0.0
    side = None
    if cfg.ret_of:
        side, c, k = cfg.ret_of["side"], cfg.ret_of["corner"], cfg.ret_of["keep"]
    elif cfg.ell == "in":
        side, c, k = side_of(cfg), cfg.counter_d, CORNER_KEEP - END
    if side == "left":
        return c, 0.0, k, 0.0
    if side == "right":
        return 0.0, c, 0.0, k
    return 0.0, 0.0, 0.0, 0.0


def legs_order(cfg):
    """([key] along the main run, [key] along the return), each in the order a customer walks it. With no L the return
    is empty, and what was arranged on one comes back to the main run."""
    if cfg.ret_of:
        return _keys(cfg.order or []), []
    base = default_order(cfg) if cfg.order is None else _keys(cfg.order)
    ret = _keys(cfg.ret_order) if cfg.ret_order is not None else None
    first = ret_first(cfg)
    if not cfg.ell:
        if ret:
            return (ret + base if first else base + ret), []
        return base, []
    if ret is not None:
        return base, ret
    # not arranged yet: the station's order goes on round the corner, as much of it as the return holds
    c0, c1, k0, k1 = _ends(ret_cfg(cfg, []))
    room = ret_len(cfg) - c0 - c1 - k0 - k1 - 2.0 * END
    seq = base[::-1] if first else list(base)
    took, used = [], 0.0
    while len(seq) > 1:
        w = _width(cfg, seq[-1]) + (GAP if took else 0.0)
        if used + w > room + 0.01:
            break
        used += w
        took.insert(0, seq.pop())
    while took and seq[-1] == took[0]:     # machines of a kind stay on one run
        seq.append(took.pop(0))
    if first:
        return seq[::-1], took[::-1]
    return seq, took


def ret_cfg(cfg, order=None):
    """The Config of the return of an L: a straight run of a set length with the corner at one end."""
    out = cfg.ell == "out"
    of = {"side": "left" if side_of(cfg) == "right" else "right", "corner": cfg.counter_d if out else 0.0,
          "keep": 0.0 if out else CORNER_KEEP - END, "fixed": ret_len(cfg)}
    c = cfg.copy(ell=None, ret_order=None, max_len=None, ret_of=of, fs_anchor=None, gaps=cfg.ret_gaps, ret_gaps=None,
                 floor_sink=cfg.floor_sink if cfg.floor_sink in ("auto", "under", "front") else "auto")
    if cfg.ret_backing in ("wall", "new", "half"):       # its own wall, as found in the model
        c.backing = cfg.ret_backing
        c.host_h = cfg.ret_host_h if cfg.ret_backing == "wall" else None
    of["meets"] = cfg.backing != "wall" and c.backing != "wall"        # two new walls meet at the corner
    c.ret_backing = c.ret_host_h = c.ret_near = None
    c.order = legs_order(cfg)[1] if order is None else list(order)
    return c


def order_of(cfg, leg=0):
    """[key] along the counter (leg 0) or the return of an L (leg 1): as arranged by hand, or the usual order."""
    return legs_order(cfg)[1 if leg else 0]


def sequence(cfg):
    """[(key, zone)] in the order a customer uses them."""
    return [(k, C.EQUIP[k].zone) for k in order_of(cfg)]


def size_of(cfg, key):
    """(w, d, h) of a kind: of your own family when one is mapped to it, else the catalog's."""
    eq = C.EQUIP[key]
    o = OWN.of(cfg, key) if eq.mount == C.COUNTER else None
    return OWN.size(o) if o else (eq.w, eq.d, eq.h)


def _width(cfg, key):
    if key == "condiment":                 # the organizer and the clear counter in front of and beside it
        return max(cfg.prep_len, PREP_MIN, size_of(cfg, key)[0] + 4.0)
    return size_of(cfg, key)[0] + (2.0 * MW_AIR if key == "microwave" else 0.0)


def needed_length(cfg):
    """(length the items take, the run's length: that with the corner of an L, rounded up to 6\")."""
    seq = order_of(cfg)
    need = 2.0 * END + sum(_width(cfg, k) for k in seq) + GAP * max(len(seq) - 1, 0)
    c0, c1, k0, k1 = _ends(cfg)
    L = max(_up(need + c0 + c1 + k0 + k1, 6.0), 24.0)
    if cfg.ret_of:
        L = max(L, cfg.ret_of["fixed"])
    return need, L


def spare(cfg):
    """Where the counter that no item needs is, on one run: (gaps, grow, rest). gaps: [inches] more than the usual gap
    before each item and after the last, as moved by the inch; grow: the slot of the clear stretch that takes what is
    left, or None when it is shared by the two ends; rest: what is left."""
    seq = order_of(cfg)
    need, L = needed_length(cfg)
    c0, c1, k0, k1 = _ends(cfg)
    extra = L - need - c0 - c1 - k0 - k1
    grow = ([n for n, k in enumerate(seq) if k == "condiment"] or [n for n, k in enumerate(seq) if k == "space"] or
            [None])[0]
    g = cfg.gaps
    try:
        g = [max(0.0, float(v)) for v in g] if g is not None and len(g) == len(seq) + 1 else None
    except (TypeError, ValueError):
        g = None
    if g is None:
        g = [0.0] * (len(seq) + 1)
    tot = sum(g)
    if tot > extra + 1e-6:                 # the run got shorter since: what was moved keeps its share
        g = [v * max(extra, 0.0) / tot for v in g]
    return g, grow, max(extra - sum(g), 0.0)


def _place_counter(st):
    cfg = st.cfg
    seq = order_of(cfg)
    need, L = needed_length(cfg)
    st.L = L
    c0, c1, k0, k1 = _ends(cfg)
    st.corner = (c0, c1)
    inside = cfg.ell == "in" or bool(cfg.ret_of and not cfg.ret_of["corner"])
    st.front = (c0, L - c1)
    st.wall = (0.0, L)
    if cfg.ret_of:
        st.want = cfg.ret_of["fixed"]
        D = cfg.counter_d
        if inside:                         # its wall, finish and splash go on to the corner, behind the main run
            st.wall = (-D, L) if cfg.ret_of["side"] == "left" else (0.0, L + D)
            st.wall_ext = (1, 0) if cfg.ret_of["side"] == "left" else (0, 1)
            if not cfg.ret_of.get("meets", True):          # a wall that is there is not built into
                st.wall_ext = (0, 0)
        else:                              # nothing behind the corner square: the wall ends there
            st.wall = (c0, L - c1)
            st.wall_ext = (-1, 0) if cfg.ret_of["side"] == "left" else (0, -1)
            if not cfg.ret_of.get("meets", True):
                st.wall_ext = (0, 0)
            st.front = (0.0, L)
    gaps, grow, extra = spare(cfg)         # what is left: to the condiment space, a clear stretch, or the two ends
    lead = (c0 + k0) if cfg.flow != "rl" else (c1 + k1)
    x = lead + END + gaps[0] + (extra / 2.0 if grow is None else 0.0)
    clear = []
    for n, key in enumerate(seq):
        eq = C.EQUIP[key]
        w = _width(cfg, key) + (extra if n == grow else 0.0)
        cx = x + w / 2.0
        if eq.mount == C.SPACE:
            it = Inst(key, cx, 0.0, cfg.counter_h, eq.zone, w=w, d=cfg.counter_d)
        elif eq.mount == C.INCOUNTER:          # near the front edge: within reach
            it = Inst(key, cx, cfg.counter_d - 4.0 - eq.d, cfg.counter_h, eq.zone)
        elif eq.powered or eq.cw or eq.drain:
            sw, sd, sh = size_of(cfg, key)
            it = Inst(key, cx, cfg.back_gap, cfg.counter_h, eq.zone, w=sw, d=sd, h=sh)
            it.eq = OWN.equip(cfg, key, eq)            # your family's own kW, water and drain, where it has them
        else:
            sw, sd, sh = size_of(cfg, key)
            it = Inst(key, cx, max(2.0, cfg.counter_d - 20.0 - sd), cfg.counter_h, eq.zone, w=sw, d=sd, h=sh)   # within reach
        it.slot, it.s0, it.s1 = n, x, x + w
        st.items.append(it)
        if key in ("condiment", "space"):
            if clear and x - clear[-1][1] <= GAP + 0.01:
                clear[-1] = (clear[-1][0], x + w)
            else:
                clear.append((x, x + w))
        x += w + GAP + gaps[n + 1]
    st.prep = max(clear, key=lambda c: c[1] - c[0]) if clear else (0.0, 0.0)
    if cfg.flow == "rl":
        for i in st.items:
            i.x = L - i.x
            i.s0, i.s1 = L - i.s1, L - i.s0
        st.prep = (L - st.prep[1], L - st.prep[0])
    count = {}
    for i in sorted(st.items, key=lambda i: i.x):
        if i.eq.mount != C.SPACE and sum(1 for j in st.items if j.key == i.key) > 1:
            count[i.key] = count.get(i.key, 0) + 1
            i.n = count[i.key]


# ---------------------------------------------------------------------------------------------------------------------
# 3. Floor sink and filter
# ---------------------------------------------------------------------------------------------------------------------
def drain_x(i):
    return i.x - min(3.0, i.w / 4.0)


def cw_x(i):
    return i.x + min(3.0, i.w / 4.0)


def _wet_centre(st):
    ds = [i for i in st.items if i.eq.drain and i.eq.mount == C.COUNTER]
    if not ds:
        ws = [i for i in st.items if i.eq.cw and i.eq.mount == C.COUNTER]
        return (sum(i.x for i in ws) / len(ws)) if ws else None
    tot = sum(i.eq.dfu or 0.5 for i in ds)
    return sum(i.x * (i.eq.dfu or 0.5) for i in ds) / tot


def _groups(ds):
    """The draining machines, left to right, in as many groups as floor sinks are needed."""
    ds = sorted(ds, key=drain_x)
    n = int(math.ceil(len(ds) / float(C.FS_LINES))) or 1
    per = int(math.ceil(len(ds) / float(n)))
    return [ds[k:k + per] for k in range(0, len(ds), per)] or [[]]


def _place_floor_sink(st):
    cfg = st.cfg
    c = _wet_centre(st)
    if c is None:
        return
    ds = [i for i in st.items if i.eq.drain and i.eq.mount == C.COUNTER]
    mode = cfg.floor_sink
    if mode == "auto":
        mode = "under"
    W = C.UTILITY_W
    lo, hi = st.corner[0], st.L - st.corner[1] - W        # where a bay can start
    groups = _groups(ds)
    centres = [(sum(i.x * (i.eq.dfu or 0.5) for i in g) / sum(i.eq.dfu or 0.5 for i in g)) if g else c for g in groups]
    at, mine = None, None
    anc = anchor_of(cfg)
    if anc:                                # where the user put it; with more than one, the group nearest gets it
        face = cfg.counter_d - cfg.overhang
        fx = anc[1] if anc[0] == "start" else st.L - anc[1]
        at = (min(max(fx, lo + FS_HALF + 1.0), hi + W - FS_HALF - 1.0),
              min(max(anc[2], FS_HALF), cfg.counter_d + max(cfg.aisle, 24.0) - FS_HALF))
        if abs(at[0] - fx) > 0.01 or abs(at[1] - anc[2]) > 0.01:
            st.notes.append(u"The floor sink was moved to {0} from the {1} and {2} from the wall: where you put it "
                            u"is off the station.".format(C.fmt_ft_in(at[0] if anc[0] == "start" else st.L - at[0]),
                                                          anc[0], C.fmt_ft_in(at[1])))
        mine = min(range(len(groups)), key=lambda k: abs(centres[k] - at[0]))
        under = at[1] + FS_HALF <= face + 0.01
        st.fs_straddle = not under and at[1] - FS_HALF < cfg.counter_d - 0.01
        st.fs_at = at
        mode = "under" if under else "front"
    st.fs_mode = "front" if mode == "front" else "under"
    x0s = []
    for k, g in enumerate(groups):
        gc = centres[k]
        if k == mine and mode == "under":
            x0 = min(max(round((at[0] - W / 2.0) / 6.0) * 6.0, lo), hi)
        elif mode == "left" and k == 0:
            x0 = lo
        elif mode == "right" and k == len(groups) - 1:
            x0 = hi
        else:
            x0 = min(max(round((gc - W / 2.0) / 6.0) * 6.0, lo), hi)
        if k != mine and x0s and x0 < x0s[-1] + W:
            x0 = x0s[-1] + W
        x0s.append(x0)
        bay = Cab("doors" if mode == "front" else "utility", x0, W)
        if k == 0 or mode != "front":
            st.bays.append(bay)
        if g:
            if k == mine:
                fs = Inst("floor_sink", at[0], at[1] - FS_HALF, 0.0, u"drain")
            elif mode == "front":
                fs = Inst("floor_sink", min(max(gc, 8.0), st.L - 8.0), cfg.counter_d + FS_FRONT - 6.0, 0.0, u"drain")
            else:
                fs = Inst("floor_sink", x0 + W / 2.0, cfg.counter_d - cfg.overhang - FS_INSET - 6.0, 0.0, u"drain")
            fs.serves = g
            st.items.append(fs)
    for n, fs in enumerate(st.of("floor_sink")):
        fs.n = n + 1 if len(groups) > 1 else 0
    if mine is not None and len(st.bays) > 1:              # two bays never share a place
        st.bays.sort(key=lambda b: b.x0)
        for a, b in zip(st.bays, st.bays[1:]):
            if b.x0 < a.x1:
                b.x0 = a.x1
    st.bay = st.bays[0]
    x0 = st.bay.x0
    if any(i.eq.cw for i in st.items if i.eq.mount == C.COUNTER):
        f = C.EQUIP["filter"]
        risers = [cw_x(i) for i in st.items if i.eq.cw and i.eq.mount == C.COUNTER]
        sides = (x0 + 1.0 + f.d / 2.0, x0 + W - 1.0 - f.d / 2.0)       # on either side panel of the bay
        x = max(sides, key=lambda s: min(abs(s - r) for r in risers))
        turn = 1 if x == sides[0] else -1                              # its back to that side panel
        st.items.append(Inst("filter", x, cfg.chase + 2.0, 2.0, u"water", w=f.d, d=f.w, turn=turn))


# ---------------------------------------------------------------------------------------------------------------------
# 4. Cabinets
# ---------------------------------------------------------------------------------------------------------------------
def fill(n):
    """Cabinet widths that make up n inches (a multiple of 6), the widest first."""
    out = []
    rest = n - 6.0 * math.floor(n / 6.0 + 1e-6)          # what is left of a length that is no multiple of 6
    n = int(round(n - rest))
    if n < 0:
        return []
    while n >= 72:
        out.append(36.0)
        n -= 36
    out += {66: [36.0, 30.0], 60: [30.0, 30.0], 54: [30.0, 24.0], 48: [24.0, 24.0], 42: [24.0, 18.0], 36: [36.0],
            30: [30.0], 24: [24.0], 18: [18.0], 12: [12.0], 6: [6.0], 0: []}[n]
    if rest > 0.5:
        out.append(round(rest, 3))
    return out


def _zone_at(st, x):
    best = None
    for i in st.counter:
        if i.x0 - GAP <= x <= i.x1 + GAP:
            return i.zone
        if best is None or abs(i.x - x) < abs(best.x - x):
            best = i
    return best.zone if best else u""


def _place_cabinets(st):
    fixed = []
    fixed += st.bays
    c0, c1 = st.corner
    corner = None
    if c0 or c1:                           # the corner of an L: blind behind the return, or open on two sides
        corner = Cab("corner", 0.0 if c0 else st.L - c1, c0 or c1)
        corner.deep = bool(st.cfg.ret_of)  # an outside corner has no wall behind it: the cabinet fills the square
        fixed.append(corner)
    for t in st.of("trash"):
        x0 = min(max(round((t.x - C.TRASH_W / 2.0) / 6.0) * 6.0, c0), st.L - c1 - C.TRASH_W)
        c = Cab("trash", x0, C.TRASH_W)
        free = not [f for f in fixed if c.x0 < f.x1 and f.x0 < c.x1]
        if free and 0.0 <= c.x0 and c.x1 <= st.L:
            fixed.append(c)
        else:
            st.notes.append(u"The trash chute is over the utility bay: its bin stands in the bay.")
    fixed.sort(key=lambda c: c.x0)
    # supplies where they are used; cup tubes hang 2 ft below the top, so doors there
    soft = (u"prep", u"lids", u"food") + ((u"cups",) if not st.of("cup_tubes") else ())
    cabs, x = [], 0.0
    for f in fixed + [None]:
        end = f.x0 if f is not None else st.L
        for w in fill(end - x):
            kind = "filler" if w < 12.0 else (
                "drawers" if _zone_at(st, x + w / 2.0) in soft else "doors")
            cabs.append(Cab(kind, x, w))
            x += w
        if f is not None:
            cabs.append(f)
            x = f.x1
    st.cabs = cabs
    beside = None
    if corner is not None and not corner.deep:           # a blind corner is reached through the cabinet beside it
        k = cabs.index(corner)
        nb = [c for c in (cabs[:k][::-1] if c1 else cabs[k + 1:]) if c.kind != "filler"]    # past a filler panel
        beside = nb[0] if nb else None
        if beside is not None and beside.kind == "drawers":
            beside.kind = "doors"
    st.beside = beside
    if not any(c.kind == "drawers" for c in cabs):       # supplies need one
        ds = [c for c in cabs if c.kind == "doors" and c not in st.bays and c is not beside]
        if ds:
            min(ds, key=lambda c: abs(c.x - (st.prep[0] + st.prep[1]) / 2.0)).kind = "drawers"


# ---------------------------------------------------------------------------------------------------------------------
# 5-6. Pipes
# ---------------------------------------------------------------------------------------------------------------------
def _drain_nets(st):
    for fs in st.of("floor_sink"):
        _drain_to(st, fs)


def _drain_to(st, fs):
    cfg = st.cfg
    fx, fy = fs.x, fs.y + fs.d / 2.0
    top = cfg.cab_h - RUN_TOP_BELOW
    k = C.DRAIN_SLOPE / 12.0
    per = C.FS_LINES // 2
    taken = []
    for side in (-1, 1):
        grp = sorted([i for i in fs.serves if (drain_x(i) < fx) == (side < 0)], key=lambda i: abs(drain_x(i) - fx))
        for r, i in enumerate(grp):
            dia = i.eq.drain
            n = Net("indirect", u"{0}: indirect waste {1}".format(i.name, C.fmt_pipe(dia)), i)
            xd, yd = drain_x(i), i.y - DRAIN_STUB
            xs = fx + side * (LANE0 + LANE * (r % per))
            ye = fy - 2.5 * (r // per)             # a second row of outlets, short of the first
            if abs(xd - xs) < 3.0:                 # straight down the chase and out: no short leg along it
                xs = xd
            while any(abs(xs - tx) < 1.5 and abs(ye - ty) < 2.0 for tx, ty in taken):
                ye -= 2.5
            taken.append((xs, ye))
            z1 = top - RUN_STEP * r
            z2 = z1 - k * abs(xd - xs)
            gap = max(2.0 * dia, C.AIR_GAP_MIN)
            a = (xd, yd, cfg.counter_h + STUB_Z)
            if st.fs_mode == "front":
                ye = max(ye - 2.0, fs.y + 1.0)         # short of its centre, over its near half
                zf = min(z2, max(gap + 1.0, gap + 0.25 + k * abs(ye - yd)))      # low, and still falling to the end
                pts = [a, (xd, yd, z1), (xs, yd, z2), (xs, yd, zf), (xs, ye, zf - k * abs(ye - yd))]
            else:
                pts = [a, (xd, yd, z1), (xs, yd, z2), (xs, ye, z2 - k * abs(ye - yd)), (xs, ye, gap)]
            pts = n.add(pts, dia)
            n.ends[pts[0]] = i
            n.air_gap = pts[-1][2]
            n.low = min(p[2] for p in pts[:-1])
            n.sink = fs
            st.nets.append(n)


def _water_net(st):
    cfg = st.cfg
    ws = sorted([i for i in st.items if i.eq.cw and i.eq.mount == C.COUNTER], key=cw_x)
    fl = st.of("filter")
    if not ws or not fl:
        return
    f = fl[0]
    yh, zh = cfg.back_gap - CW_STUB, cfg.cab_h - CW_BELOW
    main = 0.75 if (len(ws) > 5 or sum(i.eq.gph for i in ws) > 60.0) else 0.5
    n = Net("cw", u"Filtered cold water {0}".format(C.fmt_pipe(main)))
    nodes = sorted([(cw_x(i), i) for i in ws] + [(f.x, None)], key=lambda t: t[0])
    for (xa, _a), (xb, _b) in zip(nodes, nodes[1:]):
        n.add([(xa, yh, zh), (xb, yh, zh)], main)
    for x, i in nodes:
        if i is None:
            p = n.add([(x, yh, zh), (x, f.y + f.d / 2.0, zh), (x, f.y + f.d / 2.0, f.z + f.h)], main)
            n.ends[p[-1]] = f
        else:
            p = n.add([(x, yh, zh), (x, yh, cfg.counter_h + STUB_Z)], i.eq.cw)
            n.ends[p[-1]] = i
    n.main = main
    st.nets.append(n)


# ---------------------------------------------------------------------------------------------------------------------
# 7. Power, light, floor
# ---------------------------------------------------------------------------------------------------------------------
def _place_power(st):
    cfg = st.cfg
    z = cfg.counter_h + C.OUTLET_H_OVER_COUNTER
    for i in [i for i in st.items if i.eq.mount == C.COUNTER and i.eq.powered]:
        x = min(max(i.x + i.w / 2.0 - 4.0, st.wall[0] + 3.0, 3.0), min(st.wall[1], st.L) - 3.0)
        st.items.append(Inst("recept", x, 0.0, z, u"power", of=i))


def light_count(cfg, L):
    if cfg.lights == "pendant":
        return max(1, int(round(L / 60.0)))
    if cfg.lights == "ceiling":
        return max(2, int(math.ceil(L / 36.0)))
    return 0


def _place_lights(st):
    cfg = st.cfg
    n = light_count(cfg, st.L)
    key = {"pendant": "pendant", "ceiling": "downlight"}.get(cfg.lights)
    if not key:
        return
    eq = C.EQUIP[key]
    z = cfg.light_h if key == "pendant" else cfg.ceiling_h - eq.h
    y = cfg.counter_d - 8.0
    for k in range(n):
        st.items.append(Inst(key, st.L * (k + 0.5) / n, y - eq.d / 2.0, z, u"light"))


def _place_zones(st):
    cfg = st.cfg
    D = cfg.counter_d
    f0, f1 = st.front
    st.zones.append(Zone(u"Customer aisle", "info", f0, f1, D, D + cfg.aisle, C.REFS["route"]))
    groups = {}
    for i in st.counter:
        if i.zone in (u"coffee", u"cold", u"prep", u"food"):
            groups.setdefault(i.zone, []).append(i)
    for zone, its in sorted(groups.items()):
        c = (min(i.x0 for i in its) + max(i.x1 for i in its)) / 2.0
        c = min(max(c, f0 + C.ADA_CFS[0] / 2.0), f1 - C.ADA_CFS[0] / 2.0) if f1 - f0 >= C.ADA_CFS[0] else (f0 + f1) / 2.0
        st.zones.append(Zone(u"Clear floor space: {0}".format({u"coffee": u"coffee", u"cold": u"cold beverages",
                                                              u"prep": u"condiments", u"food": u"food"}[zone]), "ada",
                             c - C.ADA_CFS[0] / 2.0, c + C.ADA_CFS[0] / 2.0, D, D + C.ADA_CFS[1], C.REFS["cfs"],
                             of=its[len(its) // 2]))


def _leg_of(st, r):
    """The return's frame in the main run's."""
    D, at, q = st.D, side_of(st.cfg), 0
    if st.cfg.ell == "in":
        q = 1 if at == "right" else -1
        return Leg(q, st.L if at == "right" else 0.0, D if at == "right" else D + r.L)
    q = -1 if at == "right" else 1
    return Leg(q, st.L if at == "right" else 0.0, D if at == "right" else D - r.L)


def _number(st):
    """Machines of a kind are numbered across both runs, from the customer's left."""
    row = []
    for leg in st.phys:
        row += sorted([i for i in leg.items if i.slot is not None and i.eq.mount != C.SPACE], key=lambda i: i.x)
    count = {}
    for i in row:
        i.n = 0
        if sum(1 for j in row if j.key == i.key) > 1:
            count[i.key] = count.get(i.key, 0) + 1
            i.n = count[i.key]


def plan(cfg):
    st = Station(cfg)
    st.prep = (0.0, 0.0)
    st.beside = None
    if cfg.ell and not cfg.ret_of:
        st.ret = plan(ret_cfg(cfg))
        for i in st.ret.items:
            i.leg = 1
    _place_counter(st)
    _place_floor_sink(st)
    _place_cabinets(st)
    _drain_nets(st)
    _water_net(st)
    _place_power(st)
    _place_lights(st)
    _place_zones(st)
    if st.ret is not None:
        st.ret.leg = _leg_of(st, st.ret)
        _number(st)
    return st
