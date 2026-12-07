# -*- coding: utf-8 -*-
"""Kitchen layout engine: packs the items along the walls of a W x D room and finds the smallest room that
works.

Order (each step sees everything placed before it):
  1. door on the front wall (left / center / right of it), its egress approach kept clear
  2. hot line: the Type I hood on the back wall (left / center / right) with the hood appliances centred under
     it; a steel baffle wherever a fryer sits next to an open flame (NFPA 96 12.1.2.3)
  3. floor items by wall - back (prep / cold line next to the hood), corner items (mop basin), left (wash
     line), right (cold line), front (service / storage). An item goes to the first spot along its wall where
     it fits, keeps a work aisle in front (at least WORK_WIDTH of it free), and does not close another item's
     aisle, the door approach or a keep-clear zone. 'auto' items try the other walls when theirs is full.
  4. under / in-floor: grease interceptor under the 3-compartment sink, pan-type floor sinks at the indirect
     waste fixtures (shared when within reach), a floor drain in front of the cook line, a receptor for the
     water heater relief
  5. wall devices: suppression cabinet by the hood, water heater by the mop basin, pull station 10-20 ft from
     the hood on the way out (outside the door when the room is too small), Class K extinguisher, horn/strobe
  6. ceiling: makeup air diffusers 6 ft+ from the hood, heat detector
  7. splash guards on hand sinks within 18" of food / warewashing surfaces

Pure Python (CPython-testable). Inches.
"""

import math

from commkitchen import catalog as C
from commkitchen import sprites as S

TOL = 0.01


class Config(object):
    """Everything the user decides. W / D None: optimise that dimension."""

    def __init__(self, **kw):
        self.W = None
        self.D = None
        self.aisle = C.AISLE_WORK
        self.hood_len = None              # None: the next stock hood over the cook line; or a length in inches
        self.shape = "rect"               # rect (all walls) | L-left | L-right | galley: the walls the line uses
        self.sides = {}                   # {left / right / front: wall | open | counter}; missing = wall
        self.hardwired = []               # item keys wired direct (a disconnect) instead of cord-and-plug
        self.service = "208Y/120"         # 208Y/120 (three phase) | 120/240 (single phase)
        self.gas_route = "ceiling"        # ceiling | floor: where the gas main runs from the meter
        self.switches = True              # light switch at the door, hood fan / light switch
        self.fuel_shutoff = True
        self.ss_finish = True             # stainless wall finish behind the hood, 18" past each end
        self.tile_floor = True            # 6x6 red quarry tile floor
        self.counter_outlets = True       # GFCI at prep tables and counters
        self.hood_pos = "left"            # left | center | right on the back wall
        self.hot = list(C.DEFAULT_HOT)
        self.line = list(C.DEFAULT_LINE)  # [(key, count, wall)]
        self.max_ratio = 2.5             # longest side / shortest side (optimiser)
        self.mua_mode = "hood"            # hood (front-face supply plenum on the hood) | ceiling diffusers
        self.door_pos = "right"           # left | center | right on the front wall | auto
        self.door_leaf = C.DOOR_LEAF
        self.door_swing = "out"
        self.auto_baffle = True
        self.suppression = True
        self.pull_station = True
        self.k_ext = True
        self.horn_strobe = True
        self.heat_det = True
        self.mua = True
        self.mua_fraction = C.MUA_FRACTION
        self.water_heater = True
        self.grease_int = True
        self.floor_sinks = True
        self.floor_drain = True
        self.auto_guard = True
        self.ceiling_h = 120.0
        self.handsink_dist = C.HANDSINK_MAX_DIST
        self.splash_trigger = C.SPLASH_TRIGGER
        self.inlet_f = C.INLET_F
        self.setpoint_f = C.SETPOINT_F
        self.tankless_btu = C.TANKLESS_BTU
        # grease interceptor (outside), sewer, MEP networks, ceiling, roof
        self.gi_min_gal = C.GI_MIN_GAL
        self.gi_gal = None                # force a size (None: DFU table, not below gi_min_gal)
        self.sewer_wall = "back"          # the building sewer / GGI side
        self.roof_h = None                # roof deck height (None: ceiling + 6 ft, ROOF_ABOVE_CEILING)
        self.staff = 2
        self.gas_meter_ft = C.GAS_METER_FT
        self.cooling = True               # kitchen rooftop unit + supply / return
        self.lights = True                # 2x4 LED troffers by the lumen method
        self.receptacles = True
        self.add_missing = True           # Update model: add what code requires and the room does not have
        self.roof_units = True            # exhaust fan, makeup air unit, rooftop unit
        for k, v in kw.items():
            setattr(self, k, v)

    def to_dict(self):
        return dict((k, v) for k, v in self.__dict__.items() if not k.startswith("_"))

    @classmethod
    def from_dict(cls, d):
        c = cls()
        for k, v in (d or {}).items():
            if hasattr(c, k):
                if k == "line":
                    v = [tuple(x) for x in v]
                setattr(c, k, v)
        return c

    def side(self, wall):
        """What stands on that side of the room: wall | open | counter. The hood wall is always a wall."""
        return "wall" if wall == "back" else (self.sides or {}).get(wall, "wall")


# the walls each layout puts equipment on
SHAPE_WALLS = {"rect": ("back", "left", "right", "front"), "L-left": ("back", "left"), "L-right": ("back", "right"),
               "galley": ("back", "front")}
# the sides a layout starts with (the two line walls are full walls; the inside of the L / the galley ends are free)
SHAPE_SIDES = {"rect": {}, "L-left": {"front": "counter", "right": "open"},
               "L-right": {"front": "counter", "left": "open"}, "galley": {"left": "open", "right": "open"}}


def line_walls(cfg):
    """Walls equipment stands against: the layout's, where they are real walls."""
    return [w for w in SHAPE_WALLS.get(cfg.shape, S.WALLS) if cfg.side(w) == "wall"]


def door_wall(cfg):
    if cfg.shape == "galley":
        return "left" if cfg.door_pos == "left" else "right"
    return "front"


def hood_need(cfg):
    """Cook line + 6\" overhang each side."""
    return lineup_width(cfg) + 2.0 * C.HOOD_OVERHANG


def stock_hood(need):
    """Next stock hood length that covers `need` (past the list: whole feet)."""
    for s in C.HOOD_SIZES:
        if s >= need - TOL:
            return s
    return math.ceil((need - TOL) / 12.0) * 12.0


def hood_len(cfg):
    """The hood length used: the one set, else the next stock size over the cook line."""
    return float(cfg.hood_len) if cfg.hood_len else stock_hood(hood_need(cfg))


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------
def overlaps(a, b, tol=TOL):
    return a[0] < b[2] - tol and b[0] < a[2] - tol and a[1] < b[3] - tol and b[1] < a[3] - tol


def inside(r, W, D, tol=TOL):
    return r[0] >= -tol and r[1] >= -tol and r[2] <= W + tol and r[3] <= D + tol


def hits_any(a, rects, tol=TOL):
    """overlaps(a, r) for any r - a plain loop (generators are slow in IronPython)."""
    a0, a1, a2, a3 = a
    for r in rects:
        if a0 < r[2] - tol and r[0] < a2 - tol and a1 < r[3] - tol and r[1] < a3 - tol:
            return True
    return False


def rect_dist(a, b):
    du = max(a[0] - b[2], b[0] - a[2], 0.0)
    dv = max(a[1] - b[3], b[1] - a[3], 0.0)
    return math.sqrt(du * du + dv * dv)


def pt_rect_dist(p, r):
    du = max(r[0] - p[0], 0.0, p[0] - r[2])
    dv = max(r[1] - p[1], 0.0, p[1] - r[3])
    return math.sqrt(du * du + dv * dv)


def along_span(wall, r):
    """The rect's extent along the wall's direction."""
    return (r[0], r[2]) if wall in ("back", "front") else (r[1], r[3])


def free_width(zone, wall, blockers):
    """Largest free run of `zone` along the wall once the blockers' projections are taken out."""
    z0, z1 = along_span(wall, zone)
    cuts = []
    for b in blockers:
        if overlaps(zone, b):
            a0, a1 = along_span(wall, b)
            cuts.append((max(a0, z0), min(a1, z1)))
    cuts.sort()
    best, cur = 0.0, z0
    for a0, a1 in cuts:
        if a0 > cur:
            best = max(best, a0 - cur)
        cur = max(cur, a1)
    return max(best, z1 - cur)


def need_width(inst):
    return min(inst.w, C.WORK_WIDTH)


# ---------------------------------------------------------------------------
# Packer
# ---------------------------------------------------------------------------
def make(key, wall, along, W, D, cfg, **kw):
    return S.Inst(C.EQUIP[key], wall, along, W, D, aisle=cfg.aisle, **kw)


COUNTER_KEYS = ("food_display48",)           # what stands on a counter side
SMALL = ("fuel_shutoff", "hood_switch", "light_switch", "horn_strobe")     # devices that may share a wall with others


# what hangs on the wall above the basin: soap and towel dispensers, the mop faucet, a table's backsplash
WALL_TOP = {"hand_sink": 72.0, "mop_sink": 48.0, "worktable48": 40.0}


class Packer(object):
    def __init__(self, cfg, W, D):
        self.cfg, self.W, self.D = cfg, float(W), float(D)
        self.insts = []
        self.door = None
        self.door_keep = []
        self.failures = []
        self.notes = []

    # -- what blocks what (cached until something is added) ------------------------------
    def _refresh(self):
        n = len(self.insts)
        if getattr(self, "_n", -1) == n:
            return
        self._n = n
        self._sol = [i for i in self.insts if i.solid]
        keeps = list(self.door_keep)
        for i in self.insts:
            for z in i.zdefs:
                if z.kind == S.KEEP:
                    keeps.append(i.zones[z.name])
        self._keeps = keeps

    def solid_insts(self):
        self._refresh()
        return self._sol

    def solids(self):
        return [i.body for i in self.solid_insts()]

    def keeps(self):
        self._refresh()
        return self._keeps

    def floor_ok(self, it, hood=None):
        """Can `it` (a floor / wall item) stand where it is?"""
        W, D = self.W, self.D
        b = it.body
        if not inside(b, W, D):
            return False
        sol = self.solid_insts()
        for o in sol:
            if overlaps(b, o.body):
                return False
        for k in self.keeps():
            if overlaps(b, k):
                return False
        hood = hood or self.hood()
        if hood is not None and it.eq.hood == "no" and overlaps(b, hood.body):
            return False                       # only hood appliances (or hood-ok items) under the hood
        wz = it.zones.get("work")
        if wz is not None:
            if not inside(wz, W, D):
                return False
            if free_width(wz, it.wall, [o.body for o in sol]) < need_width(it) - TOL:
                return False
        return not self.closes_aisle(b, sol)

    def closes_aisle(self, b, sol=None):
        """Would a body at rect `b` close the work aisle of an item already placed?"""
        for o in (self.solid_insts() if sol is None else sol):
            oz = o.zones.get("work")
            if oz is not None and overlaps(b, oz):
                blockers = [x.body for x in sol if x is not o] if sol is not None else                     [x.body for x in self.solid_insts() if x is not o]
                blockers.append(b)
                if free_width(oz, o.wall, blockers) < need_width(o) - TOL:
                    return True
        return False

    def hood(self):
        for i in self.insts:
            if i.key == "hood":
                return i
        return None

    def candidates(self, wall, w, rects, lo=0.0, hi=None):
        """Centre positions along `wall` worth trying: the wall start, and against every rect's ends."""
        L = S.wall_len(wall, self.W, self.D)
        hi = L if hi is None else hi
        out = set([lo + w / 2.0, hi - w / 2.0])
        for r in rects:
            a0, a1 = along_span(wall, r)
            out.add(a1 + w / 2.0)
            out.add(a0 - w / 2.0)
        return sorted(x for x in out if lo + w / 2.0 - TOL <= x <= hi - w / 2.0 + TOL)

    def place_floor(self, key, walls, label=None):
        eq = C.EQUIP[key]
        W, D = self.W, self.D
        for wall in walls:
            side = self.cfg.side(wall)
            if side == "open" or (side == "counter" and key not in COUNTER_KEYS):
                continue
            sol = self.solid_insts()
            blockers = [i.body for i in sol] + self.keeps()
            rects = blockers + [i.zones["work"] for i in sol if "work" in i.zones]
            if eq.hood == "no":
                h = self.hood()
                if h is not None:
                    blockers.append(h.body)    # only hood appliances (or hood-ok items) under the hood
            for a in self.candidates(wall, eq.w, rects):
                b = S.wall_rect(wall, a - eq.w / 2.0, a + eq.w / 2.0, 0.0, eq.d, W, D)
                if not inside(b, W, D) or hits_any(b, blockers) or self.closes_aisle(b, sol):
                    continue
                it = make(key, wall, a, W, D, self.cfg)
                if self.floor_ok(it):
                    it.label = label
                    self.insts.append(it)
                    return it
        return None

    def high_ok(self, it, stacked=False):
        """Wall device: free wall (nothing on the wall reaching its height), access zone clear. stacked: two devices one
        above the other are fine (they are already there)."""
        W, D = self.W, self.D
        if self.cfg.side(it.wall) != "wall":
            return False                         # nothing to mount it on
        if it.source != "exterior" and not inside(it.body, W, D):
            return False
        lo, hi = it.lo, it.hi
        for o in self.insts:
            if o is it or o.wall != it.wall or o.key == "ss_panel" or \
                    o.eq.mount in (C.CEILING, C.INFLOOR, C.UNDER, C.EXTERIOR, C.BURIED, C.ROOF):
                continue
            if o.y0 > 1.0:
                continue                         # not against the wall
            if o.lo < hi - TOL and lo < o.hi - TOL:
                if (not stacked and o.eq.mount == C.WALLHIGH and o.key not in SMALL and it.key not in SMALL) or \
                        (max(o.z1, WALL_TOP.get(o.key, 0.0)) > it.z0 - 2.0 and o.z0 < it.z1 + 2.0):
                    return False
        h = self.hood()
        if h is not None and h is not it and overlaps(it.body, h.body) and it.z1 > h.z0 - 2.0:
            return False
        d = self.door
        if d is not None and d.wall == it.wall and it.z0 < 86.0 and d.lo - C.DOOR_JAMB < hi and lo < d.hi + C.DOOR_JAMB:
            return False
        az = it.zones.get("access")
        if az is not None:
            if not inside(az, W, D):
                return False
            low = access_low(it)
            for o in self.insts:
                if o.solid and overlaps(az, o.body) and o.z1 > low:
                    return False
        return True

    def place_high(self, key, order, check=None):
        """First wall spot (by `order`: list of (wall, along) wishes, best first) that passes."""
        for wall, a in order:
            it = make(key, wall, a, self.W, self.D, self.cfg)
            if self.high_ok(it) and (check is None or check(it)):
                self.insts.append(it)
                return it
        return None

    def wall_spots(self, w, near=None, walls=S.WALLS, step=6.0):
        """(wall, along) spots on the given walls, nearest to point `near` first."""
        spots = []
        for wall in walls:
            L = S.wall_len(wall, self.W, self.D)
            a = w / 2.0 + 2.0
            while a <= L - w / 2.0 - 2.0 + TOL:
                spots.append((wall, a))
                a += step
        if near is not None:
            def dist(s):
                p = S.wall_point(s[0], s[1], 0.0, self.W, self.D)
                return (p[0] - near[0]) ** 2 + (p[1] - near[1]) ** 2
            spots.sort(key=dist)
        return spots


def make_door(cfg, W, D):
    """The way in: a door on the front wall (a galley: at the end), an opening where that side is not a wall."""
    wall = door_wall(cfg)
    pos = cfg.door_pos if cfg.door_pos in ("left", "center", "right") else "right"
    if cfg.shape == "galley":
        pos = "center"
        a, hinge = D / 2.0, "lo"
    else:
        a, hinge = _door_along(cfg, W, pos)
    d = S.Door(wall, a, cfg.door_leaf, cfg.door_swing, hinge)
    d.opening = cfg.side(wall) != "wall"
    if d.opening:
        d.swing = "out"
    return d


def _door_along(cfg, W, pos):
    leaf = cfg.door_leaf
    off = C.DOOR_JAMB + 2.0 + leaf / 2.0
    if pos == "left":
        return off, "lo"
    if pos == "center":
        return W / 2.0, "lo"
    return W - off, "hi"


def hot_lineup(cfg):
    """Appliance keys under the hood, with baffles where a fryer meets an open flame."""
    out = []
    for k in cfg.hot:
        if out and cfg.auto_baffle:
            a, b = C.EQUIP[out[-1]] if out[-1] != "baffle" else None, C.EQUIP[k]
            if a is not None and ((a.fryer and b.open_flame) or (a.open_flame and b.fryer)):
                out.append("baffle")
        out.append(k)
    return out


def lineup_width(cfg):
    return sum(C.EQUIP[k].w for k in hot_lineup(cfg))


def expand_line(cfg):
    """[(key, walls to try, label)] in placing order."""
    hs = 0
    hs_walls = ["left", "front", "back", "right"]
    items = []
    lw = line_walls(cfg)
    for key, count, wall in cfg.line:
        if key not in C.EQUIP:
            continue
        for n in range(int(count)):
            if key in COUNTER_KEYS:
                walls = [w for w in S.WALLS if cfg.side(w) == "counter"] or lw
            elif wall and wall != "auto":
                walls = [wall]
            elif key == "hand_sink":
                first = hs_walls[hs % 4]
                walls = [first] + [w for w in ("left", "back", "front", "right") if w != first]
                walls = [w for w in walls if cfg.side(w) == "wall"]
            else:
                first = C.DEFAULT_WALL.get(key, "front")
                walls = [first] + [w for w in ("back", "left", "right", "front") if w != first]
                walls = [w for w in walls if w in lw] or ["back"]
            label = None
            if key == "hand_sink":
                hs += 1
                label = u"Hand sink {0}".format(hs)
            items.append((key, walls, label))
    order = {"back": 0, "left": 2, "right": 3, "front": 4}

    def rank(it):
        key, walls, _l = it
        if C.EQUIP[key].corner_ok:
            return 1
        return order.get(walls[0], 5)
    items = sorted(items, key=rank)          # stable: list order kept inside a wall
    return items


def pack(cfg, W, D, full=True):
    """Place everything in a W x D room. Returns a Scene (scene.failures lists what did not fit).
    full=False (size search): door, hood line and floor items only - the rest never decides the size."""
    P = Packer(cfg, W, D)
    W, D = float(W), float(D)

    # 1. door
    P.door = make_door(cfg, W, D)
    P.door_keep = [r for _n, r in P.door.zones(W, D, C.AISLE_MIN)]

    # 2. hood + hot line
    L = hood_len(cfg)
    if L > W + TOL:
        P.failures.append(("hood", u"The {0} hood is longer than the room is wide".format(C.fmt_ft_in(L))))
    else:
        ha = {"left": L / 2.0, "center": W / 2.0, "right": W - L / 2.0}.get(cfg.hood_pos, L / 2.0)
        hood = make("hood", "back", ha, W, D, cfg, w=L)
        P.insts.append(hood)
        keys = hot_lineup(cfg)
        A = sum(C.EQUIP[k].w for k in keys)
        x = ha - A / 2.0
        for k in keys:
            eq = C.EQUIP[k]
            it = make(k, "back", x + eq.w / 2.0, W, D, cfg)
            x += eq.w
            if k != "baffle" and not P.floor_ok(it, hood):
                P.failures.append((k, u"No room for {0} under the hood (aisle / door)".format(eq.Label)))
            P.insts.append(it)

    # 3. floor items (the size search only needs to know whether all fit: stop at the first that does not)
    if full or not P.failures:
        for key, walls, label in expand_line(cfg):
            if P.place_floor(key, walls, label) is None:
                P.failures.append((key, u"No wall space for {0}".format(label or C.EQUIP[key].Label)))
                if not full:
                    break

        if full or not P.failures:
            fill_counters(P, cfg, W, D, full)

        if full or not P.failures:
            if not cover_stations(P, cfg, W, D) and not full:
                P.failures.append(("hand_sink", u"A food station is more than {0} from a hand sink".format(
                    C.fmt_ft_in(cfg.handsink_dist))))

    if not full:
        sc = S.Scene(cfg, W, D, P.door, P.insts)
        sc.failures = P.failures
        return sc

    add_companions(P, cfg, W, D)
    sc = S.Scene(cfg, W, D, P.door, P.insts)
    sc.failures = P.failures
    sc.notes = P.notes
    return sc


def hand_reach(P, st, h):
    """Walking distance worker to hand sink, as the rule measures it."""
    p, q = st.front_point(P.W, P.D), h.front_point(P.W, P.D)
    return abs(p[0] - q[0]) + abs(p[1] - q[1])


def cover_stations(P, cfg, W, D, move=True):
    """Hand sinks within reach of every food station: move one, or add one, where a station is too far."""
    lim = cfg.handsink_dist
    for _n in range(4):
        hs = [i for i in P.insts if i.key == "hand_sink"]
        if not hs:
            return True
        sts = [i for i in P.insts if i.solid and i.eq.station]
        if not any(min(hand_reach(P, s, h) for h in hs) > lim + TOL for s in sts):
            return True
        eq = C.EQUIP["hand_sink"]
        best = None
        for drop in (hs if move else []) + [None]:                      # each sink moved, then one more
            rest = [h for h in hs if h is not drop]
            if drop is not None:
                at = P.insts.index(drop)
                P.insts.remove(drop)
                P._n = -1
            blockers = P.solids() + P.keeps()
            for wall in S.WALLS:
                if cfg.side(wall) != "wall":
                    continue
                for a in P.candidates(wall, eq.w, blockers + [i.zones["work"] for i in P.solid_insts()
                                                              if "work" in i.zones]):
                    it = make("hand_sink", wall, a, W, D, cfg)
                    if not P.floor_ok(it):
                        continue
                    left = sum([1 for s in sts if min([hand_reach(P, s, h) for h in rest + [it]]) > lim + TOL])
                    tot = sum([min([hand_reach(P, s, h) for h in rest + [it]]) for s in sts])
                    sc = (left, drop is None, tot)
                    if best is None or sc < best[0]:
                        best = (sc, drop, it)
            if drop is not None:
                P.insts.insert(at, drop)
                P._n = -1
        if best is None:
            return False
        _sc, drop, it = best
        far = sum([1 for s in sts if min([hand_reach(P, s, h) for h in hs]) > lim + TOL])
        if _sc[0] >= far:
            return False
        if drop is not None:
            P.insts.remove(drop)
            it.label = drop.label
        else:
            it.label = u"Hand sink {0}".format(len(hs) + 1)
            P.notes.append(u"Hand sink {0} added: a food station was more than {1} from one.".format(
                len(hs) + 1, C.fmt_ft_in(lim)))
        P.insts.append(it)
        P._n = -1
    return False


def fill_counters(P, cfg, W, D, full=True):
    """Food display units on the counter sides: as many as fit, one at least."""
    for wall in S.WALLS:
        if cfg.side(wall) != "counter":
            continue
        n = sum(1 for i in P.insts if i.key in COUNTER_KEYS and i.wall == wall)
        while P.place_floor("food_display48", [wall]) is not None:
            n += 1
            if not full:
                break
        if not n:
            P.failures.append(("food_display48", u"No room for a food display counter on the {0} side".format(wall)))


def add_companions(P, cfg, W, D):
    """Everything that follows from the equipment: what is already in the Packer (kept from the model) stays."""
    hood = P.hood()
    has = lambda k: any(i.key == k for i in P.insts)

    # 4. in floor / water heater, 5. wall devices: each companion beside what it serves (assemblies)
    if cfg.water_heater and not has("water_heater"):
        add_water_heater(P, cfg, W, D)
    if cfg.floor_sinks:
        add_floor_sinks(P, cfg, W, D)
    if cfg.grease_int and not has("grease_int"):
        place_ggi(P, cfg, W, D)
    if hood is not None and cfg.suppression and not has("ansul"):
        add_suppression(P, cfg, W, D)
    if hood is not None and cfg.pull_station and not has("pull_station"):
        add_pull_station(P, cfg, W, D)
    if hood is not None and cfg.k_ext and not has("k_ext"):
        add_k_ext(P, cfg, W, D)
    if hood is not None and cfg.fuel_shutoff and not has("fuel_shutoff"):
        add_by_hood(P, cfg, W, D, "fuel_shutoff")
    if hood is not None and cfg.switches and not has("hood_switch"):
        add_by_hood(P, cfg, W, D, "hood_switch")
    if cfg.switches and not has("light_switch"):
        add_light_switch(P, cfg, W, D)
    if cfg.horn_strobe and not has("horn_strobe"):
        add_strobe(P, cfg, W, D)
    if hood is not None and cfg.ss_finish and not has("ss_panel"):
        add_ss_panels(P, cfg, W, D)

    # 6. ceiling (makeup air first; heat detector, cooling and lights in ceiling_layout)
    if cfg.mua and cfg.mua_mode == "ceiling" and hood is not None and not has("mua"):
        for (u, v) in mua_spots(cfg, W, D, hood):
            P.insts.append(make("mua", "back", u, W, D, cfg, y0=v - 12.0))

    if cfg.heat_det or cfg.cooling or cfg.lights:
        ceiling_layout(P, cfg, W, D, hood)
    if cfg.receptacles:
        place_receptacles(P, cfg, W, D)
    if cfg.roof_units:
        roof_layout(P, cfg, W, D, hood)

    # 7. splash guards
    guard_check(P.insts, cfg, W, D)


# ---------------------------------------------------------------------------
# Companions: each placed beside what it serves. pack() calls them in order; Kitchen Check calls them on a
# Packer holding what is really in the room to suggest a spot for a missing one.
# ---------------------------------------------------------------------------
def _door_pt(P):
    if P.door is None:
        return (P.W / 2.0, P.D)
    return S.wall_point(P.door.wall, P.door.along, 0.0, P.W, P.D)


def add_water_heater(P, cfg, W, D):
    """On the wall right above the mop sink (relief / condensate into it)."""
    door_pt = _door_pt(P)
    mop = next((i for i in P.insts if i.key == "mop_sink"), None)
    near = mop.centre() if mop is not None else door_pt
    first = []
    if mop is not None and mop.y0 < 1.0:          # within the basin's width, nearest its centre first
        wh = C.EQUIP["water_heater"].w
        for k in range(0, int(mop.w / 2.0) + 7, 3):
            for a in ((mop.along + k, mop.along - k) if k else (mop.along,)):
                if mop.lo - 3.0 <= a - wh / 2.0 and a + wh / 2.0 <= mop.hi + 3.0:
                    first.append((mop.wall, a))
    return P.place_high("water_heater", first + P.wall_spots(C.EQUIP["water_heater"].w, near))


def add_floor_sinks(P, cfg, W, D, drain=True, relief=True):
    """Indirect waste receptors under what drains indirectly, the floor drain at the hood line, the water
    heater's relief receptor. Only where none is within reach already. Returns the floor sinks added."""
    added = []
    hood = P.hood()
    sinks = [i for i in P.insts if i.key == "floor_sink" and (i.role or "indirect waste") == "indirect waste"]
    for it in [i for i in P.insts if i.eq.indirect]:
        dp = S.wall_point(it.wall, it.along, it.d, W, D)
        got = None
        for fs in sinks:
            if math.hypot(fs.centre()[0] - dp[0], fs.centre()[1] - dp[1]) <= C.INDIRECT_MAX:
                got = fs
                break
        if got is None:
            got = make("floor_sink", it.wall, it.along, W, D, cfg, y0=it.d - 6.0, role="indirect waste")
            sinks.append(got)
            P.insts.append(got)
            added.append(got)
        if it.key not in got.serves:
            got.serves.append(it.key)
    if drain and cfg.floor_drain and hood is not None and \
            not any(i.key == "floor_sink" and i.role == "floor drain" for i in P.insts):
        hot = [i for i in P.insts if i.wall == hood.wall and i.eq.hood == "required"]
        dd = max([i.d for i in hot] or [30.0])
        fd = make("floor_sink", hood.wall, hood.along, W, D, cfg, y0=dd + 6.0, role="floor drain")
        fd.serves.append("floor")
        P.insts.append(fd)
        added.append(fd)
    wh = next((i for i in P.insts if i.key == "water_heater"), None)
    if relief and wh is not None:
        whp = S.wall_point(wh.wall, wh.along, 0.0, W, D)
        rec = [i for i in P.insts if i.key in ("floor_sink", "mop_sink")]
        if not any(pt_rect_dist(whp, r.body) <= C.WH_DRAIN_MAX for r in rec):
            fs = make("floor_sink", wh.wall, wh.along, W, D, cfg, y0=8.0, role="relief receptor")
            fs.serves.append("water_heater")
            P.insts.append(fs)
            added.append(fs)
    return added


def add_suppression(P, cfg, W, D):
    """Wet-chemical cabinet on a wall within 6 ft of the hood (else on the hood end)."""
    hood = P.hood()
    if hood is None:
        return None
    w = hood.wall
    side = [("left", 10.0), ("right", 10.0)] if w == "back" else [(x, 10.0) for x in S.WALLS if x != w]
    ends = [(w, hood.lo - 10.0), (w, hood.hi + 10.0)] + side
    spots = P.wall_spots(C.EQUIP["ansul"].w, hood.centre())
    it = P.place_high("ansul", ends + spots, lambda it: rect_dist(it.body, hood.body) <= 72.0)
    if it is None:
        it = make("ansul", w, hood.lo + 8.0, W, D, cfg, z0=hood.z0 - 30.0, z1=hood.z0)
        it.label = u"Suppression cabinet (on the hood end)"
        it.zdefs, it.zones = [], {}
        P.insts.append(it)
        P.notes.append(u"Suppression cabinet: no free wall within 6 ft of the hood - mounted on the hood end.")
    return it


def add_by_hood(P, cfg, W, D, key):
    """A small wall device at 48\" by the hood: the fuel cut-off / reset by the suppression cabinet, the fan and
    light switch at the hood's end - reachable without leaning over the cooking."""
    hood = P.hood()
    near = None
    if key == "fuel_shutoff":
        near = next((i for i in P.insts if i.key == "ansul"), None)
    c = (near or hood).centre()
    cook = [i for i in P.insts if i.eq.hood == "required"]
    spots = P.wall_spots(C.EQUIP[key].w, c, step=3.0)

    def off_line(it):
        return not any(i.wall == it.wall and i.lo < it.hi and it.lo < i.hi for i in cook)

    def reach(it):                               # nothing taller than a counter in front (ADA 308.2.2)
        z = S.wall_rect(it.wall, it.lo, it.hi, 0.0, 24.0, W, D)
        return not any(i.solid and i.z1 > 46.0 and overlaps(i.body, z) for i in P.insts)
    return P.place_high(key, spots, lambda it: off_line(it) and reach(it)) or \
        P.place_high(key, spots, off_line) or P.place_high(key, spots)


def add_light_switch(P, cfg, W, D):
    """Inside, on the latch side of the door; by an opening, on the nearest wall."""
    d = P.door
    spots = []
    if d is not None and cfg.side(d.wall) == "wall":
        latch = d.hi + C.DOOR_JAMB + 4.0 if d.hinge == "lo" else d.lo - C.DOOR_JAMB - 4.0
        other = d.lo - C.DOOR_JAMB - 4.0 if d.hinge == "lo" else d.hi + C.DOOR_JAMB + 4.0
        spots = [(d.wall, latch), (d.wall, other)]
    return P.place_high("light_switch", spots + P.wall_spots(C.EQUIP["light_switch"].w, _door_pt(P), step=3.0))


def add_strobe(P, cfg, W, D):
    """Horn / strobe on a wall facing the cook line, near the hood and not above it."""
    hood = P.hood()
    if hood is None:
        return P.place_high("horn_strobe", P.wall_spots(C.EQUIP["horn_strobe"].w, (W / 2.0, D)))
    spots = P.wall_spots(C.EQUIP["horn_strobe"].w, hood.centre())
    return P.place_high("horn_strobe", spots, lambda it: rect_dist(it.body, hood.body) >= 12.0) or \
        P.place_high("horn_strobe", spots)


def add_ss_panels(P, cfg, W, D):
    """Stainless wall finish behind the hood, 18\" past each end; at a corner it returns along the side wall
    (hood depth + 18\")."""
    hood = P.hood()
    wall, L = hood.wall, S.wall_len(hood.wall, W, D)
    x = C.HOOD_FINISH_EXT
    lo, hi = max(hood.lo - x, 0.0), min(hood.hi + x, L)
    out = [make("ss_panel", wall, (lo + hi) / 2.0, W, D, cfg, w=hi - lo)]
    near0, near1 = (("left", "right") if wall in ("back", "front") else ("back", "front"))
    run = hood.d + x
    for side, gap in ((near0, hood.lo), (near1, L - hood.hi)):
        if gap >= x - TOL or cfg.side(side) != "wall":
            continue
        Ls = S.wall_len(side, W, D)
        r = min(run, Ls)
        d = P.door
        at0 = wall in ("back", "left")           # the side wall's start is the hood wall's corner
        if d is not None and d.wall == side:
            r = min(r, d.lo - C.DOOR_JAMB if at0 else Ls - d.hi - C.DOOR_JAMB)
        if r > 6.0:
            out.append(make("ss_panel", side, r / 2.0 if at0 else Ls - r / 2.0, W, D, cfg, w=r))
    for it in out:
        it.label = u"Stainless wall finish {0}".format(C.fmt_ft_in(it.w))
    P.insts.extend(out)
    return out


def add_pull_station(P, cfg, W, D):
    """In the egress path, 10-20 ft from the hood: inside by the door, else outside beyond it."""
    hood = P.hood()
    if hood is None:
        return None
    door_pt = _door_pt(P)

    def in_range(it):
        return C.PULL_MIN - TOL <= rect_dist(it.body, hood.body) <= C.PULL_MAX + TOL
    spots = P.wall_spots(C.EQUIP["pull_station"].w, door_pt)
    spots = [s for s in spots if math.hypot(*[a - b for a, b in zip(S.wall_point(s[0], s[1], 0.0, W, D),
                                                                       door_pt)]) <= 72.0]
    got = P.place_high("pull_station", spots, in_range)
    if got is not None or P.door is None:
        return got
    d = P.door
    if cfg.side(d.wall) != "wall":            # the way out is an open side: any wall in range, then over a counter
        spots = P.wall_spots(C.EQUIP["pull_station"].w, door_pt, step=3.0)
        got = P.place_high("pull_station", spots, in_range)
        if got is not None:
            return got
        for ok in (in_range, lambda it: True):
            if ok is not in_range:            # the nearest to the range the walls here allow
                def off(s):
                    p = S.wall_point(s[0], s[1], 0.0, W, D)
                    x = pt_rect_dist(p, hood.body)
                    return max(C.PULL_MIN - x, x - C.PULL_MAX, 0.0)
                spots = sorted(spots, key=off)
            for wall, a in spots:
                it = make("pull_station", wall, a, W, D, cfg)
                it.zdefs, it.zones = [], {}
                if P.high_ok(it) and ok(it):
                    P.insts.append(it)
                    if ok is not in_range:
                        P.notes.append(u"Pull station: no wall here is 10-20 ft from the hood - put it in the egress "
                                       u"path in the store.")
                    return it
        return None
    L = S.wall_len(d.wall, W, D)
    outs = sorted([d.hi + 12.0 + 6.0 * k for k in range(60)] + [d.lo - 12.0 - 6.0 * k for k in range(60)],
                  key=lambda a: abs(a - d.along))
    outs = [a for a in outs if 3.0 <= a <= L - 3.0]
    for a in outs:
        it = make("pull_station", d.wall, a, W, D, cfg, source="exterior")
        if in_range(it):
            P.insts.append(it)
            P.notes.append(u"Pull station outside the kitchen, on the egress side of the door wall: no spot "
                           u"inside is 10-20 ft from the hood.")
            return it
    it = make("pull_station", d.wall, d.hi + 12.0, W, D, cfg, source="exterior")
    P.insts.append(it)
    P.notes.append(u"Pull station: put it in the egress path beyond the kitchen door, 10-20 ft from the "
                   u"hood (the kitchen is too small for that on its own walls).")
    return it


def add_k_ext(P, cfg, W, D):
    """Class K extinguisher on the way out, within 30 ft of the cooking."""
    hood = P.hood()
    if hood is None:
        return None
    door_pt = _door_pt(P)
    spots = P.wall_spots(C.EQUIP["k_ext"].w, door_pt)
    cook = [i for i in P.insts if i.eq.hood == "required"] or [hood]

    def near(it):                             # travel, as the rule measures it
        c = it.centre()
        return max([abs(c[0] - i.centre()[0]) + abs(c[1] - i.centre()[1]) for i in cook]) <= C.K_EXT_MAX
    got = P.place_high("k_ext", spots, near)
    if got is not None:
        return got
    for wall, a in spots:                     # over a low counter: bottom 38", top 60" (NFPA 10 6.1.3.8)
        it = make("k_ext", wall, a, W, D, cfg, z0=38.0, z1=60.0)
        it.zdefs, it.zones = [], {}
        if P.high_ok(it) and near(it):
            P.insts.append(it)
            return it
    if P.door is None or cfg.side(P.door.wall) != "wall":
        return None
    d = P.door
    it = make("k_ext", d.wall, d.lo - 12.0 if d.lo - 12.0 > 6.0 else d.hi + 24.0, W, D, cfg, source="exterior")
    P.notes.append(u"Class K extinguisher outside the kitchen door: no free wall inside.")
    P.insts.append(it)
    return it


def access_low(it):
    """Items no taller than this do not block `it`'s access zone: a wall-hung water heater is serviced at its own
    height (IFGC 306 working space in front of the unit), so counters below it do not count."""
    return it.z0 if it.key == "water_heater" else C.LOW_ITEM


def place_ggi(P, cfg, W, D):
    """Gravity grease interceptor outside the sewer wall, opposite the grease receptors, sized by DFU."""
    from commkitchen import rules as R
    g = R.gi_calc(cfg, P.insts)
    if not g["rows"]:
        return None
    wall = cfg.sewer_wall if cfg.sewer_wall in S.WALLS else "back"
    gw, gl, _gh = g["dims"]
    rec = [i for i in P.insts if i.key in ("floor_sink", "mop_sink")]
    al = [along_span(wall, i.body) for i in rec]
    a = sum((x0 + x1) / 2.0 for x0, x1 in al) / len(al)
    Lw = S.wall_len(wall, W, D)
    d = P.door
    if wall == "front" and d is not None and d.lo - gw / 2.0 - 24.0 < a < d.hi + gw / 2.0 + 24.0:
        a = d.lo - gw / 2.0 - 24.0 if d.lo - gw / 2.0 - 24.0 > gw / 2.0 else d.hi + gw / 2.0 + 24.0
    a = min(max(a, gw / 2.0), max(Lw - gw / 2.0, gw / 2.0))
    it = make("grease_int", wall, a, W, D, cfg, w=gw, d=gl)
    it.family = C.ggi_family(g["gal"])
    it.label = u"Grease interceptor {0:,} gal (outside)".format(g["gal"])
    it.gal, it.dfu = g["gal"], g["dfu"]
    P.insts.append(it)
    return it


def _free_spots(W, D, w, d, blocked, margin=12.0, step=6.0, gap=6.0):
    out = []
    v = margin + d / 2.0
    while v <= D - margin - d / 2.0 + TOL:
        u = margin + w / 2.0
        while u <= W - margin - w / 2.0 + TOL:
            r = (u - w / 2.0, v - d / 2.0, u + w / 2.0, v + d / 2.0)
            g = (r[0] - gap, r[1] - gap, r[2] + gap, r[3] + gap)
            if not hits_any(g, blocked):
                out.append((u, v))
            u += step
        v += step
    return out


def _spread(cands, n, first, apart):
    """Pick n of cands: the one nearest `first`, then each farthest from those taken, at least `apart` apart."""
    if not cands or n <= 0:
        return []
    got = [min(cands, key=lambda c: (c[0] - first[0]) ** 2 + (c[1] - first[1]) ** 2)]
    while len(got) < n:
        best, bd = None, -1.0
        for c in cands:
            dmin = min(math.hypot(c[0] - a, c[1] - b) for a, b in got)
            if dmin >= apart - TOL and dmin > bd:
                best, bd = c, dmin
        if best is None:
            break
        got.append(best)
    return got


def ceiling_layout(P, cfg, W, D, hood):
    """Ceiling, in order of need: heat detector, 2x4 LED troffers (50 fc, FDA 6-303.11), cooling supply diffusers,
    return grille - clear of the hood, the makeup air diffusers and each other (adjacent ceiling tiles allowed)."""
    from commkitchen import rules as R
    blocked = [i.body for i in P.insts if i.eq.mount == C.CEILING]
    if hood is not None:
        h = hood.body
        blocked.append((h[0] - 6.0, h[1], h[2] + 6.0, h[3] + 6.0))

    def add(key, uv, label=None):
        e = C.EQUIP[key]
        it = make(key, "back", uv[0], W, D, cfg, y0=uv[1] - e.d / 2.0)
        it.label = label
        P.insts.append(it)
        blocked.append(it.body)
        return it

    have = lambda k: any(i.key == k for i in P.insts)
    if cfg.heat_det and not have("heat_det"):
        sp = _free_spots(W, D, 6.0, 6.0, blocked, gap=0.5)
        hc = (hood.along, hood.d + 24.0) if hood is not None else (W / 2.0, D / 2.0)
        if sp:
            add("heat_det", min(sp, key=lambda c: (c[0] - hc[0]) ** 2 + (c[1] - hc[1]) ** 2))
    lc = R.light_calc(cfg, W, D)
    if cfg.lights and not have("light"):
        sp = _free_spots(W, D, 48.0, 24.0, blocked, margin=6.0, gap=0.5)
        best = []
        for apart in (72.0, 54.0, 36.0, 24.0):
            got = _spread(sp, lc["n"], (W / 2.0, D / 2.0), apart)
            if len(got) > len(best):
                best = got
            if len(best) >= lc["n"]:
                break
        for uv in best:
            add("light", uv)
        if len(best) < lc["n"]:
            P.notes.append(u"Lights: {0} of {1} troffers fit on the ceiling clear of the hood and diffusers.".format(
                len(best), lc["n"]))
    if cfg.cooling and not (have("sup_diff") or have("ret_grille")):
        cool = R.cooling_calc(cfg, P.insts, W, D)
        # the return grilles first (any free tile away from the hood), then the supplies spread over the rest
        sp = _free_spots(W, D, 24.0, 24.0, blocked, margin=3.0, gap=0.5)
        if sp:
            hc = ((hood.body[0] + hood.body[2]) / 2.0, 0.0) if hood is not None else (0.0, 0.0)
            ret = sorted(sp, key=lambda c: -((c[0] - hc[0]) ** 2 + (c[1] - hc[1]) ** 2))
            got = _spread(ret, cool["returns"], ret[0], 48.0)
            for uv in got:
                add("ret_grille", uv)
            if len(got) < cool["returns"]:
                P.notes.append(u"Cooling: {0} of {1} return grilles fit.".format(len(got), cool["returns"]))
        far = [hood.body] if hood is not None else []
        n = cool["supplies"]
        sd = []
        for apart_hood in (C.MUA_MIN_FROM_HOOD, 48.0, 24.0, -12.0):     # keep supply air off the hood when it fits
            sp = [c for c in _free_spots(W, D, 24.0, 24.0, blocked, margin=3.0, gap=0.5)
                  if all(pt_rect_dist(c, b) >= apart_hood + 12.0 - TOL for b in far)]
            for apart in (72.0, 48.0, 30.0):
                got = _spread(sp, n, (W / 2.0, D / 2.0), apart)
                if len(got) > len(sd):
                    sd = got
                if len(sd) >= n:
                    break
            if len(sd) >= n:
                break
        for uv in sd:
            add("sup_diff", uv)
        if len(sd) < n:
            P.notes.append(u"Cooling: {0} of {1} supply diffusers fit on the ceiling.".format(len(sd), n))


def hard_wired(cfg, key):
    """Wired direct to its own circuit through a disconnect, instead of a cord and plug."""
    return key in C.EQUIP and (C.EQUIP[key].kw > C.PLUG_MAX_KW or key in (cfg.hardwired or []))


def place_receptacles(P, cfg, W, D):
    """Power at every powered floor item: a GFCI receptacle (NEC 210.8(B)), or a disconnect above it when it is
    wired direct (NEC 422.31); GFCI outlets over the work and prep tables."""
    from commkitchen import elec as EL
    from commkitchen import famspecs as FS
    specs = FS.cached_specs()
    for it in list(P.insts):
        if it.eq.mount not in (C.FLOOR, C.WALL):
            continue
        sp = specs.get(it.eq.family)
        if it.eq.kw and sp is not None:
            base = S.base_of(it, W, D, cfg.ceiling_h)
            for (system, _dia, pos, _n) in FS.spec_ports(sp):
                if system != FS.POWER:
                    continue
                u, v, z = S.local_to_room(base, pos[0], pos[1], pos[2])
                a = u if it.wall in ("back", "front") else v
                if hard_wired(cfg, it.key):
                    z0 = max(it.z1 + 4.0, C.EQUIP["disconnect"].z0)
                    if z0 + 10.0 > cfg.ceiling_h - 4.0:
                        z0 = z
                    r = make("disconnect", it.wall, a, W, D, cfg, z0=z0, z1=z0 + 10.0)
                    what = u"Disconnect"
                else:
                    r = make("recept", it.wall, a, W, D, cfg, z0=z - 2.25, z1=z + 2.25)
                    what = u"GFCI receptacle"
                r.label = u"{0} - {1} ({2})".format(what, it.name, EL.rating(cfg, it.eq.kw))
                r.serves.append(it.key)
                r.of = it
                P.insts.append(r)
                break
        if cfg.counter_outlets and it.key in ("worktable48", "prep_table48") and cfg.side(it.wall) == "wall":
            z0 = max(it.z1 + 3.0, 43.0)
            r = make("recept", it.wall, it.along, W, D, cfg, z0=z0, z1=z0 + 4.5, role="counter")
            r.label = u"GFCI outlet over the {0}".format(it.name)
            r.of = it
            P.insts.append(r)


def roof_layout(P, cfg, W, D, hood):
    """Upblast exhaust fan over the hood collar; makeup air unit and kitchen rooftop unit 10 ft+ from it,
    as close as possible to what they serve (preferably over the kitchen)."""
    fan = next((i for i in P.insts if i.key == "exh_fan"), None)
    have = lambda k: any(i.key == k for i in P.insts)
    if hood is not None and fan is None:
        e = C.EQUIP["exh_fan"]
        fan = make("exh_fan", "back", hood.along, W, D, cfg, y0=12.0 - e.d / 2.0)   # collar 12" off the wall
        P.insts.append(fan)
    units = ([fan.body] if fan is not None else []) + [i.body for i in P.insts if i.key in ("mua_unit", "rtu")]

    def put(key, target):
        e = C.EQUIP[key]
        got = []
        v = -96.0
        while v <= D + 96.0 + TOL:
            u = -96.0
            while u <= W + 96.0 + TOL:
                r = (u - e.w / 2.0, v - e.d / 2.0, u + e.w / 2.0, v + e.d / 2.0)
                ok = fan is None or rect_dist(r, fan.body) >= C.INTAKE_SEP - TOL
                if ok:
                    for b in units:
                        if b is not (fan.body if fan else None) and rect_dist(r, b) < 36.0:
                            ok = False
                            break
                if ok and key in risers:
                    for (x, y, rr) in risers[key]:     # its duct risers clear of the ceiling terminals
                        pu, pv = u - x, v - y
                        inside_ = rr + 6.0 <= pu <= W - rr - 6.0 and rr + 6.0 <= pv <= D - rr - 6.0
                        outside_ = (pu < -rr - 12.0 or pu > W + rr + 12.0 or pv < -rr - 12.0 or
                                    pv > D + rr + 12.0)
                        if not (inside_ or outside_):
                            ok = False                 # the duct comes down clear of the kitchen walls
                            break
                        for t in terms:
                            if math.hypot(pu - t[0], pv - t[1]) < rr + 12.0:
                                ok = False
                                break
                        if not ok:
                            break
                if ok:
                    c = math.hypot(u - target[0], v - target[1])
                    if not inside(r, W, D):
                        c += 240.0                  # over the store roof: longer ducts
                    got.append((c, u, v))
                u += 12.0
            v += 12.0
        if not got:
            return None
        got.sort()
        best = got[0][1:]
        alts = []                                   # other places for it, when its ducts do not route from here
        for _c, u, v in got[1:]:
            if all([math.hypot(u - a, v - b) >= 24.0 for a, b in alts + [best]]):
                alts.append((u, v))
                if len(alts) >= 16:
                    break
        it = make(key, "back", best[0], W, D, cfg, y0=best[1] - e.d / 2.0)
        it.alts = alts
        P.insts.append(it)
        units.append(it.body)
        return it

    from commkitchen import famspecs as FS
    sp = FS.cached_specs()
    risers = {}
    for key in ("mua_unit", "rtu"):
        e = C.EQUIP[key]
        got = sp.get(e.family)
        if got is not None:
            # a unit facing into the room from the back wall: local x -> -u, local -y -> +v
            risers[key] = [(pos[0], pos[1], dia / 2.0) for (_s, dia, pos, _n) in FS.spec_ports(got)
                           if _s in ("SupplyAir", "ReturnAir")]
    terms = [i.centre() for i in P.insts if i.key in ("sup_diff", "ret_grille", "mua")]

    def centroid(keys, default):
        pts = [i.centre() for i in P.insts if i.key in keys]
        if not pts:
            return default
        return (sum(p[0] for p in pts) / len(pts), sum(p[1] for p in pts) / len(pts))
    if cfg.mua and hood is not None and not have("mua_unit"):
        tgt = centroid(("mua",), (W / 2.0, D / 2.0)) if cfg.mua_mode == "ceiling" else             (hood.along, hood.d - 12.0)
        put("mua_unit", tgt)
    if cfg.cooling and not have("rtu"):
        put("rtu", centroid(("sup_diff", "ret_grille"), (W / 2.0, D / 2.0)))


SPLASH_SOURCES = ("three_comp", "prep_sink", "dump_sink", "ice")


def splash_needs(hs, insts, trigger):
    """Sides ('lo' / 'hi' along the hand sink's wall) where food prep or warewashing is within `trigger`."""
    need = []
    for o in insts:
        if o is hs or not o.solid:
            continue
        if not (o.eq.station or o.key in SPLASH_SOURCES):
            continue
        if rect_dist(hs.body, o.body) < trigger - TOL:
            oc, hc = o.centre(), hs.centre()
            du, dv = S.wall_dir(hs.wall)
            side = "hi" if (oc[0] - hc[0]) * du + (oc[1] - hc[1]) * dv > 0 else "lo"
            if side not in need:
                need.append(side)
    return need


def guard_check(insts, cfg, W, D):
    for hs in [i for i in insts if i.key == "hand_sink"]:
        hs.guard_need = splash_needs(hs, insts, cfg.splash_trigger)
        if cfg.auto_guard and hs.source == "plan":
            hs.guards = list(hs.guard_need)


def mua_cfm(cfg, scene_or_insts):
    from commkitchen import rules as R
    return R.hood_calc(cfg, scene_or_insts)["mua_cfm"]


def mua_spots(cfg, W, D, hood):
    """Ceiling diffuser centres: as close to the hood as allowed (6 ft+ from it), 6 ft apart (4 ft when that
    does not fit them all), inside the room."""
    from commkitchen import rules as R
    calc = R.hood_calc_len(cfg, hood.w)
    n = max(1, int(math.ceil(calc["mua_cfm"] / C.MUA_DIFFUSER_CFM - 1e-9)))
    cands = []
    v = 12.0
    while v <= D - 12.0 + TOL:
        u = 12.0
        while u <= W - 12.0 + TOL:
            r = (u - 12.0, v - 12.0, u + 12.0, v + 12.0)
            d = rect_dist(r, hood.body)
            if d >= C.MUA_MIN_FROM_HOOD - TOL:
                cands.append((d, abs(u - hood.along), u, v))
            u += 6.0
        v += 6.0
    cands.sort()
    out = []
    for gap in (72.0, 48.0):                   # 6 ft apart if they fit, else on a 4 ft ceiling grid
        out = []
        for _d, _x, u, v in cands:
            ok = True
            for a, b in out:
                if math.hypot(u - a, v - b) < gap:
                    ok = False
                    break
            if ok:
                out.append((u, v))
                if len(out) >= n:
                    return out
    return out


# ---------------------------------------------------------------------------
# Size optimiser
# ---------------------------------------------------------------------------
def fits(sc):
    return not sc.failures


def _min_d(cfg, W, lo, hi, stats, hint=None):
    """Smallest D in [lo, hi] (2" steps) where everything fits; None if hi does not fit.
    `hint`: the answer for a neighbouring width - tried first, so a step of W usually costs two packs."""
    memo = stats.setdefault("memo", {})

    def ok(D):
        k = (W, D)
        got = memo.get(k)
        if got is None:
            stats["n"] += 1
            got = memo[k] = fits(pack(cfg, W, D, False))
        return got
    lo, hi = int(math.floor(lo / 2.0)) * 2, int(math.ceil(hi / 2.0)) * 2
    if hi < lo:
        return None
    if hint is not None:
        h = int(math.ceil(hint / 2.0)) * 2
        if lo <= h <= hi:
            if ok(h):
                if h - 2 < lo or not ok(h - 2):
                    return h
                hi = h - 2                     # fits: search below
            else:
                lo = h                         # does not fit: search above
    if not ok(hi):
        return None
    step = 2                                   # the answer is usually just under hi: gallop down first
    while hi - step >= lo:
        if not ok(hi - step):
            lo = hi - step
            break
        hi -= step
        step *= 2
    while hi - lo > 2:
        mid = int((lo + hi) / 4) * 2
        if ok(mid):
            hi = mid
        else:
            lo = mid
    return lo if ok(lo) else hi


def optimize(cfg, max_w=480.0, max_d=420.0):
    """Smallest W x D that fits (fixed cfg.W / cfg.D honoured; sides within cfg.max_ratio).
    Returns (scene, info)."""
    stats = {"n": 0}
    hot_d = max([C.EQUIP[k].d for k in cfg.hot] or [30.0])
    d_lo = float(cfg.D) if cfg.D else hot_d + cfg.aisle
    d_hi = float(cfg.D) if cfg.D else max_d
    w_lo = max(hood_len(cfg), 96.0)
    ws = [float(cfg.W)] if cfg.W else [w_lo + 6.0 * i for i in range(int((max_w - w_lo) / 6.0) + 1)]
    ratio = float(cfg.max_ratio or 99.0)
    box = {"best": None, "hint": None}

    def consider(W):
        best = box["best"]
        lo, cap = d_lo, d_hi
        if not cfg.D:
            lo, cap = max(lo, W / ratio), min(cap, W * ratio)
        if best is not None:
            cap = min(cap, best[0] / W)
        if cap < lo:
            return
        D = _min_d(cfg, W, lo, cap, stats, box["hint"])
        if D is None:
            return
        box["hint"] = D
        a = W * D
        if best is None or a < best[0] - 1e-6 or (abs(a - best[0]) < 1e-6 and abs(W - D) < abs(best[1] - best[2])):
            box["best"] = (a, W, D)

    for W in ws:
        best = box["best"]
        if best is not None and W * max(d_lo, W / ratio if not cfg.D else d_lo) >= best[0]:
            break
        consider(W)
    if box["best"] is not None and not cfg.W:
        W0 = box["best"][1]
        for dw in (-4, -2, 2, 4):
            if W0 + dw >= w_lo:
                box["hint"] = box["best"][2]
                consider(float(W0 + dw))
    best = box["best"]
    if best is None:
        sc = pack(cfg, float(cfg.W or max_w), float(cfg.D or max_d))
        return sc, {"ok": False, "evals": stats["n"], "why": {}}
    sc = pack(cfg, best[1], best[2])
    return sc, {"ok": True, "evals": stats["n"], "why": binding(cfg, best[1], best[2])}


def binding(cfg, W, D):
    """Why the room is not smaller: what fails 2\" narrower / shallower."""
    out = {}
    if not cfg.W:
        sc = pack(cfg, W - 2.0, D, False)
        out["W"] = sc.failures[0][1] if sc.failures else u"(fits narrower at this depth)"
    if not cfg.D:
        sc = pack(cfg, W, D - 2.0, False)
        out["D"] = sc.failures[0][1] if sc.failures else u"(fits shallower at this width)"
    return out


def plan(cfg):
    """Layout for the config: optimised, or packed in the fixed W x D. Tries every door position on 'auto'."""
    if cfg.door_pos == "auto":
        res = None
        for pos in (("right", "left") if cfg.shape == "galley" else ("right", "left", "center")):
            c = Config.from_dict(cfg.to_dict())
            c.door_pos = pos
            sc, info = plan(c)
            info["door_pos"] = pos
            if res is None or (fits(sc) and (not fits(res[0]) or sc.W * sc.D < res[0].W * res[0].D - 1e-6)):
                res = (sc, info)
        return res
    if cfg.W and cfg.D:
        sc = pack(cfg, cfg.W, cfg.D)
        return sc, {"ok": fits(sc), "evals": 1, "why": {}}
    return optimize(cfg)
