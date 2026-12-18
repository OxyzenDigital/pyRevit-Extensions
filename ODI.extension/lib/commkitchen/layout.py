# -*- coding: utf-8 -*-
"""Kitchen layout engine: packs the items along the walls of a W x D room and finds the smallest room that works.

The room is a rectangle: the cook line on one side of the aisle, prep and cleaning on the other. An L is the same
rectangle bent: both wings have equipment on both sides of their aisle, the outer side is longer by the corner.

Order (each step sees everything placed before it):
  1. the way in, on the side the search finds best or the user picks; its approach kept clear
  2. the Type I hood on the hood wall with its appliances centred under it (a steel baffle wherever a fryer sits next to an
     open flame, NFPA 96 12.1.2.3). No appliance that needs one: no hood, and nothing that comes with it
  3. the first prep table, opposite the cook line
  4. cleaning as one group: the mop sink at the outer end, the 3-compartment sink, the dump sink. 12" from cooking, prep
     and refrigeration; when the room given is too tight for that, splash guards on the sinks
  5. the other equipment, beside the cook line first
  6. one hand sink near the way in or the prep table; more only where a food station is over 20 ft from one
     A floor item goes where it fits, keeps a work aisle in front (at least WORK_WIDTH of it free), and does not close
     another item's aisle, the door approach or a keep-clear zone.
  7. what follows from the equipment: drying shelf, floor sinks, floor drain, water heater, interceptor, fire protection,
     switches, makeup air, lights, cooling, power, roof units, splash guards

Pure Python (CPython-testable). Inches.
"""

from odishared import jsontext as json
import math

from commkitchen import catalog as C
from commkitchen import drainage as DR
from commkitchen import sprites as S
from odishared import flow as FL

TOL = 0.01


class Config(object):
    """Everything the user decides. W / D None: optimise that dimension."""

    def __init__(self, **kw):
        self.W = None
        self.D = None
        self.aisle = C.AISLE_WORK
        self.hood_len = None              # None: the next stock hood over the cook line; or a length in inches
        self.hood_on = True               # False: no Type I hood, so no appliance that needs one
        self.shape = "rect"               # rect | ell-left | ell-right: bent, the corner at the left / right of the hood
        self.sides = {}                   # {wall: wall | part (behind equipment only) | open | counter}; missing = wall
        self.wing_back = None             # ell: depth of the hood wing / width of the side wing; None: the
        self.wing_side = None             #      deepest items and the aisle
        self.splash_gap = C.SINK_GAP      # cleaning sinks to cooking, prep and refrigeration
        self.splash_mode = "gap"          # gap (a guard only where a given room is too tight) | guard (no gap kept)
        self.wash_wall = "auto"           # wall the cleaning group stands on
        self.wash_end = "auto"            # lo | hi: the end of it the mop sink is at
        self.dry_shelf = True             # wall shelf for drying above the 3-compartment sink
        self.hardwired = []               # item keys wired direct (a disconnect) instead of cord-and-plug
        self.service = "208Y/120"         # 208Y/120 (three phase) | 120/240 (single phase)
        self.gas_route = "ceiling"        # ceiling | floor: where the gas main runs from the meter
        self.switches = True              # light switch at the door, hood fan / light switch
        self.fuel_shutoff = True
        self.ss_finish = True             # stainless wall finish behind the hood, 18" past each end
        self.tile_floor = True            # 6x6 red quarry tile floor
        self.counter_outlets = True       # GFCI at prep tables and counters
        self.hood_pos = "auto"            # left | center | right on the back wall; auto: each is tried
        self.hot = list(C.DEFAULT_HOT)
        self.line = list(C.DEFAULT_LINE)  # [(key, count, wall)]
        self.arrange = None               # the user's own arrangement of it (arrange.py); None: automatic
        self.max_ratio = 2.5             # longest side / shortest side (optimiser)
        self.mua_mode = "hood"            # hood (front-face supply plenum on the hood) | ceiling diffusers
        self.door_wall = "auto"           # any wall
        self.door_pos = "auto"            # left | center | right along it (a side wall: hood side | aisle | far side)
        self.door_leaf = C.DOOR_LEAF
        self.door_leaves = 1              # 2: a pair
        self.door_swing = "both"          # both ways | out | in
        self.door_hinge = "lo"            # a door that is there (door_pos a number): the end its hinge is at
        # a room that is there (roomfit.py sets these; nothing of them is a setting)
        self.doors = []                   # its other doors: [(wall, along, leaf, leaves, swing, hinge)]
        self.blocks = []                  # what stands in it and is not the kitchen's: [(name, (u0, v0, u1, v1), z0, z1)]
        self.standing = []                # its equipment that stays where it is: [{key, wall, along, y0, w, d, z0, z1, id, label}]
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
        self.insp_chamber = True          # inspection / sampling chamber after the interceptor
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
        self.sewer_wall = "auto"          # the building sewer / GGI side; auto: along the cleaning sinks
        self.flow_world = None            # the way the waste water goes in the model (odishared.flow); None: sewer_wall
        self.sewer_frame = None           # ((Ux, Uy), (Vx, Vy)) in the model once it is known where the kitchen goes
        self.roof_h = None                # roof deck height (None: ceiling + 6 ft, ROOF_ABOVE_CEILING)
        self.staff = 2
        self.gas_meter_ft = C.GAS_METER_FT
        self.cooling = True               # kitchen rooftop unit + supply / return
        self.lights = True                # 2x4 LED troffers by the lumen method
        self.ceiling_grid = "long"        # 2x4 lay-in grid, 4 ft side along the room's long side | across | none
        self.receptacles = True
        self.add_missing = True           # Update: add what code requires and the room does not have
        self.roof_units = True            # exhaust fan, makeup air unit, rooftop unit
        for k, v in kw.items():
            setattr(self, k, v)
        self._upgrade(kw)

    def _upgrade(self, got):
        """Settings saved by earlier versions: the L of two facing sides and the galley are rectangles with open sides,
        the door stood on the front wall."""
        if self.shape in OLD_SHAPES:
            if not self.sides:
                self.sides = dict(SHAPE_SIDES[self.shape])
            self.shape = "rect"
        if self.shape.startswith("ell") and "end" not in (self.sides or {}) and is_ell(self) and \
                self.side("front") == "open" and self.side(inner_side(self)) == "open":
            self.sides = dict(self.sides, end="open", end2="open")
        if "door_pos" in got and "door_wall" not in got and self.door_pos != "auto" and not is_ell(self) and \
                self.side("front") == "wall":
            self.door_wall = "front"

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
        c._upgrade(d or {})
        return c

    def side(self, wall):
        """What stands on that side of the room: wall | part | open | counter. The hood wall is always a wall."""
        return "wall" if wall == "back" else (self.sides or {}).get(wall, "wall")

    def stands(self, wall):
        """Can equipment stand along that side?"""
        return self.side(wall) in ("wall", "part")


OLD_SHAPES = ("L-left", "L-right", "galley")
# the sides a layout starts with
SHAPE_SIDES = {"rect": {}, "ell-left": {}, "ell-right": {}, "L-left": {"front": "counter", "right": "open"},
               "L-right": {"front": "counter", "left": "open"}, "galley": {"left": "open", "right": "open"}}


# ---------------------------------------------------------------------------
# The L: the rectangle bent. The outer walls are the hood wall and the side wall of the corner; the inner walls close the
# wings toward the notch (the part of the W x D rectangle that is not kitchen), the ends close the wings themselves.
# ---------------------------------------------------------------------------
def is_ell(cfg):
    return cfg.shape in ("ell-left", "ell-right")


def outer_side(cfg):
    return "left" if cfg.shape == "ell-left" else "right"


def inner_side(cfg):
    return "right" if cfg.shape == "ell-left" else "left"


def wings(cfg):
    """(depth of the hood wing, width of the side wing): an item, the aisle, an item (none where the inside is open)."""
    if cfg.wing_back and cfg.wing_side:
        return float(cfg.wing_back), float(cfg.wing_side)
    line = [k for k, n, _w in cfg.line if n and k in C.EQUIP]
    out = max([C.EQUIP[k].d for k in hot_keys(cfg) + line] + [30.0])
    cook = max([C.EQUIP[k].d for k in hot_keys(cfg)] + [30.0])
    b = (cook if cfg.stands("front") else out) + cfg.aisle + (30.0 if cfg.stands("front") else 0.0)
    s = (30.0 if cfg.stands(inner_side(cfg)) else out) + cfg.aisle + (30.0 if cfg.stands(inner_side(cfg)) else 0.0)
    return float(cfg.wing_back or b), float(cfg.wing_side or s)


def notch(cfg, W, D):
    """The part of the W x D rectangle that is not kitchen, or None."""
    if not is_ell(cfg):
        return None
    b, s = wings(cfg)
    if W - s < 12.0 or D - b < 12.0:
        return None
    return (s, b, W, D) if cfg.shape == "ell-left" else (0.0, b, W - s, D)


def walls(cfg, W, D):
    """The walls of the room in order round it."""
    if notch(cfg, W, D) is None:
        return S.WALLS
    b, s = wings(cfg)
    return S.ell_walls(cfg.shape == "ell-left", W, D, b, s)


def wall(cfg, name, W, D):
    """The wall of that name (an L knows where its walls stand)."""
    ws = walls(cfg, W, D)
    for w in ws:
        if w == name:
            return w
    return {"end": inner_side(cfg), "end2": "front"}.get(name, name)      # an L's end, in a room without its notch


def wall_names(cfg):
    return S.WALLS if not is_ell(cfg) else ("back", "left", "right", "front", "end", "end2")


def area(cfg, W, D):
    """Floor area of the kitchen, square inches."""
    n = notch(cfg, W, D)
    return W * D - ((n[2] - n[0]) * (n[3] - n[1]) if n else 0.0)


def outline(cfg, W, D):
    """Corners of the kitchen floor in order, from the (0, 0) corner along the hood wall."""
    n = notch(cfg, W, D)
    if n is None:
        return [(0.0, 0.0), (W, 0.0), (W, D), (0.0, D)]
    if cfg.shape == "ell-left":
        return [(0.0, 0.0), (W, 0.0), (W, n[1]), (n[0], n[1]), (n[0], D), (0.0, D)]
    return [(0.0, 0.0), (W, 0.0), (W, D), (n[2], D), (n[2], n[1]), (0.0, n[1])]


def sewer(cfg, W, D, insts=()):
    """The wall the sewer leaves through (an L: one of the two outside walls). Auto: where the interceptor is, else the hood
    wall, or a side wall when fewer of the floor and mop sinks stand behind each other from there."""
    outer = [w for w in (("back", outer_side(cfg)) if is_ell(cfg) else S.WALLS)]
    ex = flow_exit(cfg)
    n = ex.side if ex is not None else cfg.sewer_wall
    if n not in S.WALLS:
        n = next((i.wall for i in insts if i.key == "grease_int"), None)
        if n is None:
            rec = [i.centre() for i in insts if i.key in ("floor_sink", "mop_sink")]

            def behind(w):
                a = sorted([c[0 if S.horiz(w) else 1] for c in rec])
                return len([1 for x, y in zip(a, a[1:]) if y - x < 14.0])
            n = min([w for w in outer if w == "back" or w in ("left", "right") and cfg.stands(w)], key=behind)
    return wall(cfg, n if n in outer else "back", W, D)


def flow_exit(cfg):
    """flow.Exit of the sewer (the outside wall it leaves through, the turn outside it) when the waste water is set
    to go a way and it is known where the kitchen stands; None otherwise."""
    fw, fr = getattr(cfg, "flow_world", None), getattr(cfg, "sewer_frame", None)
    if fw is None or fr is None:
        return None
    U, V = fr
    walls = {}
    for w in (("back", outer_side(cfg)) if is_ell(cfg) else S.WALLS):
        nu, nv = S.wall_normal(w)                   # into the room
        du, dv = S.wall_dir(w)
        walls[w] = ((-(nu * U[0] + nv * V[0]), -(nu * U[1] + nv * V[1])), (du * U[0] + dv * V[0], du * U[1] + dv * V[1]))
    return FL.exit_wall(fw, walls)


def sewer_turn(cfg):
    """Degrees the building sewer turns once outside the wall (+ toward the wall's +along)."""
    ex = flow_exit(cfg)
    return ex.turn if ex is not None else 0.0


def line_walls(cfg):
    """Names of the walls equipment stands against."""
    return [w for w in ("back", "left", "right", "front") + (("end", "end2") if is_ell(cfg) else ()) if cfg.stands(w)]


def hot_keys(cfg):
    """The appliances on the cook line: without a Type I hood none that needs one."""
    return [k for k in cfg.hot if cfg.hood_on or C.EQUIP[k].hood != "required"]


def has_hood(cfg):
    return any([C.EQUIP[k].hood == "required" for k in hot_keys(cfg)])


def hood_end(cfg):
    """left | center | right; not settled yet: left, the first one tried."""
    return "left" if cfg.hood_pos == "auto" else cfg.hood_pos


def hood_options(cfg):
    """The places on the hood wall to try for it (without a hood: the end the rest starts from)."""
    if cfg.hood_pos != "auto":
        return [cfg.hood_pos]
    return ["left", "right", "center"]


def other_doors(cfg, W, D):
    """The room's doors besides the way in."""
    return [S.Door(wall(cfg, w, W, D), a, leaf, swing, hinge, leaves) for w, a, leaf, leaves, swing, hinge in cfg.doors or ()]


def stands_there(cfg, W, D):
    """The equipment that stands in the room and stays there, as items."""
    out = []
    for r in cfg.standing or ():
        it = make(r["key"], r["wall"], r["along"], W, D, cfg, w=r["w"], d=r["d"], y0=r["y0"], z0=r["z0"], z1=r["z1"],
                  source="model", elem_id=r["id"])
        it.label = r["label"]
        out.append(it)
    return out


def hood_need(cfg):
    """Cook line + 6\" overhang each side."""
    return lineup_width(cfg) + 2.0 * C.HOOD_OVERHANG


def stock_hood(need):
    """Next stock hood length that covers `need` (2 ft steps)."""
    for s in C.HOOD_SIZES:
        if s >= need - TOL:
            return s
    return math.ceil((need - TOL) / 24.0) * 24.0


def hood_len(cfg):
    """The hood length used: the one set, else the next stock size over the cook line. 0 without a hood."""
    if not has_hood(cfg):
        return 0.0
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
    return (r[0], r[2]) if S.horiz(wall) else (r[1], r[3])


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
def make(key, wall_, along, W, D, cfg, **kw):
    return S.Inst(C.EQUIP[key], wall(cfg, wall_, W, D) if cfg.shape != "rect" else wall_, along, W, D, aisle=cfg.aisle, **kw)


def dry(eq):
    """Cooking, prep, refrigeration, storage: what a cleaning sink must not splash on."""
    return eq.mount == C.FLOOR and eq.cat != "plumbing"


def splashes(a, b):
    """Is one of the two a cleaning sink and the other something to keep dry?"""
    return (a.key in C.CLEAN_KEYS and dry(b)) or (b.key in C.CLEAN_KEYS and dry(a))


def grow(r, d):
    return (r[0] - d, r[1] - d, r[2] + d, r[3] + d)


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
        self.walls = walls(cfg, self.W, self.D)
        self.out = notch(cfg, self.W, self.D)          # not kitchen
        self.blocks = [S.Block(*b) for b in cfg.blocks or ()]
        self.others = other_doors(cfg, self.W, self.D)
        self.others_keep = [r for d in self.others for _n, r in d.zones(self.W, self.D, C.AISLE_MIN)]
        self.gap = float(cfg.splash_gap) if cfg.splash_mode == "gap" else 0.0

    # -- what blocks what (cached until something is added) ------------------------------
    def _refresh(self):
        n = len(self.insts)
        if getattr(self, "_n", -1) == n:
            return
        self._n = n
        self._sol = [i for i in self.insts if i.solid] + self.blocks
        keeps = list(self.door_keep) + self.others_keep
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

    def walk(self):
        """Walking distances around what stands on the floor now (walk.Walk), made again when that changes."""
        sol = self.solid_insts()
        key = tuple([id(i) for i in sol])
        got = getattr(self, "_walk", None)
        if got is None or got[0] != key:
            got = (key, room_walk(self.cfg, self.W, self.D, sol))
            self._walk = got
        return got[1]

    def keeps(self):
        self._refresh()
        return self._keeps

    def floor_ok(self, it, hood=None, checked=False):
        """Can `it` (a floor / wall item) stand where it is? checked: spots() has already seen that its body is in the
        room, clear of the solids, the keep-clear zones and (for a no-hood item) the hood, far enough from what it must
        not splash on, and closes no aisle."""
        W, D = self.W, self.D
        b = it.body
        if (not checked and not inside(b, W, D)) or (self.out is not None and overlaps(b, self.out)):
            return False
        sol = self.solid_insts()
        if not checked:
            for o in sol:
                if overlaps(b, o.body):
                    return False
                if self.gap and splashes(it.eq, o.eq) and rect_dist(b, o.body) < self.gap - TOL:
                    return False
            if hits_any(b, self.keeps()):
                return False
            hood = hood or self.hood()
            if hood is not None and it.eq.hood == "no" and overlaps(b, hood.body):
                return False                   # only hood appliances (or hood-ok items) under the hood
        wz = it.zones.get("work")
        if wz is not None:
            if not inside(wz, W, D) or (self.out is not None and overlaps(wz, self.out)):
                return False
            if free_width(wz, it.wall, [o.body for o in sol]) < need_width(it) - TOL:
                return False
        return checked or not self.closes_aisle(b, sol)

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
        a, b = S.span(wall, self.W, self.D)
        lo, hi = max(lo, a), b if hi is None else hi
        out = set([lo + w / 2.0, hi - w / 2.0])
        for r in rects:
            a0, a1 = along_span(wall, r)
            out.add(a1 + w / 2.0)
            out.add(a0 - w / 2.0)
        return sorted(x for x in out if lo + w / 2.0 - TOL <= x <= hi - w / 2.0 + TOL)

    def spots(self, key, wall):
        """Items of that kind at every place along the wall where one can stand, low end first."""
        eq = C.EQUIP[key]
        W, D = self.W, self.D
        side = self.cfg.side(wall)
        if side == "open" or (side == "counter" and key not in COUNTER_KEYS):
            return []
        sol = self.solid_insts()
        blockers = [i.body for i in sol] + self.keeps()
        rects = blockers + [i.zones["work"] for i in sol if "work" in i.zones]
        if self.gap:
            far = [grow(i.body, self.gap) for i in sol if splashes(eq, i.eq)]
            rects = rects + far
            if far and key not in C.CLEAN_KEYS:
                blockers = blockers + [i.body for i in sol if splashes(eq, i.eq)]
        if eq.hood == "no":
            h = self.hood()
            if h is not None:
                blockers.append(h.body)        # only hood appliances (or hood-ok items) under the hood
        wet = [i.body for i in sol if splashes(eq, i.eq)] if self.gap else []
        gap = self.gap - TOL
        out = []
        for a in self.candidates(wall, eq.w, rects):
            b = S.wall_rect(wall, a - eq.w / 2.0, a + eq.w / 2.0, 0.0, eq.d, W, D)
            if not inside(b, W, D) or hits_any(b, blockers):
                continue
            near = False
            for o in wet:
                if rect_dist(b, o) < gap:
                    near = True
                    break
            if near or self.closes_aisle(b, sol):
                continue
            it = make(key, wall, a, W, D, self.cfg)
            if self.floor_ok(it, checked=True):
                out.append(it)
        return out

    def add(self, it, label=None):
        it.label = label
        self.insts.append(it)
        return it

    def place_floor(self, key, walls, label=None, best=None, ok=None):
        """Stand one against the first of the walls that has room: its low end first, or the spot with the least
        best(it). ok(it): which spots will do."""
        for w in walls:
            got = [i for i in self.spots(key, wall(self.cfg, w, self.W, self.D)) if ok is None or ok(i)]
            if got:
                return self.add(min(got, key=best) if best is not None else got[0], label)
        return None

    def backed(self, wall, lo, hi):
        """Is there a wall behind that stretch? (part: only behind the equipment)"""
        side = self.cfg.side(wall)
        if side != "part":
            return side == "wall"
        return any([a - TOL <= lo and hi <= b + TOL for a, b in wall_runs(self.cfg, self.insts, wall, self.W, self.D)])

    def high_ok(self, it, stacked=False):
        """Wall device: free wall (nothing on the wall reaching its height), access zone clear. stacked: two devices one
        above the other are fine (they are already there)."""
        W, D = self.W, self.D
        lo, hi = it.lo, it.hi
        if not self.backed(it.wall, lo, hi):
            return False                         # nothing to mount it on
        a0, a1 = S.span(it.wall, W, D)
        if it.source != "exterior" and (not inside(it.body, W, D) or lo < a0 - TOL or hi > a1 + TOL):
            return False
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
        for d in [self.door] + self.others:
            if d is not None and d.wall == it.wall and it.z0 < 86.0 and d.lo - C.DOOR_JAMB < hi and \
                    lo < d.hi + C.DOOR_JAMB:
                return False
        for b in self.blocks:
            if overlaps(it.body, b.body) and b.z0 < it.z1 and it.z0 < b.z1:
                return False
        az = it.zones.get("access")
        if az is not None:
            if not inside(az, W, D) or (self.out is not None and overlaps(az, self.out)):
                return False
            low = access_low(it)
            for o in self.insts + self.blocks:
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

    def wall_spots(self, w, near=None, walls=None, step=6.0):
        """(wall, along) spots on the given walls, nearest to point `near` first."""
        spots = []
        for wall in walls or self.walls:
            a, hi = S.span(wall, self.W, self.D)
            a += w / 2.0 + 2.0
            while a <= hi - w / 2.0 - 2.0 + TOL:
                spots.append((wall, a))
                a += step
        if near is not None:
            def dist(s):
                p = S.wall_point(s[0], s[1], 0.0, self.W, self.D)
                return (p[0] - near[0]) ** 2 + (p[1] - near[1]) ** 2
            spots.sort(key=dist)
        return spots


def wall_runs(cfg, insts, wall_, W, D):
    """[(lo, hi)] of the wall that is built on that side: all of it, the stretches behind the equipment, or none. Gaps too
    small to walk through are closed."""
    lo, hi = S.span(wall_, W, D)
    side = cfg.side(wall_)
    if side == "wall":
        return [(lo, hi)]
    if side != "part":
        return []
    got = []
    for a, b in sorted([(i.lo, i.hi) for i in insts if i.solid and i.wall == wall_ and i.y0 < 6.0]):
        a, b = (lo if a - lo < C.AISLE_MIN else a), (hi if hi - b < C.AISLE_MIN else b)
        if got and a - got[-1][1] < C.AISLE_MIN:
            got[-1][1] = max(got[-1][1], b)
        else:
            got.append([a, b])
    return [tuple(x) for x in got]


def wall_gaps(cfg, insts, wall_, W, D):
    """[(lo, hi)] of that side with no wall."""
    lo, hi = S.span(wall_, W, D)
    out, x = [], lo
    for a, b in wall_runs(cfg, insts, wall_, W, D) + [(hi, hi)]:
        if a - x > 0.5:
            out.append((x, a))
        x = max(x, b)
    return out


def wall_lines(cfg, insts, W, D, t):
    """[(wall, lo, hi, (u, v), (u, v))]: the centre lines of the walls to build, t thick, long enough to close the
    outside corners."""
    ws = walls(cfg, W, D)
    runs = dict((w + "", wall_runs(cfg, insts, w, W, D)) for w in ws)
    inner = [_bend(ws)] if len(ws) > 4 else []          # the L's inside corner: nothing to close
    out = []
    for w in ws:
        lo, hi = S.span(w, W, D)
        near0, near1 = corner_walls(ws, w)

        def more(other, at):
            """How far past its end: to the outside of the wall that meets it there."""
            if (w + "", other + "") in inner or (other + "", w + "") in inner:
                return 0.0
            p = S.wall_point(w, at, 0.0, W, D)
            q = p[0] if S.horiz(other) else p[1]
            return t if any([r0 - 0.5 <= q <= r1 + 0.5 for r0, r1 in runs[other + ""]]) else 0.0
        for a, b in runs[w + ""]:
            x = a - (more(near0, lo) if a - lo < 0.5 else 0.0)
            y = b + (more(near1, hi) if hi - b < 0.5 else 0.0)
            out.append((w, a, b, S.wall_point(w, x, -t / 2.0, W, D), S.wall_point(w, y, -t / 2.0, W, D)))
    return out


def _bend(ws):
    """The two walls that meet in the L's inside corner."""
    names = [w + "" for w in ws]
    k = names.index("front")
    for j in (k - 1, (k + 1) % len(names)):
        if names[j] in ("left", "right"):
            return "front", names[j]
    return None


def door_width(cfg):
    return float(cfg.door_leaf) * (2 if cfg.door_leaves == 2 else 1)


def door_options(cfg):
    """[(wall, position)] of the way in to try, when they are left to the search."""
    if cfg.door_wall != "auto" and cfg.door_pos != "auto":
        return [(cfg.door_wall, cfg.door_pos)]
    free = [w for w in wall_names(cfg) if cfg.side(w) == "open"] or [w for w in wall_names(cfg) if cfg.side(w) == "counter"]
    far, near = ("left", "right") if hood_end(cfg) == "right" else ("right", "left")
    if cfg.door_wall != "auto":
        side = cfg.door_wall in ("left", "right", "end")
        return [(cfg.door_wall, p) for p in (("center", "right") if side else ("right", "left", "center"))]
    if free:
        if not is_ell(cfg) and "front" in free and len(free) == 1:
            return [("front", p) for p in ("right", "left", "center")]
        return [(w, "center") for w in free if w != "front" or len(free) == 1]
    if is_ell(cfg):
        return [("end", "center"), ("end2", "center")]
    return [(far, "center"), (near, "center"), ("front", far), ("front", near)]


def make_door(cfg, W, D):
    """The way in: a door, or an opening where that side is not a wall."""
    opts = door_options(cfg)
    name, pos = opts[0]
    w_ = wall(cfg, name, W, D)
    lo, hi = S.span(w_, W, D)
    leaf = door_width(cfg)
    off = C.DOOR_JAMB + 2.0 + leaf / 2.0
    hinge = "lo"
    if isinstance(pos, (int, float)):                  # a door that is there
        d = S.Door(w_, pos, leaf, cfg.door_swing, cfg.door_hinge, 2 if cfg.door_leaves == 2 else 1)
        d.opening = cfg.side(name) != "wall"               # the wall goes away where people walk
        return d
    across = not S.horiz(w_) or name == "end2"        # it closes the aisle's end: in line with the aisle
    if across and pos == "center":
        row = max([C.EQUIP[k].d for k in hot_keys(cfg)] + [30.0]) if S.base(w_) in ("left", "right") else 30.0
        if cfg.side(name) not in ("wall", "part"):
            row = max((hi - lo - cfg.aisle) / 2.0, 0.0)
        at0 = lo + row if name != "end2" or cfg.shape == "ell-left" else hi - row - cfg.aisle
        a = at0 + cfg.aisle / 2.0
        at = hood_end(cfg) if cfg.hood_pos != "center" else "left"
        if is_ell(cfg):
            at = {"ell-left": "right", "ell-right": "left"}[cfg.shape] if at != outer_side(cfg) else None
            hinge = "lo" if name == "end" and at else "hi"
        else:
            hinge = "lo" if name == at else "hi"
    elif pos == "center":
        a = (lo + hi) / 2.0
    elif pos == "left":
        a = lo + off
    else:
        a, hinge = hi - off, "hi"
    a = min(max(a, lo + off), max(hi - off, lo + off))
    d = S.Door(w_, a, leaf, cfg.door_swing, hinge, 2 if cfg.door_leaves == 2 else 1)
    d.opening = cfg.side(name) != "wall"               # the wall goes away where people walk
    if d.opening:
        d.swing = "out"
    return d


def hot_lineup(cfg):
    """Appliance keys under the hood, with baffles where a fryer meets an open flame."""
    out = []
    for k in hot_keys(cfg):
        if out and cfg.auto_baffle:
            a, b = C.EQUIP[out[-1]] if out[-1] != "baffle" else None, C.EQUIP[k]
            if a is not None and ((a.fryer and b.open_flame) or (a.open_flame and b.fryer)):
                out.append("baffle")
        out.append(k)
    return out


def lineup_width(cfg):
    return sum(C.EQUIP[k].w for k in hot_lineup(cfg))


def expand_line(cfg):
    """[(key, names of the walls to try, label)] in placing order: prep, cleaning, the rest, hand sinks."""
    hs = 0
    items = []
    there = [r["key"] for r in cfg.standing or ()]
    lw = line_walls(cfg)
    wash = cfg.wash_wall if cfg.wash_wall in lw else None
    for key, count, wall_ in cfg.line:
        if key not in C.EQUIP:
            continue
        for _n in range(int(count)):
            if key in COUNTER_KEYS:
                ws = [w for w in wall_names(cfg) if cfg.side(w) == "counter"] or lw
            elif wall_ and wall_ != "auto":
                ws = [wall_]
            else:
                first = wash if wash and key in C.CLEAN_GROUP else C.DEFAULT_WALL.get(key, "front")
                ws = [first] + [w for w in ("back", "right", "left", "front", "end", "end2") if w != first]
                ws = [w for w in ws if w in lw] or ["back"]
            label = None
            if key == "hand_sink":
                hs += 1
                label = u"Hand sink {0}".format(hs)
            if key in there:
                there.remove(key)                     # that one stands in the room
                continue
            items.append((key, ws, label))

    def rank(it):
        key = it[0]
        if key in C.PREP_KEYS:
            return 0
        if key in C.CLEAN_GROUP:
            return 1 + C.CLEAN_GROUP.index(key)
        return 9 if key == "hand_sink" else 5
    return sorted(items, key=rank)           # stable: list order kept inside a kind


def wash_options(cfg):
    """[(wall, end the mop sink is at)] of the cleaning group to try, when they are left to the search."""
    if cfg.wash_wall != "auto" and cfg.wash_end != "auto":
        return [(cfg.wash_wall, cfg.wash_end)]
    set_ = [w for k, n, w in cfg.line if k in C.CLEAN_GROUP and n and w and w != "auto"]
    lw = line_walls(cfg)
    if set_ or cfg.wash_wall != "auto":
        w = set_[0] if set_ else cfg.wash_wall
        return [(w, e) for e in ("hi", "lo")]
    left = hood_end(cfg) != "right"
    far, end = ("right", "hi") if left else ("left", "lo")
    if is_ell(cfg):
        away = "hi" if cfg.shape == "ell-left" else "lo"
        out = [(outer_side(cfg), "hi"), (inner_side(cfg), "hi"), ("front", away), ("back", away)]
    else:
        out = [("front", end), (far, "hi"), ("back", end), ("left" if left else "right", "hi")]
        if cfg.hood_pos == "center":
            out.append(("front", "lo"))
    return [x for x in out if x[0] in lw] or [(w, "hi") for w in lw]


def _hood_dist(P):
    """Sort key: along the hood wall, the nearest to the hood."""
    h = P.hood()
    if h is None:
        return lambda i: i.lo
    return lambda i: abs(i.along - h.along) if i.wall == h.wall else i.lo


def place_prep(P, cfg, key, walls_, label, strict):
    """The first prep table: opposite the cook line, its centre in front of it, from the hood's end of the room on."""
    h = P.hood()
    if h is None or len(walls_) == 1:
        return P.place_floor(key, walls_, label)
    bent = is_ell(cfg)

    def facing(i):
        if i.wall != "front":
            return False
        return i.lo < h.hi and h.lo < i.hi if bent else h.lo - TOL <= i.along <= h.hi + TOL
    if bent:                                          # the hood may stand in the corner, where nothing is opposite
        lo, hi = S.span(wall(cfg, "front", P.W, P.D), P.W, P.D)
        if min(hi, h.hi) - max(lo, h.lo) < 6.0:
            return P.place_floor(key, walls_, label, _hood_dist(P))
    order = {"left": lambda i: i.lo, "right": lambda i: -i.lo}.get(hood_end(cfg), lambda i: abs(i.along - h.along))
    if "front" in walls_:
        got = P.place_floor(key, ["front"], label, order, facing)
        if got is not None or strict:
            return got
        P.notes.append(u"The prep table is not opposite the cook line: no room there.")
    return P.place_floor(key, walls_, label, _hood_dist(P))


NEAR_RUN = 60.0              # wet fixtures this far apart along the walls, round a corner too, are together


def wall_run(cfg, W, D, a, b):
    """Inches of wall between two items, the short way round the room."""
    pts, ws, total, at = outline(cfg, W, D), walls(cfg, W, D), 0.0, {}
    for i, w in enumerate(ws):
        p, q = pts[i], pts[(i + 1) % len(pts)]
        k = 0 if S.horiz(w) else 1
        at[w + ""] = (total, p[k], 1.0 if q[k] > p[k] else -1.0)
        total += abs(q[k] - p[k])

    def ends(i):
        t, s, sign = at[i.wall + ""]
        return sorted([t + (x - s) * sign for x in (i.lo, i.hi)])
    (a0, a1), (b0, b1) = sorted([ends(a), ends(b)])
    return min(max(b0 - a1, 0.0), max(a0 + total - b1, 0.0))


def together(cfg, W, D, a, b):
    """Wet fixtures near each other: on one wall or round the corner on the next (docs/LAYOUT_STANDARD.md, step 4)."""
    return rect_dist(a.body, b.body) <= 24.0 + TOL or wall_run(cfg, W, D, a, b) <= NEAR_RUN + TOL


def place_wash(P, cfg, rows, strict):
    """The cleaning sinks side by side, the mop sink at the outer end; with no room for that on one wall, round the corner.
    Returns the rows with no place."""
    W, D = P.W, P.D
    name, end = wash_options(cfg)[0]
    mine = [r for r in rows if r[1][0] == name or len(r[1]) > 1]
    rest = [r for r in rows if r not in mine]
    w_ = wall(cfg, name, W, D)

    def group(rs, w_=w_, end=end):
        keys = [r[0] for r in rs]
        ws = [C.EQUIP[k].w for k in keys]
        tot = sum(ws)
        sol = P.solid_insts()
        rects = P.solids() + P.keeps() + [i.zones["work"] for i in sol if "work" in i.zones]
        h = P.hood()
        if h is not None:
            rects.append(h.body)
        if P.gap:
            rects += [grow(i.body, P.gap) for i in sol if dry(i.eq)]
        if not cfg.stands(w_):
            return False
        for a in sorted(P.candidates(w_, tot, rects), reverse=end == "hi"):
            n0 = len(P.insts)
            x = a + tot / 2.0 if end == "hi" else a - tot / 2.0
            for r, w in zip(rs, ws):
                c = x - w / 2.0 if end == "hi" else x + w / 2.0
                it = make(r[0], w_, c, W, D, cfg)
                if not P.floor_ok(it):
                    break
                P.add(it, r[2])
                x += -w if end == "hi" else w
            if len(P.insts) - n0 == len(rs):
                return True
            del P.insts[n0:]
            P._n = -1
        return False

    if not mine:
        left = []
    elif group(mine):
        left = []
    else:                                      # round the corner: the mop sink, or more of them
        left = [r for r in mine if r[0] == "mop_sink"]
        if len(left) == len(mine) or not group([r for r in mine if r not in left]):
            left = [] if round_corner(P, cfg, mine, w_, end, group) else mine
    out = []
    for r in left + rest:
        near = [i for i in P.insts if i.key in C.CLEAN_GROUP]
        if not near:
            got = P.place_floor(r[0], r[1], r[2])
        else:
            by = [i for i in near if i.key == "three_comp"] or near
            cand = [i for w in r[1] for i in P.spots(r[0], wall(cfg, w, W, D))]
            far = lambda i: min([rect_dist(i.body, o.body) for o in by])
            if strict and len(r[1]) > 1:
                cand = [i for i in cand if [o for o in near if together(cfg, W, D, i, o)]]
            got = P.add(min(cand, key=far), r[2]) if cand else None
            if got is not None and len(r[1]) > 1 and not [o for o in near if together(cfg, W, D, got, o)]:
                P.notes.append(u"{0}: apart from the other cleaning sinks, no room beside them.".format(got.eq.Label.split(
                    u",")[0].split(u" (")[0]))
        if got is None:
            out.append(r)
    return out


def round_corner(P, cfg, rows, w_, end, group):
    """The cleaning sinks in their order, the corner somewhere between them: the outer ones on the next wall."""
    if [r for r in rows if len(r[1]) == 1]:
        return False                           # held to a wall
    ws = P.walls
    at = [w + "" for w in ws].index(w_ + "")
    for nxt in (ws[(at + 1) % len(ws)], ws[at - 1]):
        lo, hi = S.span(w_, P.W, P.D)
        c = [S.wall_point(w_, x, 0.0, P.W, P.D) for x in (lo, hi)]
        a, b = [S.wall_point(nxt, x, 0.0, P.W, P.D) for x in S.span(nxt, P.W, P.D)]
        e0 = "lo" if min(rect_dist(c[0] * 2, a * 2), rect_dist(c[0] * 2, b * 2)) < 0.5 else "hi"       # its end at that corner
        k = 0 if e0 == "lo" else 1
        e1 = "lo" if rect_dist(c[k] * 2, a * 2) < 0.5 else "hi"
        for n in range(len(rows) - 1, 0, -1):
            n0 = len(P.insts)
            if group(rows[n:], w_, e0) and group(rows[:n][::-1], nxt, e1):
                got = P.insts[n0:]
                m = len(rows) - n
                if together(cfg, P.W, P.D, got[0], got[m]):
                    return True
            del P.insts[n0:]
            P._n = -1
    return False


def place_hand(P, cfg, walls_, label, strict):
    """A hand sink by the way in, or by the prep table; a second one where it helps the stations farthest from one."""
    W, D = P.W, P.D
    door = _door_pt(P)
    prep = [i.front_point(W, D) for i in P.insts if i.key in C.PREP_KEYS]
    sts = [i for i in P.insts if i.solid and i.eq.station]
    hot = [i for i in sts if i.key in C.HOT_KEYS]
    have = [i for i in P.insts if i.key == "hand_sink"]
    lim = cfg.handsink_dist
    cand = [i for w in walls_ if cfg.stands(w) for i in P.spots("hand_sink", wall(cfg, w, W, D))]

    def reach(i, p):
        q = i.front_point(W, D)
        return abs(q[0] - p[0]) + abs(q[1] - p[1])

    def cost(i):
        far = [min([hand_reach(P, s, h) for h in have + [i]]) for s in sts]
        out = sum([1 for x in far if x > lim + TOL])
        if have:
            return out, sum(far)
        d = reach(i, door)
        p = min([reach(i, q) for q in prep] or [d])
        cook = min([hand_reach(P, s, i) for s in hot] or [0.0])     # and the shortest walk from the cook line
        return out, 0 if min(d, p) <= C.ENTRY_REACH else 1, d + cook
    if strict and not have and len(walls_) > 1:
        cand = [i for i in cand if cost(i)[1] == 0]
    return P.add(min(cand, key=cost), label) if cand else None


def place_line(P, cfg, full):
    """Steps 3 to 6: everything that is not on the cook line. Stops at the first that has no place unless `full`."""
    def miss(key, label):
        P.failures.append((key, u"No wall space for {0}".format(label or C.EQUIP[key].Label)))
    stop = full in (False, "try")
    rows = expand_line(cfg)
    wash = [r for r in rows if r[0] in C.CLEAN_GROUP]
    done, prep = False, None
    for r in rows:
        key, ws, label = r
        if r in wash:
            if done:
                continue
            done = True
            for q in place_wash(P, cfg, wash, not full):
                miss(q[0], q[2])
        elif key in C.PREP_KEYS and prep is None:
            prep = place_prep(P, cfg, key, ws, label, not full)
            if prep is None:
                miss(key, label)
        elif key in C.PREP_KEYS:
            if P.place_floor(key, ws, label, lambda i: rect_dist(i.body, prep.body)) is None:
                miss(key, label)
        elif key == "hand_sink":
            if place_hand(P, cfg, ws, label, not full) is None:
                miss(key, label)
        elif P.place_floor(key, ws, label, _hood_dist(P)) is None:
            miss(key, label)
        if P.failures and stop:
            return


def place_cook_there(P, cfg):
    """The hood and the cook line where some equipment stands already. A hood that is there stays and the line goes under
    it; appliances that are there stay, the others go beside them, and a new hood covers them all."""
    W, D = P.W, P.D
    P.insts += stands_there(cfg, W, D)
    P._n = -1
    hood = P.hood()
    hot = [i for i in P.insts if i.key in C.HOT_KEYS]
    left = list(hot_keys(cfg))
    for i in hot:
        if i.key in left:
            left.remove(i.key)

    def miss(k):
        P.failures.append((k, u"No room for {0} {1}".format(
            C.EQUIP[k].Label, u"under the hood that stands there" if hood is not None else u"beside the cook line")))
    if not has_hood(cfg) and hood is None:
        for k in left:
            if P.place_floor(k, ["back"] + [w for w in line_walls(cfg) if w != "back"]) is None:
                miss(k)
        return
    need = hood_len(cfg)
    if hood is None and not hot:                          # nothing of the cook line is there: as in an empty room
        a = {"left": need / 2.0, "center": W / 2.0, "right": W - need / 2.0}[hood_end(cfg)]
        hood = P.add(make("hood", "back", a, W, D, cfg, w=need))
        if need > W + TOL:
            P.failures.append(("hood", u"The {0} hood is longer than the room is wide".format(C.fmt_ft_in(need))))
            return
        if hits_any(hood.body, [b.body for b in P.blocks if b.z1 > hood.z0]):
            P.failures.append(("hood", u"The hood would be in what stands there"))
    P._n = -1
    if not hot:
        keys = hot_lineup(cfg)
        x = hood.along - sum(C.EQUIP[k].w for k in keys) / 2.0
        if x < hood.lo - TOL:
            P.failures.append(("hood", u"The cook line is longer than the {0} hood that stands there".format(
                C.fmt_ft_in(hood.w))))
        for k in keys:
            it = make(k, hood.wall, x + C.EQUIP[k].w / 2.0, W, D, cfg)
            x += it.w
            if k != "baffle" and not P.floor_ok(it, hood):
                miss(k)
            P.insts.append(it)
        return
    mid = sum(i.along for i in hot) / len(hot)
    for k in left:
        ok = (lambda i: True) if hood is None else (lambda i: i.lo >= hood.lo - TOL and i.hi <= hood.hi + TOL)
        if P.place_floor(k, [hot[0].wall], None, lambda i: abs(i.along - mid), ok) is None:
            miss(k)
    if hood is None:
        on = [i for i in P.insts if i.eq.hood == "required" and i.wall == hot[0].wall]
        lo, hi = S.span(hot[0].wall, W, D)
        a, b = max(min(i.lo for i in on) - C.HOOD_OVERHANG, lo), min(max(i.hi for i in on) + C.HOOD_OVERHANG, hi)
        w = max(float(cfg.hood_len or 0.0), stock_hood(b - a))
        if w > hi - lo:
            w = min(x for x in (b - a, hi - lo) if x > 0)
        P.add(make("hood", hot[0].wall, min(max((a + b) / 2.0, lo + w / 2.0), hi - w / 2.0), W, D, cfg, w=w))


def is_arranged(cfg):
    if not cfg.arrange:
        return False
    from commkitchen import arrange as AR
    return AR.active(cfg)


def pack(cfg, W, D, full=True):
    """Place everything in a W x D room. Returns a Scene (scene.failures lists what did not fit).
    full=False (size search): door, hood line and floor items only - the rest never decides the size. "floor": the same,
    not stopping at the first that has no place. "try": False, but as the whole plan does it, with the cleaning sinks apart
    where nothing else works.
    A room too tight for the 12\" between cleaning and the rest gets splash guards instead."""
    sc = _pack(cfg, W, D, full)
    if full and sc.failures and cfg.splash_mode == "gap" and cfg.splash_gap and not is_arranged(cfg):
        c = Config.from_dict(cfg.to_dict())
        c.splash_mode = "guard"
        s2 = _pack(c, W, D, full)
        if len(s2.failures) < len(sc.failures):
            s2.cfg = cfg
            s2.notes.append(u"Too tight for {0:g}\" between the cleaning sinks and the equipment: splash guards instead.".format(
                cfg.splash_gap))
            return s2
    return sc


def _pack(cfg, W, D, full=True):
    P = Packer(cfg, W, D)
    P.full = full                              # the size search measures hand sink reach along the aisles only
    W, D = float(W), float(D)

    # 1. door
    P.door = make_door(cfg, W, D)
    P.door_keep = [r for _n, r in P.door.zones(W, D, C.AISLE_MIN)]

    # 2. hood + hot line
    L = hood_len(cfg)
    mine = is_arranged(cfg)
    if mine:                                   # 2 and 3: where the user put them
        from commkitchen import arrange as AR
        AR.place(P, cfg)
    elif cfg.standing:
        place_cook_there(P, cfg)
    elif not has_hood(cfg):
        pass
    elif L > W + TOL:
        P.failures.append(("hood", u"The {0} hood is longer than the room is wide".format(C.fmt_ft_in(L))))
    else:
        ha = {"left": L / 2.0, "center": W / 2.0, "right": W - L / 2.0}[hood_end(cfg)]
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

    # 3. - 6. (the size search only needs to know whether all fit: stop at the first that does not)
    stop = full in (False, "try")
    if not mine and (not stop or not P.failures):
        for k in ([] if has_hood(cfg) or cfg.standing else hot_keys(cfg)):      # no hood: what is left of the cook line
            if P.place_floor(k, ["back"] + [w for w in line_walls(cfg) if w != "back"]) is None:
                P.failures.append((k, u"No wall space for {0}".format(C.EQUIP[k].Label)))
        place_line(P, cfg, full)

        if not stop or not P.failures:
            fill_counters(P, cfg, W, D, full)

        if not stop or not P.failures:
            if not cover_stations(P, cfg, W, D, move=False) and not full:
                P.failures.append(("hand_sink", u"A food station is more than {0} from a hand sink".format(
                    C.fmt_ft_in(cfg.handsink_dist))))

    if mine and full:                          # your arrangement: a hand sink more where a station is out of reach
        cover_stations(P, cfg, W, D, move=False)

    if full is not True:
        sc = S.Scene(cfg, W, D, P.door, P.insts)
        sc.failures = P.failures
        return sc

    add_companions(P, cfg, W, D)
    sc = S.Scene(cfg, W, D, P.door, P.insts)
    sc.failures = P.failures
    sc.notes = P.notes
    return sc


def room_walk(cfg, W, D, solids):
    """walk.Walk of the room: its floor (an L: the outline), what stands on it in the way."""
    from commkitchen import walk as WK
    poly = outline(cfg, W, D) if is_ell(cfg) else None
    return WK.Walk(W, D, [i.body for i in solids], poly, reach=cfg.handsink_dist + 24.0)


def hand_reach(P, st, h):
    """Walking distance worker to hand sink, as the rule measures it: along the aisles, round the equipment."""
    p, q = st.front_point(P.W, P.D), h.front_point(P.W, P.D)
    man = abs(p[0] - q[0]) + abs(p[1] - q[1])
    if man > P.cfg.handsink_dist + TOL or not getattr(P, "full", True):   # too far already / sizing the room
        return man
    box = (min(p[0], q[0]), min(p[1], q[1]), max(p[0], q[0]), max(p[1], q[1]))
    if not hits_any(box, P.solids(), -TOL):            # nothing between: straight along the aisles
        return man
    return P.walk().dist(p, q)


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
            for wall in P.walls:
                if not cfg.stands(wall):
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
    for wall in P.walls:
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

    if cfg.dry_shelf and not has("dry_shelf"):
        add_dry_shelf(P, cfg, W, D)
    # in floor / water heater, 5. wall devices: each companion beside what it serves (assemblies)
    if cfg.water_heater and not has("water_heater"):
        add_water_heater(P, cfg, W, D)
    if cfg.floor_sinks:
        add_floor_sinks(P, cfg, W, D)
    if cfg.grease_int and not has("grease_int"):
        place_ggi(P, cfg, W, D)
    if cfg.grease_int and getattr(cfg, "insp_chamber", True) and not has("insp_chamber"):
        place_chamber(P, cfg, W, D)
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

    # ceiling: makeup air diffusers, heat detector, cooling and lights
    if cfg.heat_det or cfg.cooling or cfg.lights or (cfg.mua and cfg.mua_mode == "ceiling"):
        ceiling_layout(P, cfg, W, D, hood)
    if cfg.receptacles:
        place_receptacles(P, cfg, W, D)
    if hood is not None:
        size_hood(P.insts, cfg, hood)
    if cfg.roof_units:
        roof_layout(P, cfg, W, D, hood)

    # splash guards
    guard_check(P.insts, cfg, W, D)


# ---------------------------------------------------------------------------
# Companions: each placed beside what it serves. pack() calls them in order; Kitchen Check calls them on a
# Packer holding what is really in the room to suggest a spot for a missing one.
# ---------------------------------------------------------------------------
def _door_pt(P):
    if P.door is None:
        return (P.W / 2.0, P.D)
    return S.wall_point(P.door.wall, P.door.along, 0.0, P.W, P.D)


def add_dry_shelf(P, cfg, W, D):
    """Utensil drying on the wall above each 3-compartment sink: no floor space."""
    for t in [i for i in P.insts if i.key == "three_comp"]:
        if t.y0 < 1.0 and P.backed(t.wall, t.lo, t.hi):
            it = make("dry_shelf", t.wall, t.along, W, D, cfg)
            it.of = t
            P.insts.append(it)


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
    for fs in sinks:                             # counted again: what each takes now
        fs.outlets = []
    for it in [i for i in P.insts if i.eq.indirect]:
        for f in place_receptors(it, sinks, W, D, cfg):
            sinks.append(f)
            P.insts.append(f)
            added.append(f)
    if drain and cfg.floor_drain and not any(i.key == "floor_sink" and i.role == "floor drain" for i in P.insts):
        if hood is not None:
            hot = [i for i in P.insts if i.wall == hood.wall and i.eq.hood == "required"]
            dd = max([i.d for i in hot] or [30.0])
            fd = make("floor_sink", hood.wall, hood.along, W, D, cfg, y0=dd + 6.0, role="floor drain")
        else:                                    # no cook line: in the aisle, off the hood wall's equipment
            fd = make("floor_sink", "back", W / 2.0, W, D, cfg, y0=36.0, role="floor drain")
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


def place_receptors(it, sinks, W, D, cfg):
    """Floor sinks for the indirect outlets of `it` (drainage.groups: enough for its lines, its DFU and the reach of
    its outlets), each under the bowls it takes, at the front edge; an existing sink is used where it is within
    reach and has room for the lines and the DFU. Returns the new ones (the sinks' serves are updated)."""
    new = []
    dfu = DR.eq_dfu(it)
    du, dv = S.wall_dir(it.wall)
    reach = DR.FS_REACH if len(DR.outlet_offsets(it.eq, it.w)) > 1 else C.INDIRECT_MAX   # bowls: each over its own
    for g in DR.groups(it.eq, it.w):
        a = it.along + sum(g) / len(g)
        dp = S.wall_point(it.wall, a, it.y0 + it.d, W, D)
        got = None
        for fs in sinks:
            lines, load = _fs_load(fs)
            far = max([math.hypot(fs.centre()[0] - (dp[0] + du * (o - sum(g) / len(g))),
                                  fs.centre()[1] - (dp[1] + dv * (o - sum(g) / len(g)))) for o in g])
            if far <= reach + 1e-6 and lines + len(g) <= DR.FS_LINES and                     load + dfu * len(g) <= DR.fs_dfu_max() + 1e-9:
                got = fs
                break
        if got is None:
            got = make("floor_sink", it.wall, a, W, D, cfg, y0=it.y0 + it.d - 6.0, role="indirect waste")
            sinks = sinks + [got]
            new.append(got)
        if it.key not in got.serves:
            got.serves.append(it.key)
        got.outlets = getattr(got, "outlets", []) + [(it.key, len(g), dfu * len(g))]
    return new


def _fs_load(fs):
    """(lines, dfu) a floor sink takes already."""
    got = getattr(fs, "outlets", None)
    if got is None:
        return 0, 0.0
    return sum(r[1] for r in got), sum(r[2] for r in got)


def add_suppression(P, cfg, W, D):
    """Wet-chemical cabinet on a wall within 6 ft of the hood (else on the hood end)."""
    hood = P.hood()
    if hood is None:
        return None
    w = hood.wall
    side = [(x, S.span(x, W, D)[0] + 10.0) for x in P.walls if x != w]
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
    if d is not None and not d.opening:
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


def corner_walls(ws, w):
    """The walls at the low and the high end of w."""
    n, k = len(ws), list(ws).index(w)
    a, b = ws[(k - 1) % n], ws[(k + 1) % n]            # they go round from the back wall along +u
    return (a, b) if S.base(w) in ("back", "right") else (b, a)


def add_ss_panels(P, cfg, W, D):
    """Stainless wall finish behind the hood, 18\" past each end; at a corner it returns along the side wall
    (hood depth + 18\")."""
    hood = P.hood()
    wall_, L = hood.wall, S.wall_len(hood.wall, W, D)
    x = C.HOOD_FINISH_EXT
    lo, hi = max(hood.lo - x, 0.0), min(hood.hi + x, L)
    out = [make("ss_panel", wall_, (lo + hi) / 2.0, W, D, cfg, w=hi - lo)]
    near0, near1 = corner_walls(P.walls, wall_)
    run = hood.d + x
    for side, gap in ((near0, hood.lo), (near1, L - hood.hi)):
        if gap >= x - TOL or cfg.side(side) != "wall":
            continue
        Ls = S.wall_len(side, W, D)
        r = min(run, Ls)
        d = P.door
        at0 = S.base(wall_) in ("back", "left")  # the side wall's start is the hood wall's corner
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
    if d.opening:                             # the way out is an open side: any wall in range, then over a counter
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
    a0, a1 = S.span(d.wall, W, D)
    outs = sorted([d.hi + 12.0 + 6.0 * k for k in range(60)] + [d.lo - 12.0 - 6.0 * k for k in range(60)],
                  key=lambda a: abs(a - d.along))
    outs = [a for a in outs if a0 + 3.0 <= a <= a1 - 3.0]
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
    if P.door is None:
        return None
    if P.door.opening:                        # the way in is an open side: outside a built wall, at that end
        for wall, a in [x for x in spots if cfg.side(x[0]) == "wall"]:
            it = make("k_ext", wall, a, W, D, cfg, source="exterior")
            if near(it):
                P.notes.append(u"Class K extinguisher on the outside of the {0} wall, by the open side you leave "
                               u"through: no free wall inside.".format(wall))
                P.insts.append(it)
                return it
        return None
    d = P.door
    it = make("k_ext", d.wall, d.lo - 12.0 if d.lo - 12.0 > S.span(d.wall, W, D)[0] + 6.0 else d.hi + 24.0, W, D, cfg, source="exterior")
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
    g = R.gi_calc(cfg, P.insts, W, D)
    if not g["rows"]:
        return None
    wall = sewer(cfg, W, D, P.insts)
    gw, gl, _gh = g["dims"]
    rec = [i for i in P.insts if i.key in ("floor_sink", "mop_sink")]
    al = [along_span(wall, i.body) for i in rec]
    a = sum((x0 + x1) / 2.0 for x0, x1 in al) / len(al)
    Lw = S.wall_len(wall, W, D)
    d = P.door
    if d is not None and wall == d.wall and d.lo - gw / 2.0 - 24.0 < a < d.hi + gw / 2.0 + 24.0:
        a = d.lo - gw / 2.0 - 24.0 if d.lo - gw / 2.0 - 24.0 > gw / 2.0 else d.hi + gw / 2.0 + 24.0
    a = min(max(a, gw / 2.0), max(Lw - gw / 2.0, gw / 2.0))
    it = make("grease_int", wall, a, W, D, cfg, w=gw, d=gl)
    it.family = C.ggi_family(g["gal"])
    it.label = u"Grease interceptor {0:,} gal (outside)".format(g["gal"])
    it.gal, it.dfu = g["gal"], g["dfu"]
    P.insts.append(it)
    return it


def place_chamber(P, cfg, W, D):
    """Inspection / sampling chamber IC_GAP past the interceptor's outlet face, in line with it (turned with it when
    the interceptor was turned in the model), so the sample is the interceptor's own discharge."""
    gi = next((i for i in P.insts if i.key == "grease_int"), None)
    if gi is None:
        return None
    it = make("insp_chamber", gi.wall, gi.along, W, D, cfg)
    at, face = getattr(gi, "origin", None), getattr(gi, "face", None)
    if at is not None and face is not None:
        go = gi.d + C.IC_GAP
        set_buried(it, (at[0] + face[0] * go, at[1] + face[1] * go), face)
    else:
        it.gap = S.buried_gap(gi) + gi.d + C.IC_GAP
        it.relocate(gi.wall, gi.along, W, D, cfg.aisle)
    it.label = u"Inspection / sampling chamber (outside)"
    P.insts.append(it)
    return it


def set_buried(it, at, face):
    """A buried item at `at` (its near face's middle), its local -Y toward `face`: as it stands in the model."""
    it.origin, it.face = (float(at[0]), float(at[1])), (float(face[0]), float(face[1]))
    base = (it.origin[0], it.origin[1], 0.0, it.face[0], it.face[1])
    pts = [S.local_to_room(base, x, y, 0.0) for x in (-it.w / 2.0, it.w / 2.0) for y in (0.0, -it.d)]
    it.body = (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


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


GRID_LONG, GRID_SHORT = 48.0, 24.0


GRID_STEP, GRID_BORDER = 6.0, 6.0             # where the grid may be moved to; the narrowest border tile


class Grid(object):
    """The 2x4 lay-in ceiling grid. Revit lays it out with a grid line on the middle of the ceiling's extent and its 4 ft
    side along the longest edge; the tool runs it along or across that and moves it (pu, pv from the middle, 6" steps).
    us / vs: the grid lines across u / across v; mu / mv: tile size along u / v."""

    def __init__(self, cfg, W, D, pu=0.0, pv=0.0):
        self.W, self.D = float(W), float(D)
        self.revit_u = W >= D                         # Revit runs the 4 ft side along the longest edge
        self.long_u = self.revit_u if cfg.ceiling_grid != "across" else not self.revit_u
        self.mu, self.mv = (GRID_LONG, GRID_SHORT) if self.long_u else (GRID_SHORT, GRID_LONG)
        self.pu, self.us = pu % self.mu, self._lines(self.W, self.mu, pu)
        self.pv, self.vs = pv % self.mv, self._lines(self.D, self.mv, pv)
        self.out = notch(cfg, W, D)

    @staticmethod
    def _lines(n, m, p):
        k = int(math.floor((n / 2.0 + p) / m))
        first = n / 2.0 + p - k * m
        out = []
        x = first
        while x < n - TOL:
            if x > TOL:
                out.append(x)
            x += m
        return out

    def border(self):
        """The narrowest border tile, across u and across v."""
        bu = min(self.us[0], self.W - self.us[-1]) if self.us else self.W
        bv = min(self.vs[0], self.D - self.vs[-1]) if self.vs else self.D
        return bu, bv

    def tiles(self):
        """Whole tiles inside the kitchen, (u0, v0, u1, v1)."""
        out = []
        for a, b in zip(self.us, self.us[1:]):
            for c, d in zip(self.vs, self.vs[1:]):
                r = (a, c, b, d)
                if self.out is None or not overlaps(r, self.out):
                    out.append(r)
        return out

    def squares(self):
        """24x24 halves of the whole tiles (where diffusers and grilles go)."""
        out = []
        for r in self.tiles():
            if self.long_u:
                m = (r[0] + r[2]) / 2.0
                out += [(r[0], r[1], m, r[3]), (m, r[1], r[2], r[3])]
            else:
                m = (r[1] + r[3]) / 2.0
                out += [(r[0], r[1], r[2], m), (r[0], m, r[2], r[3])]
        return out

    def on(self, body):
        """Is the item in a tile or a square of the grid?"""
        for r in self.tiles() + self.squares():
            if all([abs(a - b) < 1.0 for a, b in zip(r, body)]):
                return True
        return False

    def segments(self):
        """The grid lines, clipped to the kitchen, for drawing: [((u, v), (u, v))]."""
        out = []
        for x in self.us:
            for a, b in self._clip(x, True):
                out.append(((x, a), (x, b)))
        for y in self.vs:
            for a, b in self._clip(y, False):
                out.append(((a, y), (b, y)))
        return out

    def _clip(self, x, across_u):
        n = self.D if across_u else self.W
        o = self.out
        if o is None or not (o[0] < x < o[2] if across_u else o[1] < x < o[3]):
            return [(0.0, n)]
        lo, hi = (o[1], o[3]) if across_u else (o[0], o[2])
        return [s for s in ((0.0, lo), (hi, n)) if s[1] - s[0] > TOL]


_GRIDS = {}
GRID_KEYS = ("light", "sup_diff", "ret_grille", "mua")      # what goes in the tiles of the grid


def _hood_zone(hood):
    return None if hood is None else (hood.body[0] - 6.0, hood.body[1], hood.body[2] + 6.0, hood.body[3] + 6.0)


def grid_choices(cfg, W, D, hood=None, insts=()):
    """The grid positions to try, best first: every item already in the ceiling in a tile, border tiles 6" or wider, as
    many whole tiles clear of the hood as the lights and diffusers need, then the widest border tiles."""
    if getattr(cfg, "ceiling_grid", "long") == "none":
        return []
    hb = _hood_zone(hood)
    have = [i.body for i in insts if i.key in GRID_KEYS]
    key = (cfg.ceiling_grid, cfg.shape, repr(notch(cfg, W, D)), round(W, 2), round(D, 2),
           hb and tuple([round(x, 1) for x in hb]), tuple([tuple([round(x, 1) for x in b]) for b in have]),
           cfg.lights, cfg.cooling, cfg.mua, cfg.mua_mode)
    got = _GRIDS.get(key)
    if got is None:
        from commkitchen import rules as R
        need = (R.light_calc(cfg, W, D)["n"] if cfg.lights else 0) + (3 if cfg.cooling else 0) + \
            (2 if cfg.mua and cfg.mua_mode == "ceiling" else 0) + 1
        g0 = Grid(cfg, W, D)
        ranked = []
        for i in range(int(g0.mu / GRID_STEP)):
            for j in range(int(g0.mv / GRID_STEP)):
                g = Grid(cfg, W, D, i * GRID_STEP, j * GRID_STEP)
                b = min(g.border())
                free = len([t for t in g.tiles() if hb is None or not overlaps(t, hb)])
                on = len([x for x in have if g.on(x)]) if have else 0
                ranked.append(((on, b >= GRID_BORDER - TOL, min(free, need), b, free, -i - j), g.pu, g.pv))
        ranked.sort(reverse=True)
        got = [(pu, pv) for _s, pu, pv in ranked]
        if len(_GRIDS) > 2000:
            _GRIDS.clear()
        _GRIDS[key] = got
    return [Grid(cfg, W, D, pu, pv) for pu, pv in got]


def ceiling_grid(cfg, W, D, hood=None, insts=()):
    """The kitchen's lay-in grid, or None (a hard ceiling). With the items of a kitchen: the grid they are in."""
    have = [i for i in insts if i.key in GRID_KEYS]
    if have and getattr(cfg, "ceiling_grid", "long") != "none":
        k = (cfg.ceiling_grid, round(W, 2), round(D, 2), repr(notch(cfg, W, D)),
             tuple([tuple([round(x, 1) for x in i.body]) for i in have]))
        got = _GRIDS.get(k)
        if got is not None:
            return Grid(cfg, W, D, got[0], got[1])
    gs = grid_choices(cfg, W, D, hood, insts)
    if not gs:
        return None
    return gs[0]


def remember_grid(cfg, W, D, insts, g):
    """The grid the ceiling was laid out on, for whoever asks with these items."""
    have = [i for i in insts if i.key in GRID_KEYS]
    if g is not None and have:
        k = (cfg.ceiling_grid, round(W, 2), round(D, 2), repr(notch(cfg, W, D)),
             tuple([tuple([round(x, 1) for x in i.body]) for i in have]))
        _GRIDS[k] = (g.pu, g.pv)


def _cells(rects, w, d, blocked, apart=(), gap=0.0):
    """Centres of the rects that hold a w x d item clear of the blocked ones (it may touch them) and `gap` clear of the
    `apart` ones."""
    got = []
    for r in rects:
        cu, cv = (r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0
        b = (cu - w / 2.0, cv - d / 2.0, cu + w / 2.0, cv + d / 2.0)
        g = (b[0] - gap, b[1] - gap, b[2] + gap, b[3] + gap)
        if not hits_any(b, blocked, 0.5) and not hits_any(g, apart, 0.5):
            got.append((cu, cv))
    return got


def ceiling_layout(P, cfg, W, D, hood):
    """Ceiling, in order of need: heat detector, 2x4 LED troffers (50 fc, FDA 6-303.11), cooling supply diffusers,
    return grille - clear of the hood, the makeup air diffusers and each other (adjacent ceiling tiles allowed). With a
    lay-in grid they go in its tiles: the few best grid positions are tried and the one where most fit is kept."""
    from commkitchen import rules as R
    blocked = [i.body for i in P.insts if i.eq.mount == C.CEILING] + [b.body for b in P.blocks if b.z1 >= cfg.ceiling_h - 1.0]
    out = notch(cfg, W, D)
    if out is not None:
        blocked.append(out)                    # the store's ceiling
    if hood is not None:
        h = hood.body
        blocked.append((h[0] - 6.0, h[1], h[2] + 6.0, h[3] + 6.0))
    terms = [i.body for i in P.insts if i.key in ("sup_diff", "ret_grille", "mua")]
    grids = grid_choices(cfg, W, D, hood, P.insts) or [None]
    cur = [grids[0]]

    def add(key, uv, label=None):
        e, grid = C.EQUIP[key], cur[0]
        if grid is not None and e.w != e.d and not grid.long_u:      # a 2x4 turned to the grid
            it = S.Inst(e, "left", uv[1], W, D, aisle=cfg.aisle, y0=uv[0] - e.d / 2.0)
        else:
            it = make(key, "back", uv[0], W, D, cfg, y0=uv[1] - e.d / 2.0)
        it.label = label
        P.insts.append(it)
        blocked.append(it.body)
        if key in ("sup_diff", "ret_grille", "mua"):
            terms.append(it.body)
        return it

    have = lambda k: any(i.key == k for i in P.insts)
    lc = R.light_calc(cfg, W, D)
    cool = R.cooling_calc(cfg, P.insts, W, D, None if have("light") or not cfg.lights else lc["n"])
    lit, cooled = not cfg.lights or have("light"), not cfg.cooling or have("sup_diff") or have("ret_grille")
    heat = cfg.heat_det and not have("heat_det")
    ceil_mua = cfg.mua and cfg.mua_mode == "ceiling" and hood is not None and not have("mua")

    def makeup():
        got, n = mua_spots(cfg, W, D, hood, cur[0], blocked)
        for uv in got:
            add("mua", uv)
        return n - len(got)

    def detector():
        grid = cur[0]
        sp = _free_spots(W, D, 6.0, 6.0, blocked, gap=0.5) if grid is None else \
            _cells(grid.squares(), 6.0, 6.0, blocked)
        hc = (hood.along, hood.d + 24.0) if hood is not None else (W / 2.0, D / 2.0)
        if sp:
            add("heat_det", min(sp, key=lambda c: (c[0] - hc[0]) ** 2 + (c[1] - hc[1]) ** 2))
        return 0 if sp else 1

    def lights():
        grid = cur[0]
        sp = _free_spots(W, D, 48.0, 24.0, blocked, margin=6.0, gap=0.5) if grid is None else \
            _cells(grid.tiles(), grid.mu, grid.mv, blocked)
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
        return lc["n"] - len(best)

    def cooling():
        # the return grilles first (any free tile away from the hood), then the supplies spread over the rest
        grid = cur[0]
        squares = lambda: _free_spots(W, D, 24.0, 24.0, blocked, margin=3.0, gap=0.5) if grid is None else \
            _cells(grid.squares(), 24.0, 24.0, blocked, terms, 6.0)     # not beside another: ducts come down there
        sp = squares()
        short = cool["returns"]
        if sp:
            hc = ((hood.body[0] + hood.body[2]) / 2.0, 0.0) if hood is not None else (0.0, 0.0)
            ret = sorted(sp, key=lambda c: -((c[0] - hc[0]) ** 2 + (c[1] - hc[1]) ** 2))
            got = _spread(ret, cool["returns"], ret[0], 48.0)
            for uv in got:
                add("ret_grille", uv)
            short -= len(got)
            if len(got) < cool["returns"]:
                P.notes.append(u"Cooling: {0} of {1} return grilles fit.".format(len(got), cool["returns"]))
        far = [hood.body] if hood is not None else []
        n = cool["supplies"]
        sd = []
        for apart_hood in (C.MUA_MIN_FROM_HOOD, 48.0, 24.0, -12.0):     # keep supply air off the hood when it fits
            sp = [c for c in squares()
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
        return short + n - len(sd)

    steps = ([] if lit else [lights]) + ([] if cooled else [cooling])
    first = ([makeup] if ceil_mua else []) + ([detector] if heat else [])
    ni, nn, nb, nt, tries = len(P.insts), len(P.notes), len(blocked), len(terms), []
    for gi, g in enumerate(grids):
        cur[0] = g
        for order in (steps, steps[::-1]):     # the lights first; the diffusers first when they do not all fit then
            short = sum([fn() for fn in first + order])
            tries.append((short, len(tries), P.insts[ni:], P.notes[nn:], g))
            del P.insts[ni:], P.notes[nn:], blocked[nb:], terms[nt:]
            if not short or len(steps) < 2:
                break
        if not tries[-1][0]:
            break                              # all of them in
    best = min(tries, key=lambda t: t[:2])
    P.insts += best[2]
    P.notes += best[3]
    remember_grid(cfg, W, D, P.insts, best[4])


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
                a = u if S.horiz(it.wall) else v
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
        if cfg.counter_outlets and it.key in ("worktable48", "prep_table48") and P.backed(it.wall, it.lo, it.hi):
            z0 = max(it.z1 + 3.0, 43.0)
            r = make("recept", it.wall, it.along, W, D, cfg, z0=z0, z1=z0 + 4.5, role="counter")
            r.label = u"GFCI outlet over the {0}".format(it.name)
            r.of = it
            P.insts.append(r)


def exhaust_design(insts, cfg, hood):
    """rules.hood_calc_len for this hood: its length and the heaviest duty under it (units, duct, families)."""
    from commkitchen import rules as R
    under = [i for i in insts if i.solid and overlaps(i.body, hood.body) and i.eq.hood != "no"]
    return R.hood_calc_len(cfg, hood.w, R.duty_of(under))


def ours(hood):
    """True for a hood this tool sizes: the generated ODI hood (any of its sizes), not a family you prepared."""
    fam = hood.family or u""
    return getattr(hood, "sizable", True) and (fam == C.HOOD_FAMILY or C.parse_exhaust_family(fam) is not None)


def size_hood(insts, cfg, hood):
    """The generated hood with a collar per exhaust unit and its grease duct's size (a hood you prepared stays)."""
    dz = exhaust_design(insts, cfg, hood)
    if ours(hood):
        hood.family = dz["hood_family"]
    return dz


def collars(hood):
    """[(offset from the hood's middle, neck)] of its exhaust collars, from its family's name (one 20\" collar in the
    middle for a hood you prepared)."""
    got = C.parse_exhaust_family(hood.family)
    if got is None or got[0] != "hood":
        from commkitchen import famspecs as FS
        return [(0.0, FS.EXH_NECK)]
    return [(off, got[2]) for off in C.collar_offsets(got[1], got[3])]


def fan_spot(hood, off):
    """Where the fan over a collar stands: (along the hood wall, 12\" off it)."""
    return hood.along + off


def add_fans(P, cfg, W, D, hood, wall="back", skip=()):
    """An upblast fan over each hood collar, 12\" off the wall (one per exhaust unit, rules.hood_calc_len); none over
    the collars at `skip` (offsets that already have one)."""
    e = C.EQUIP["exh_fan"]
    out = []
    for off, neck in collars(hood):
        if any(abs(off - s) < 1.5 for s in skip):
            continue
        f = make("exh_fan", wall, fan_spot(hood, off), W, D, cfg, y0=12.0 - e.d / 2.0)
        if e.family == C.FAN_FAMILY:
            f.family = C.fan_family(neck)
        P.insts.append(f)
        out.append(f)
    return out


def roof_layout(P, cfg, W, D, hood):
    """Upblast exhaust fans over the hood collars; makeup air unit and kitchen rooftop unit 10 ft+ from them,
    as close as possible to what they serve (preferably over the kitchen)."""
    fans = [i for i in P.insts if i.key == "exh_fan"]
    have = lambda k: any(i.key == k for i in P.insts)
    if hood is not None and not fans:
        fans = add_fans(P, cfg, W, D, hood)
    fan_bodies = [f.body for f in fans]
    units = list(fan_bodies) + [i.body for i in P.insts if i.key in ("mua_unit", "rtu")]

    def put(key, target):
        e = C.EQUIP[key]
        got = []
        v = -96.0
        while v <= D + 96.0 + TOL:
            u = -96.0
            while u <= W + 96.0 + TOL:
                r = (u - e.w / 2.0, v - e.d / 2.0, u + e.w / 2.0, v + e.d / 2.0)
                ok = all(rect_dist(r, fb) >= C.INTAKE_SEP - TOL for fb in fan_bodies)
                if ok:
                    for b in units:
                        if not any(b is fb for fb in fan_bodies) and rect_dist(r, b) < 36.0:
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
        far = set()
        for _c, u, v in got[1:]:                    # the nearest 8, then the nearest past each side and corner
            at = (u < 0.0, u > W, v < 0.0, v > D)
            if (len(alts) < 8 or at not in far) and all([math.hypot(u - a, v - b) >= 24.0 for a, b in alts + [best]]):
                alts.append((u, v))
                if len(alts) > 8:
                    far.add(at)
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


def wash_needs(it, insts, gap):
    """Sides of a cleaning sink where cooking, prep or refrigeration is closer than the gap."""
    need = []
    for o in insts:
        if not o.solid or not dry(o.eq) or rect_dist(it.body, o.body) >= gap - TOL:
            continue
        oc, hc = o.centre(), it.centre()
        du, dv = S.wall_dir(it.wall)
        side = "hi" if (oc[0] - hc[0]) * du + (oc[1] - hc[1]) * dv > 0 else "lo"
        if side not in need:
            need.append(side)
    return need


def guard_check(insts, cfg, W, D):
    for it in [i for i in insts if i.key in C.CLEAN_KEYS]:
        it.guard_need = wash_needs(it, insts, cfg.splash_gap)
        if cfg.auto_guard and it.source == "plan":
            it.guards = list(it.guard_need)
    for hs in [i for i in insts if i.key == "hand_sink"]:
        hs.guard_need = splash_needs(hs, insts, cfg.splash_trigger)
        if cfg.auto_guard and hs.source == "plan":
            hs.guards = list(hs.guard_need)


def mua_cfm(cfg, scene_or_insts):
    from commkitchen import rules as R
    return R.hood_calc(cfg, scene_or_insts)["mua_cfm"]


def mua_spots(cfg, W, D, hood, grid=None, blocked=()):
    """Ceiling diffuser centres: as close to the hood as allowed (6 ft+ from it), 6 ft apart (4 ft when that
    does not fit them all), inside the room."""
    from commkitchen import rules as R
    calc = R.hood_calc_len(cfg, hood.w)
    n = max(1, int(math.ceil(calc["mua_cfm"] / C.MUA_DIFFUSER_CFM - 1e-9)))
    cands = []
    gone = notch(cfg, W, D)
    spots = []
    if grid is not None:
        spots = [((r[0] + r[2]) / 2.0, (r[1] + r[3]) / 2.0) for r in grid.squares()]
    else:
        v = 12.0
        while v <= D - 12.0 + TOL:
            u = 12.0
            while u <= W - 12.0 + TOL:
                spots.append((u, v))
                u += 6.0
            v += 6.0
    for u, v in spots:
        r = (u - 12.0, v - 12.0, u + 12.0, v + 12.0)
        d = rect_dist(r, hood.body)
        if d >= C.MUA_MIN_FROM_HOOD - TOL and not (gone and overlaps(r, gone)) and not hits_any(r, blocked, 0.5):
            cands.append((d, abs(u - hood.along), u, v))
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
                    return out, n
    return out, n


# ---------------------------------------------------------------------------
# Size optimiser
# ---------------------------------------------------------------------------
def fits(sc):
    return not sc.failures


SHALLOW_SPAN, SHALLOW_STEP = 72, 12            # in: depths tried above the shallowest when the deepest does not fit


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
    if not ok(hi) and not stats.get("shallow"):
        return None
    if not ok(hi):
        # deeper is not always easier: across a wide aisle a hand sink can be out of reach (20 ft) where a shallower
        # room still fits. Try a few depths from the shallow end before giving this width up.
        near = [D for D in range(lo, min(hi, lo + SHALLOW_SPAN) + 1, SHALLOW_STEP) if D < hi]
        hi = next((D for D in near if ok(D)), None)
        if hi is None:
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


def optimize(cfg, max_w=480.0, max_d=420.0, cap=None, shallow=False):
    """Smallest W x D that fits (fixed cfg.W / cfg.D honoured; sides within cfg.max_ratio); cap: only one with less than
    that many square inches. shallow: where the deepest room of a width does not fit, try shallower ones too (a long
    galley: across a deep room the hand sinks are out of reach). Returns (W, D, evals) or None and evals."""
    stats = {"n": 0, "shallow": shallow}
    hot_d = max([C.EQUIP[k].d for k in hot_keys(cfg)] or [30.0])
    d_lo = float(cfg.D) if cfg.D else hot_d + cfg.aisle
    d_hi = float(cfg.D) if cfg.D else max_d
    w_lo = max(hood_len(cfg), 96.0)
    ell = is_ell(cfg)
    wb, ws_ = wings(cfg)
    if ell:
        w_lo = max(w_lo, math.ceil((ws_ + C.ELL_LEG) / 6.0) * 6.0)
    ws = [float(cfg.W)] if cfg.W else [w_lo + 6.0 * i for i in range(int((max_w - w_lo) / 6.0) + 1)]
    ratio = float(cfg.max_ratio or 99.0)
    box = {"best": None if cap is None else (cap - 1.0, 0.0, 0.0), "hint": None}

    def consider(W):
        best = box["best"]
        lo, cap = d_lo, d_hi
        if ell:
            lo = max(lo, wb + C.ELL_LEG) if not cfg.D else lo
        if not cfg.D:
            lo, cap = max(lo, W / ratio), min(cap, W * ratio)
        if best is not None:
            cap = min(cap, (wb + (best[0] - wb * W) / ws_) if ell else best[0] / W)
        if cap < lo:
            return
        D = _min_d(cfg, W, lo, cap, stats, box["hint"])
        if D is None:
            return
        box["hint"] = D
        a = area(cfg, W, D)
        if best is None or a < best[0] - 1e-6 or (abs(a - best[0]) < 1e-6 and abs(W - D) < abs(best[1] - best[2])):
            box["best"] = (a, W, D)

    for W in ws:
        best = box["best"]
        if best is not None and area(cfg, W, max(d_lo, W / ratio if not cfg.D else d_lo)) >= best[0]:
            break
        consider(W)
    best = box["best"]
    if best is not None and best[1] and not cfg.W:
        W0 = best[1]
        for dw in (-4, -2, 2, 4):
            if W0 + dw >= w_lo:
                box["hint"] = box["best"][2]
                consider(float(W0 + dw))
    best = box["best"]
    return (best[1], best[2]) if best is not None and best[1] else None, stats["n"]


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


def choose(cfg, door, wash):
    """cfg with the way in and the cleaning group's place settled."""
    c = Config.from_dict(cfg.to_dict())
    c.door_wall, c.door_pos = door
    c.wash_wall, c.wash_end = wash
    return c


BY_HOOD = 1.05           # the way in at the hood: only when the room is this much smaller (the standard's one tolerance)


def by_hood(cfg, W, D):
    """Is the way in at the hood? Then the pull station on the way out cannot be 10 ft from the hood."""
    L = hood_len(cfg)
    if not L:
        return False
    a = {"left": L / 2.0, "center": W / 2.0, "right": W - L / 2.0}[hood_end(cfg)]
    d = make_door(cfg, W, D)
    return pt_rect_dist(S.wall_point(d.wall, d.along, 0.0, W, D), (a - L / 2.0, 0.0, a + L / 2.0, C.HOOD_DEPTH)) < C.PULL_MIN / 2.0


_PLANS = {}                                    # settings -> what the search chose (the window asks again and again)
PLANS_MAX = 96


def _plan_key(cfg):
    sizes = tuple(sorted((k, e.w, e.d, e.h, e.dfu) for k, e in C.EQUIP.items()))   # prepared families change the sizes
    return json.dumps(cfg.to_dict(), sort_keys=True, default=repr), sizes


def plan(cfg):
    """Layout for the config: the smallest room, or packed in the fixed W x D. Where the way in and the cleaning group go
    is searched too, unless set. The Scene's cfg has what was chosen. A search is done once per settings: asked
    again, only the chosen room is packed (a new Scene each time)."""
    if is_arranged(cfg):                       # the room it was arranged in: nothing to search
        from commkitchen import arrange as AR
        c = AR.settled(cfg)
        c.W, c.D = AR.size(cfg)
        sc = pack(c, c.W, c.D)
        return sc, {"ok": fits(sc), "evals": 1, "why": {}, "door_pos": c.door_pos}
    key = _plan_key(cfg)
    got = _PLANS.get(key)
    if got is not None:
        d, W, D, info = got
        return pack(Config.from_dict(json.loads(d)), W, D), dict(info)
    sc, info = _search(cfg)
    if len(_PLANS) >= PLANS_MAX:
        _PLANS.clear()
    _PLANS[key] = (json.dumps(sc.cfg.to_dict()), sc.W, sc.D, dict(info))
    return sc, info


def at_hood(cfg, pos):
    c = Config.from_dict(cfg.to_dict())
    c.hood_pos = pos
    return c


def ways(cfg):
    """cfg with every hood end, way in and place of the cleaning group that is left open."""
    return [choose(h, d, w) for h in [at_hood(cfg, p) for p in hood_options(cfg)]
            for d in door_options(h) for w in wash_options(h)]


def as_guards(c):
    g = Config.from_dict(c.to_dict())
    g.splash_mode = "guard"
    return g


def first_fit(cfg, tries=None, got=None):
    """The first way everything fits in the room given (cfg.W, cfg.D), or None; the 12\" by the cleaning sinks first, then
    with splash guards. The floor items decide: this is the quick answer. got: filled with (items with no place yet, number
    in tries) of each."""
    from commkitchen.roomfit import _many, cores
    tries = tries or ways(cfg)
    stop = getattr(cfg, "_stop", None)
    gap = cfg.splash_mode == "gap" and cfg.splash_gap
    modes = [(False, False)] + ([(True, False)] if gap else []) + [(bool(gap), "try")]
    seq = [(m, n, c) for m in range(len(modes)) for n, c in enumerate(tries)]     # each way in each mode, in that order

    def lay(job):
        guard, how = modes[job[0]]
        return _pack(as_guards(job[2]) if guard else job[2], cfg.W, cfg.D, how)
    later = None
    at, step = 0, cores()                      # laid out on the cores a few at a time, then twice as many each time; taken in order
    while at < len(seq):
        if stop is not None and stop():
            return None
        chunk = seq[at:at + step]
        for (m, n, c), s in zip(chunk, _many(lay, chunk)):
            if got is not None:
                got.append((-len(s.insts), n))
            if fits(s):
                if not by_hood(c, cfg.W, cfg.D):
                    return c
                later = later or c             # the way in is at the hood: only when no other fits
            if n == len(tries) - 1 and later is not None:
                return later                   # the last way of this mode: the one at the hood
        at, step = at + len(chunk), (step * 2 if step > 1 else 1)    # one by one where there is one core (CPython)
    return None


def _search(cfg):
    if cfg.W and cfg.D:
        tries, far = ways(cfg), []
        best = first_fit(cfg, tries, far)
        if best is not None:
            sc = pack(best, cfg.W, cfg.D)
            if fits(sc):
                return sc, {"ok": True, "evals": len(tries), "why": {}, "door_pos": best.door_pos}
        near = []                              # nothing fits: the one that places the most, of those that got farthest
        for _n, k in sorted(far):
            if k not in near and len(near) < 8:
                near.append(k)
        from commkitchen.roomfit import _many
        got = [(len(s.failures), k) for s, k in zip(_many(lambda k: _pack(as_guards(tries[k]), cfg.W, cfg.D, "floor"), near), near)]
        sc = pack(tries[min(got)[1]], cfg.W, cfg.D)
        return sc, {"ok": fits(sc), "evals": 2 * len(got), "why": {}, "door_pos": sc.cfg.door_pos}
    if cfg.hood_pos == "auto":                            # either end, then the middle when it is smaller
        from commkitchen import rules as R

        def rank(g):
            return (not g[1]["ok"], R.broken(g[0]), area(g[0].cfg, g[0].W, g[0].D) *
                    (BY_HOOD if by_hood(g[0].cfg, g[0].W, g[0].D) else 1.0))
        got = [(rank(g), n, g) for n, g in enumerate([plan(at_hood(cfg, p)) for p in ("left", "right")])]
        best = min(got)
        mid = _smallest(at_hood(cfg, "center"), best[0][2] if best[0][:2] == (False, 0) else None)
        if mid is not None:
            best = min(best, (rank(mid), 2, mid))
        return best[2]
    return _smallest(at_hood(cfg, hood_end(cfg)))


def _smallest(cfg, cap=None):
    """The smallest room (the dimension that is set held). cap: None when it would be no smaller than that, square inches."""
    tries = [choose(cfg, d, w) for d in door_options(cfg) for w in wash_options(cfg)]
    n = 0
    best = None if cap is None else (cap, None, None)
    for shallow in (False, True):              # the shallow rooms only when nothing else fits
        for c in tries:
            got, k = optimize(c, cap=best[0] if best else None, shallow=shallow)
            n += k
            if got is not None:
                a = area(c, *got) * (BY_HOOD if by_hood(c, *got) else 1.0)
                if best is None or a < best[0] - 1e-6:
                    best = (a, c, got)
        if best is not None:
            break
    if best is not None and best[1] is None:
        return None
    if best is None:
        sc = pack(tries[0], float(cfg.W or 480.0), float(cfg.D or 420.0))
        return sc, {"ok": False, "evals": n, "why": {}}
    _a, c, (W, D) = best
    sc = pack(c, W, D)
    return sc, {"ok": True, "evals": n, "why": binding(c, sc.W, sc.D), "door_pos": c.door_pos}
