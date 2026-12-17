# -*- coding: utf-8 -*-
"""The placement steps of the Create tab, as choices that change a layout.Config. Pure Python.

The order is the order things are decided in a kitchen: is there a Type I hood and what stands under it, prep, cleaning,
hand sinks, cold storage, the aisle, the way in, the walls that go away, and last whether the rectangle bends to an L.
Then fire protection, power, plumbing and gas, finishes. Every later step is laid out around the earlier ones."""

from commkitchen import catalog as C
from commkitchen import layout as L

CUSTOM = "custom"
PREP = ("prep_table48", "worktable48")
WASH = ("three_comp", "prep_sink", "dump_sink")
COLD = ("reachin_ref1", "reachin_ref2", "reachin_frz1", "reachin_frz2")
FIRE = ("suppression", "pull_station", "k_ext", "fuel_shutoff", "horn_strobe", "heat_det")


def qty(cfg, key):
    return sum(n for k, n, _w in cfg.line if k == key)


def wall_of(cfg, key):
    for k, _n, w in cfg.line:
        if k == key:
            return w
    return "auto"


def set_qty(cfg, key, n, wall=None):
    """Change one line item, keeping the order the line is placed in."""
    w = wall or wall_of(cfg, key)
    got = dict((k, (m, x)) for k, m, x in cfg.line)
    got[key] = (int(n), w)
    order = [k for k, _n, _w in C.DEFAULT_LINE] + [k for k in C.LINE_KEYS]
    seen, out = set(), []
    for k in order:
        if k in seen or k not in got or got[k][0] <= 0:
            continue
        seen.add(k)
        out.append((k, got[k][0], got[k][1]))
    cfg.line = out


COOK_ORDER = ("fry_dump", "fryer", "griddle24", "griddle36", "pizza_conv", "hotplate12", "charbroil24", "range36")


def cook_order(hot):
    """The cook line with the griddles between the fryers and the open flames (NFPA 96: 16\" or a baffle)."""
    return sorted(hot, key=lambda k: COOK_ORDER.index(k) if k in COOK_ORDER else 99)


def set_hot(cfg, key, n):
    """That many of an appliance under the hood. A line the user put in another order keeps it."""
    have = cfg.hot.count(key)
    mine = list(cfg.hot) != cook_order(cfg.hot)
    hot = list(cfg.hot)
    for _x in range(int(n), have):
        del hot[len(hot) - 1 - hot[::-1].index(key)]
    for _x in range(have, int(n)):
        hot.insert(len(hot) - hot[::-1].index(key) if key in hot else len(hot), key)
    cfg.hot = hot if mine and L.is_arranged(cfg) else cook_order(hot)


def swap(cfg, old, new, at=None, nth=0):
    """Another kind of equipment in the place of one that is there. at: (key, wall, along) of that one in an arranged
    kitchen; nth: which of its kind on the cook line."""
    if old == new:
        return
    wall = "auto"
    if old in C.HOT_KEYS and new in C.HOT_KEYS:
        n = [i for i, k in enumerate(cfg.hot) if k == old]
        cfg.hot = list(cfg.hot)
        cfg.hot[n[min(nth, len(n) - 1)]] = new
        if not L.is_arranged(cfg):
            cfg.hot = cook_order(cfg.hot)
        return
    if old in C.HOT_KEYS:
        set_hot(cfg, old, cfg.hot.count(old) - 1)
    else:
        wall = wall_of(cfg, old)
        set_qty(cfg, old, qty(cfg, old) - 1)
    if new in C.HOT_KEYS:
        set_hot(cfg, new, cfg.hot.count(new) + 1)
        return
    set_qty(cfg, new, qty(cfg, new) + 1, None if qty(cfg, new) else wall)
    rows = [r for r in (cfg.arrange or {}).get("items", []) if r[0] == old]
    if rows:                                   # it stands where the other one stood
        r = min(rows, key=lambda r: (r[1] != at[1], abs(r[2] - at[2]))) if at and at[0] == old else rows[-1]
        it = [new, r[1], r[2], None, wall_of(cfg, new), r[5]]
        cfg.arrange = dict(cfg.arrange, items=[it if x is r else x for x in cfg.arrange["items"]])


def as_built(cfg, insts):
    """A copy of cfg whose cook line and equipment are what stands in the room."""
    c = L.Config.from_dict(cfg.to_dict())
    n = {}
    for i in insts:
        n[i.key] = n.get(i.key, 0) + 1
    c.arrange = None
    c.doors, c.blocks, c.standing = [], [], []          # of the room: read again
    c.hood_on = cfg.hood_on or any([i.eq.hood == "required" for i in insts])
    c.hot = [i.key for i in sorted(insts, key=lambda i: i.along) if i.key in C.HOT_KEYS]
    c.line = []
    for k, _m, w in cfg.line:
        if n.get(k):
            c.line.append((k, n[k], w))
    for k in C.LINE_KEYS:
        if n.get(k) and k not in [x[0] for x in c.line]:
            c.line.append((k, n[k], "auto"))
    return c


def _line(keys, counts):
    def put(cfg):
        for k in keys:
            set_qty(cfg, k, counts.get(k, 0))

    def on(cfg):
        return all([qty(cfg, k) == counts.get(k, 0) for k in keys])
    return put, on


def _hot(keys):
    def put(cfg):
        cfg.hot, cfg.hood_on = list(keys), True

    def on(cfg):
        return cfg.hood_on and sorted(cfg.hot) == sorted(keys)
    return put, on


def _attrs(**kw):
    def put(cfg):
        for k, v in kw.items():
            setattr(cfg, k, v)

    def on(cfg):
        return all([getattr(cfg, k) == v for k, v in kw.items()])
    return put, on


PLUGGABLE = [k for k in C.HOT_KEYS + C.LINE_KEYS if C.EQUIP[k].kw and C.EQUIP[k].kw <= C.PLUG_MAX_KW]


def _wired(keys):
    def put(cfg):
        cfg.hardwired = list(keys)

    def on(cfg):
        return sorted(cfg.hardwired or []) == sorted(keys)
    return put, on


def _walls(fn):
    """fn(cfg) -> the sides that are not walls."""
    def put(cfg):
        cfg.sides = fn(cfg)

    def on(cfg):
        return dict((w, cfg.side(w)) for w in L.wall_names(cfg) if cfg.side(w) != "wall") == fn(cfg)
    return put, on


def _ends(cfg):
    return ("end", "end2") if L.is_ell(cfg) else ("left", "right")


def _inner(cfg):
    return ("front", L.inner_side(cfg)) if L.is_ell(cfg) else ("front",)


def _bent(shape):
    return lambda cfg: set_shape(cfg, shape), lambda cfg: cfg.shape == shape


class Choice(object):
    def __init__(self, key, label, fns):
        self.key, self.label = key, label
        self.put, self.on = fns


class Step(object):
    def __init__(self, key, title, cat, tip, choices):
        self.key, self.title, self.cat, self.tip, self.choices = key, title, cat, tip, choices

    def current(self, cfg):
        for c in self.choices:
            if c.on(cfg):
                return c.key
        return CUSTOM

    def put(self, cfg, key):
        for c in self.choices:
            if c.key == key:
                c.put(cfg)
                return True
        return False

    def pairs(self):
        return [(c.key, c.label) for c in self.choices] + [(CUSTOM, u"(as set on the left)")]


STEPS = [
    Step("cook", u"Hood and cook line", "cook", u"The equipment under the hood. Its length plus 6\" each side picks the next "
         u"stock hood.", [
             Choice("std", u"2 fryers, griddle, range", _hot(["fryer", "fryer", "griddle36", "range36"])),
             Choice("fry", u"2 fryers, 36\" griddle", _hot(["fryer", "fryer", "griddle36"])),
             Choice("small", u"1 fryer, 24\" griddle", _hot(["fryer", "griddle24"])),
             Choice("grill", u"2 fryers, griddle, broil", _hot(["fryer", "fryer", "griddle36", "charbroil24"])),
             Choice("big", u"3 fryers, griddle, 2 rng", _hot(["fryer"] * 3 + ["griddle36", "range36", "range36"])),
             Choice("none", u"No Type I hood", _attrs(hood_on=False))]),
    Step("prep", u"Prep tables", "prep", u"Work surface, opposite the cooking equipment first.", [
        Choice("1", u"1 refrigerated prep", _line(PREP, {"prep_table48": 1})),
        Choice("1w", u"1 refrig. + 1 table", _line(PREP, {"prep_table48": 1, "worktable48": 1})),
        Choice("2", u"2 refrigerated prep", _line(PREP, {"prep_table48": 2})),
        Choice("w", u"1 work table", _line(PREP, {"worktable48": 1})),
        Choice("0", u"None", _line(PREP, {}))]),
    Step("wash", u"Cleaning", "wash", u"One group at one end of the kitchen: the 3-compartment sink with its drying shelf, the "
         u"dump sink, the mop sink at the outer end.", [
             Choice("std", u"3-comp, dump sink", _line(WASH, {"three_comp": 1, "dump_sink": 1})),
             Choice("prep", u"3-comp, dump, prep", _line(WASH, {"three_comp": 1, "dump_sink": 1, "prep_sink": 1})),
             Choice("only", u"3-comp sink", _line(WASH, {"three_comp": 1}))]),
    Step("hand", u"Hand sinks", "hand", u"The first near the way in or the prep table. One is added when a cooking, prep or wash "
         u"station is more than the code distance away (FDA 5-203.11).", [
             Choice("1", u"1 hand sink", _line(("hand_sink",), {"hand_sink": 1})),
             Choice("2", u"2 hand sinks", _line(("hand_sink",), {"hand_sink": 2})),
             Choice("3", u"3 hand sinks", _line(("hand_sink",), {"hand_sink": 3}))]),
    Step("cold", u"Refrigerator, freezer", "cold", u"At least one of each.", [
        Choice("11", u"1-door each", _line(COLD, {"reachin_ref1": 1, "reachin_frz1": 1})),
        Choice("21", u"2-door, 1-door frz", _line(COLD, {"reachin_ref2": 1, "reachin_frz1": 1})),
        Choice("22", u"2-door each", _line(COLD, {"reachin_ref2": 1, "reachin_frz2": 1})),
        Choice("33", u"Two 1-door each", _line(COLD, {"reachin_ref1": 2, "reachin_frz1": 2}))]),
    Step("aisle", u"Access clearance", "room", u"Clear aisle in front of the equipment.", [
        Choice("42", u"42\" work aisle", _attrs(aisle=42.0)),
        Choice("36", u"36\" minimum", _attrs(aisle=36.0)),
        Choice("48", u"48\" opposed lines", _attrs(aisle=48.0))]),
    Step("door", u"The way in", "door", u"A 36\" leaf that swings both ways, on the side that gives the smallest room.", [
        Choice("auto", u"Auto, 36\" both ways", _attrs(door_wall="auto", door_pos="auto", door_leaves=1)),
        Choice("pair", u"Auto, a pair of doors", _attrs(door_wall="auto", door_pos="auto", door_leaves=2)),
        Choice("front", u"Opposite the hood", _attrs(door_wall="front", door_pos="auto", door_leaves=1)),
        Choice("left", u"Left side", _attrs(door_wall="left", door_pos="auto", door_leaves=1)),
        Choice("right", u"Right side", _attrs(door_wall="right", door_pos="auto", door_leaves=1))]),
    Step("walls", u"Walls", "walls", u"All sides have walls to begin with. The hood wall stays. The others can go away, or stand "
         u"only behind the equipment.", [
             Choice("all", u"All sides", _walls(lambda c: {})),
             Choice("part", u"Behind equipment only", _walls(lambda c: dict((w, "part") for w in L.wall_names(c) if w != "back"))),
             Choice("counter", u"Counter in front", _walls(lambda c: {"front": "counter"})),
             Choice("front", u"Open in front", _walls(lambda c: dict((w, "open") for w in _inner(c)))),
             Choice("ends", u"Open at the ends", _walls(lambda c: dict((w, "open") for w in _ends(c))))]),
    Step("bend", u"Bend", "bend", u"The same kitchen bent to an L, with equipment on both sides of both wings. The outer walls are "
         u"longer by the width of the corner.", [
             Choice("rect", u"Straight", _bent("rect")),
             Choice("ell-left", u"L, corner at the left", _bent("ell-left")),
             Choice("ell-right", u"L, corner at the right", _bent("ell-right"))]),
    Step("fire", u"Fire protection", "fire", u"Hood suppression and its size, pull station, fuel shutoff, Class K "
         u"extinguisher, horn / strobe, heat detector.", [
             Choice("all", u"Suppression and alarm", _attrs(**dict((k, True) for k in FIRE))),
             Choice("sup", u"Suppression only", _attrs(suppression=True, pull_station=True, k_ext=True,
                                                             fuel_shutoff=True, horn_strobe=False, heat_det=False)),
             Choice("none", u"By others", _attrs(**dict((k, False) for k in FIRE)))]),
    Step("power", u"Power", "power", u"Outlets on the wall behind each item with its own circuit, or a dedicated circuit "
         u"wired direct through a disconnect.", [
             Choice("plug", u"Plugged in", _wired([])),
             Choice("hard", u"All wired direct", _wired(PLUGGABLE))]),
    Step("gas", u"Gas, water, drains", "gas", u"Where the gas main runs from the meter. Each gas unit has its own regulator "
         u"and shutoff. Water and drains follow the sinks.", [
             Choice("ceiling", u"Gas above the ceiling", _attrs(gas_route="ceiling")),
             Choice("floor", u"Gas under the floor", _attrs(gas_route="floor"))]),
    Step("fin", u"Finishes", "fin", u"Stainless wall behind the hood, 18\" past each end; 6x6 red quarry tile floor.", [
        Choice("all", u"Stainless + quarry tile", _attrs(ss_finish=True, tile_floor=True)),
        Choice("ss", u"Stainless only", _attrs(ss_finish=True, tile_floor=False)),
        Choice("none", u"By others", _attrs(ss_finish=False, tile_floor=False))]),
]


WALL_NAME = {"back": u"hood wall", "left": u"left side", "right": u"right side", "front": u"front", "end": u"hood wing end",
             "end2": u"side wing end"}


def hints(sc, checks=None):
    """{step key: one line about what the layout made of it}."""
    from commkitchen import elec as E
    from commkitchen import mep as M
    from commkitchen import rules as R
    cfg = sc.cfg
    out = {}
    h = sc.hood
    if h is None:
        out["cook"] = u"Nothing that needs a hood"
    else:
        out["cook"] = u"{0} line, {1} hood".format(C.fmt_ft_in(L.lineup_width(cfg)), C.fmt_ft_in(h.w))
    z = R.supp_calc(sc)
    if z and cfg.suppression:
        out["fire"] = u"{0}, {1} flow points".format(z["text"], z["flow"])

    def walls(keys):
        w = []
        for i in sc.insts:
            if i.key in keys and i.wall not in w:
                w.append(i.wall)
        return u" + ".join([WALL_NAME[x + ""] for x in w]) if w else u"none placed"
    out["prep"], out["wash"], out["cold"] = walls(PREP), walls(WASH), walls(COLD)
    hs = sc.of("hand_sink")
    sts = [i for i in sc.insts if i.solid and i.eq.station]
    d = sc.door
    if d is not None:
        out["door"] = u"{0}, {1:g}\" {2}".format(WALL_NAME[d.wall + ""], d.leaf, u"opening" if d.opening else
                                                u"pair" if d.leaves == 2 else u"door")
    out["bend"] = u"{0:.0f} sf".format(sc.area_sf())
    far = None
    if hs and sts:                                      # walked round the equipment, as the rule measures it
        wk = L.room_walk(sc.cfg, sc.W, sc.D, sc.solids())
        far = max([min([wk.dist(s.front_point(sc.W, sc.D), h.front_point(sc.W, sc.D)) for h in hs]) for s in sts])
    out["hand"] = u"{0} placed".format(len(hs)) + (u", {0:.0f} ft farthest".format(far / 12.0) if far else u"")
    ss = sc.of("ss_panel")
    if ss:
        out["fin"] = u"{0} of stainless".format(C.fmt_ft_in(sum(i.w for i in ss)))
    if checks is not None:
        cs = getattr(sc, "circuits", None) or E.circuits(sc)
        pl = E.panel_load(cfg, cs)
        out["power"] = u"{0} circuits, {1} A panel".format(len(cs), pl["main"])
        g = M.get(sc).data.get("gas")
        if g:
            out["gas"] = u"{0:g}\" main, {1:,.0f} cfh".format(g["main"], g["cfh"])
    return out


SHAPES = [("rect", u"Straight (rectangle)"), ("ell-left", u"L, corner at the left"), ("ell-right", u"L, corner at the right")]
SHAPE_SHORT = {"rect": u"Straight", "ell-left": u"L left", "ell-right": u"L right"}
HOOD_POS = [("auto", u"Auto (where it fits best)"), ("left", u"Left corner"), ("center", u"Centred"), ("right", u"Right corner")]


def tidy(cfg):
    """Nothing set to a wall this shape does not have."""
    names = L.wall_names(cfg)
    if cfg.door_wall not in names and cfg.door_wall != "auto":
        cfg.door_wall = cfg.door_pos = "auto"
    if cfg.wash_wall not in names:
        cfg.wash_wall = cfg.wash_end = "auto"
    cfg.line = [(k, n, w if w in names else "auto") for k, n, w in cfg.line]
    cfg.sides = dict((w, v) for w, v in (cfg.sides or {}).items() if w in names and w != "back" and v != "wall")


def set_shape(cfg, shape):
    """Bend the kitchen or make it straight; the choice of walls goes along."""
    st = [s for s in STEPS if s.key == "walls"][0]
    walls = st.current(cfg)
    cfg.shape = shape
    cfg.wing_back = cfg.wing_side = None
    if not st.put(cfg, walls):
        cfg.sides = {}
    tidy(cfg)


def layouts(cfg, room=False):
    """[((shape, hood end), Config)] to compare: straight and bent, the hood at either end. room: it stays as it is."""
    out = []
    for shape, _l in SHAPES:
        if room and shape != cfg.shape:
            continue
        for hp in ("left", "center", "right") if L.has_hood(cfg) and not cfg.standing else (cfg.hood_pos,):
            c = L.Config.from_dict(cfg.to_dict())
            if shape != c.shape:
                set_shape(c, shape)
            c.hood_pos = hp
            c.arrange = None
            out.append(((shape, hp), c))
    return out


PRESETS = [
    (u"Convenience store", u"The default: 2 fryers, griddle, 6-burner range; everything else in a closed rectangle.", {}),
    (u"Small fry kitchen", u"2 fryers and a griddle under an 8 ft hood.", {"hot": ["fryer", "fryer", "griddle36"]}),
    (u"No hood", u"Ventless oven, prep, cleaning and cold storage: no Type I hood and nothing that needs one.", {"hood_on": False}),
    (u"Open front counter", u"Food display counter in front, the other sides walls.", {"sides": {"front": "counter"}}),
    (u"Galley", u"Two facing walls, the ends open.", {"sides": {"left": "open", "right": "open"}}),
    (u"L-shaped", u"The same kitchen bent round a corner.", {"shape": "ell-left"}),
    (u"Grill, larger", u"Charbroiler, 3 fryers, griddle, range; prep sink, 2-door cold storage, 48\" aisle.",
     {"hot": ["charbroil24", "range36", "griddle36", "fryer", "fryer", "fryer"], "aisle": 48.0,
      "line": [("prep_table48", 2, "auto"), ("ventless", 1, "auto"), ("three_comp", 1, "auto"), ("hand_sink", 2, "auto"),
               ("dump_sink", 1, "auto"), ("prep_sink", 1, "auto"), ("reachin_ref2", 1, "auto"),
               ("reachin_frz2", 1, "auto"), ("ice", 1, "auto"), ("mop_sink", 1, "auto")]}),
]


def fixes(cfg):
    """[(label, Config)]: single changes worth trying when a layout fails, cheapest first."""
    out = []
    if L.is_arranged(cfg):                     # the user's own: keep it, or give it up
        own = L.Config.from_dict(cfg.to_dict())
        set_qty(own, "hand_sink", qty(own, "hand_sink") + 1)
        auto = L.Config.from_dict(cfg.to_dict())
        auto.arrange = None
        out = [(u"One more hand sink", own), (u"Arrange for me again", auto)]
        if cfg.aisle > 42.0:
            a42 = L.Config.from_dict(cfg.to_dict())
            a42.aisle = 42.0
            out.insert(0, (u"42\" work aisle", a42))
        return out

    def add(label, fn):
        c = L.Config.from_dict(cfg.to_dict())
        fn(c)
        out.append((label, c))
    if cfg.hood_len and cfg.hood_len < L.stock_hood(L.hood_need(cfg)):
        add(u"Hood length: Auto", lambda c: setattr(c, "hood_len", None))
    if cfg.aisle > 42.0:
        add(u"42\" work aisle", lambda c: setattr(c, "aisle", 42.0))
    if cfg.W:
        add(u"Free the length along the hood wall", lambda c: setattr(c, "W", None))
    if cfg.D:
        add(u"Free the depth", lambda c: setattr(c, "D", None))
    if cfg.W and cfg.D:
        def both(c):
            c.W = c.D = None
        add(u"Smallest room that works", both)
    add(u"One more hand sink", lambda c: set_qty(c, "hand_sink", qty(c, "hand_sink") + 1))
    if cfg.splash_mode == "gap":
        add(u"Splash guards instead of the {0:g}\" gap".format(cfg.splash_gap), lambda c: setattr(c, "splash_mode", "guard"))
    if L.has_hood(cfg) and cfg.hood_pos != "auto":
        add(u"Hood at the other end", lambda c: setattr(c, "hood_pos", "right" if c.hood_pos == "left" else "left"))
    if cfg.mua and cfg.mua_mode == "ceiling":
        add(u"Makeup air through the hood", lambda c: setattr(c, "mua_mode", "hood"))
    return out
