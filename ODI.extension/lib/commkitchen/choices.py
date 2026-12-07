# -*- coding: utf-8 -*-
"""The placement steps of the Create tab, as choices that change a layout.Config. Pure Python.

The order is the order things are decided in a kitchen: the hood and what stands under it, prep, cleaning, hand sinks,
access, cold storage, fire protection, power, plumbing and gas, finishes. Every later step is laid out around the
earlier ones."""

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


def as_built(cfg, insts):
    """A copy of cfg whose cook line and equipment are what stands in the room."""
    c = L.Config.from_dict(cfg.to_dict())
    n = {}
    for i in insts:
        n[i.key] = n.get(i.key, 0) + 1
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
        cfg.hot = list(keys)

    def on(cfg):
        return sorted(cfg.hot) == sorted(keys)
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
        return [(c.key, c.label) for c in self.choices] + [(CUSTOM, u"(as set on the right)")]


STEPS = [
    Step("cook", u"Hood and cook line", "cook", u"The equipment under the hood. Its length plus 6\" each side picks the next "
         u"stock hood.", [
             Choice("std", u"2 fryers, griddle, range", _hot(["fryer", "fryer", "griddle36", "range36"])),
             Choice("fry", u"2 fryers, 36\" griddle", _hot(["fryer", "fryer", "griddle36"])),
             Choice("small", u"1 fryer, 24\" griddle", _hot(["fryer", "griddle24"])),
             Choice("grill", u"2 fryers, griddle, broil", _hot(["fryer", "fryer", "griddle36", "charbroil24"])),
             Choice("big", u"3 fryers, griddle, 2 rng", _hot(["fryer"] * 3 + ["griddle36", "range36", "range36"]))]),
    Step("prep", u"Prep tables", "prep", u"Work surface, next to the cook line where there is wall left.", [
        Choice("1", u"1 refrigerated prep", _line(PREP, {"prep_table48": 1})),
        Choice("1w", u"1 refrig. + 1 table", _line(PREP, {"prep_table48": 1, "worktable48": 1})),
        Choice("2", u"2 refrigerated prep", _line(PREP, {"prep_table48": 2})),
        Choice("w", u"1 work table", _line(PREP, {"worktable48": 1})),
        Choice("0", u"None", _line(PREP, {}))]),
    Step("wash", u"Cleaning", "wash", u"The 3-compartment sink takes the main wash wall, then the dump sink. The mop sink "
         u"joins the wet area.", [
             Choice("std", u"3-comp, dump sink", _line(WASH, {"three_comp": 1, "dump_sink": 1})),
             Choice("prep", u"3-comp, dump, prep", _line(WASH, {"three_comp": 1, "dump_sink": 1, "prep_sink": 1})),
             Choice("only", u"3-comp sink", _line(WASH, {"three_comp": 1}))]),
    Step("hand", u"Hand sinks", "hand", u"Within reach of every cooking, prep and wash station (FDA 5-203.11). One is moved "
         u"or added when a station is out of reach.", [
             Choice("1", u"1 hand sink", _line(("hand_sink",), {"hand_sink": 1})),
             Choice("2", u"2 hand sinks", _line(("hand_sink",), {"hand_sink": 2})),
             Choice("3", u"3 hand sinks", _line(("hand_sink",), {"hand_sink": 3}))]),
    Step("aisle", u"Access clearance", "room", u"Clear aisle in front of the equipment.", [
        Choice("42", u"42\" work aisle", _attrs(aisle=42.0)),
        Choice("36", u"36\" minimum", _attrs(aisle=36.0)),
        Choice("48", u"48\" opposed lines", _attrs(aisle=48.0))]),
    Step("cold", u"Refrigerator, freezer", "cold", u"At least one of each.", [
        Choice("11", u"1-door each", _line(COLD, {"reachin_ref1": 1, "reachin_frz1": 1})),
        Choice("21", u"2-door, 1-door frz", _line(COLD, {"reachin_ref2": 1, "reachin_frz1": 1})),
        Choice("22", u"2-door each", _line(COLD, {"reachin_ref2": 1, "reachin_frz2": 1})),
        Choice("33", u"Two 1-door each", _line(COLD, {"reachin_ref1": 2, "reachin_frz1": 2}))]),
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


def hints(sc, checks=None):
    """{step key: one line about what the layout made of it}."""
    from commkitchen import elec as E
    from commkitchen import mep as M
    from commkitchen import rules as R
    cfg = sc.cfg
    out = {}
    h = sc.hood
    if h is not None:
        out["cook"] = u"{0} line, {1} hood".format(C.fmt_ft_in(L.lineup_width(cfg)), C.fmt_ft_in(h.w))
    z = R.supp_calc(sc)
    if z and cfg.suppression:
        out["fire"] = u"{0}, {1} flow points".format(z["text"], z["flow"])

    def walls(keys):
        w = []
        for i in sc.insts:
            if i.key in keys and i.wall not in w:
                w.append(i.wall)
        return (u" + ".join(w) + u" wall") if w else u"none placed"
    out["prep"], out["wash"], out["cold"] = walls(PREP), walls(WASH), walls(COLD)
    hs = sc.of("hand_sink")
    sts = [i for i in sc.insts if i.solid and i.eq.station]
    far = max([min([L.hand_reach(sc, s, h) for h in hs]) for s in sts]) if hs and sts else None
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


SHAPES = [("rect", u"Rectangle, all walls"), ("L-left", u"L: hood + left wall"), ("L-right", u"L: hood + right wall"),
          ("galley", u"Galley: two facing walls")]
SHAPE_SHORT = {"rect": u"Rectangle", "L-left": u"L left", "L-right": u"L right", "galley": u"Galley"}
HOOD_POS = [("left", u"Left corner"), ("center", u"Centred"), ("right", u"Right corner")]


def set_shape(cfg, shape, sides=None):
    """Change the layout; its sides start as that layout has them (or as the room has them)."""
    cfg.shape = shape
    cfg.sides = dict(L.SHAPE_SIDES[shape] if sides is None else sides)


def layouts(cfg, sides=None):
    """[(label key, Config)] to compare: every shape with the hood at either end."""
    out = []
    for shape, _l in SHAPES:
        for hp in ("left", "right"):
            c = L.Config.from_dict(cfg.to_dict())
            if shape != c.shape:
                set_shape(c, shape, sides)
            on = [w for w in L.SHAPE_WALLS[shape] if c.side(w) == "wall"]
            c.line = [(k, n, w if w in on else "auto") for k, n, w in c.line]
            c.hood_pos = hp
            c.door_pos = "right" if hp == "left" else "left"
            out.append(((shape, hp), c))
    return out


PRESETS = [
    (u"Convenience store", u"The default: 2 fryers, griddle, 6-burner range; everything else in a closed rectangle.", {}),
    (u"Small fry kitchen", u"2 fryers and a griddle under an 8 ft hood.", {"hot": ["fryer", "fryer", "griddle36"]}),
    (u"L with food display", u"Hood wall and left wall full, food display counter in front, right side open.",
     {"shape": "L-left", "sides": dict(L.SHAPE_SIDES["L-left"])}),
    (u"Galley", u"Cook line facing the wash and cold line, ends open.",
     {"shape": "galley", "sides": dict(L.SHAPE_SIDES["galley"])}),
    (u"Grill, larger", u"Charbroiler, 3 fryers, griddle, range; prep sink, 2-door cold storage, 48\" aisle.",
     {"hot": ["charbroil24", "range36", "griddle36", "fryer", "fryer", "fryer"], "aisle": 48.0,
      "line": [("prep_table48", 2, "auto"), ("ventless", 1, "auto"), ("three_comp", 1, "auto"), ("hand_sink", 2, "auto"),
               ("dump_sink", 1, "auto"), ("prep_sink", 1, "auto"), ("reachin_ref2", 1, "auto"),
               ("reachin_frz2", 1, "auto"), ("ice", 1, "auto"), ("mop_sink", 1, "auto")]}),
]


def fixes(cfg):
    """[(label, Config)]: single changes worth trying when a layout fails, cheapest first."""
    out = []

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
    add(u"Hood at the other end", lambda c: (setattr(c, "hood_pos", "right" if c.hood_pos == "left" else "left"),
                                             setattr(c, "door_pos", "left" if c.hood_pos == "right" else "right")))
    if cfg.mua and cfg.mua_mode == "ceiling":
        add(u"Makeup air through the hood", lambda c: setattr(c, "mua_mode", "hood"))
    return out
