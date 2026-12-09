# -*- coding: utf-8 -*-
"""Refrigeration box load and equipment selection for a walk-in cooler / freezer.

Method (Heatcraft engineering manual / ASHRAE Refrigeration Handbook), Btu per 24 h:
  1. Transmission   sum over walls, ceiling, floor of  A x (1 / R) x (T_out - T_box) x 24
                    (display-door openings are left out here: their load is the per-door figure below)
  2. Infiltration   room volume x air changes per 24 h (published table) x usage multiplier
                    x heat removed per ft3 of air. The heat per ft3 is computed psychrometrically: the air comes
                    in at the inflow condition and is cooled and dried at the evaporator coil (saturated at the
                    suction temperature; moisture below 32 F is removed as frost, so the heat of fusion counts).
  3. Product        lb/day x (sensible above freezing + latent + sensible below freezing) + respiration
  4. Miscellaneous  lights (W x 3.412 x h), people (table, Btu/24 h each), motors inside (table Btuh/HP x 24)
  Total x (1 + safety) / run hours = box Btuh; + display doors (Btuh per door, already run-time adjusted).

Selection: unit coolers at the box's TD (suction = box - TD); condensing unit at that suction temperature and the
roof design ambient. The evaporator's own fan motors are fed back into the motor load (two passes).

Checked against the Heatcraft "Quick Calculations" tables (dev_tools/verify_walkincooler.py).
Pure Python (IronPython 2.7 / CPython 3).
"""

import math

from walkincooler import catalog as C

P_ATM_PSIA = 14.696


# ---------------------------------------------------------------------------
# Psychrometrics (ASHRAE Fundamentals, Hyland-Wexler saturation pressure), IP units
# ---------------------------------------------------------------------------
def p_ws_psia(t_f):
    t = (t_f - 32.0) / 1.8 + 273.15
    if t >= 273.15:
        ln = (-5.8002206e3 / t + 1.3914993 - 4.8640239e-2 * t + 4.1764768e-5 * t * t - 1.4452093e-8 * t ** 3
              + 6.5459673 * math.log(t))
    else:
        ln = (-5.6745359e3 / t + 6.3925247 - 9.6778430e-3 * t + 6.2215701e-7 * t * t + 2.0747825e-9 * t ** 3
              - 9.4840240e-13 * t ** 4 + 4.1635019 * math.log(t))
    return math.exp(ln) / 6894.757


def humidity_ratio(t_f, rh):
    p = rh * p_ws_psia(t_f)
    return 0.621945 * p / (P_ATM_PSIA - p)


def enthalpy(t_f, w):
    """Btu per lb of dry air."""
    return 0.240 * t_f + w * (1061.0 + 0.444 * t_f)


def specific_volume(t_f, w):
    """ft3 per lb of dry air."""
    return 0.370486 * (t_f + 459.67) * (1.0 + 1.607858 * w) / P_ATM_PSIA


def air_heat_per_ft3(in_f, in_rh, coil_f):
    """Btu removed per ft3 of inflowing air cooled and dried to saturation at coil_f (frost below 32 F)."""
    w_in = humidity_ratio(in_f, in_rh)
    w_c = min(w_in, humidity_ratio(coil_f, 1.0))
    dh = enthalpy(in_f, w_in) - enthalpy(coil_f, w_c)
    if coil_f < 32.0:
        dh += (w_in - w_c) * 144.0
    return max(0.0, dh) / specific_volume(in_f, w_in)


# ---------------------------------------------------------------------------
# Inputs (numbers are kept as floats: IronPython's str.format refuses "{0:.0f}" on an int)
# ---------------------------------------------------------------------------
def _opt_float(v):
    return None if v is None else float(v)


WALLS = ("front", "back", "left", "right")
L_WALLS = {"front": u"Door walls", "back": u"Back walls", "left": u"End wall, wing 1", "right": u"End wall, wing 2"}


class WingSpace(object):
    """One wing of an L for the unit coolers: clear length and depth, back wall length, its part of the load, and
    whether an end wall is free for them (blowing along the wing); shared: that wall is the other wing's back wall."""

    def __init__(self, length, depth, back_len, part, side, shared=False):
        self.length, self.depth, self.back_len, self.part, self.side = length, depth, back_len, part, side
        self.shared = shared


class BoxDesign(object):
    """Everything the load needs. Interior (clear) dimensions in feet; front = the display-door wall.
    An L: width and depth are wing 1's; wings, floor_area and wall_len describe the whole box."""

    def __init__(self, width_ft, depth_ft, height_ft, box_type="cooler", **kw):
        self.width_ft = float(width_ft)          # along the front (door) wall
        self.depth_ft = float(depth_ft)          # front to back
        self.height_ft = float(height_ft)
        self.box_type = box_type
        self.panel_in = kw.get("panel_in", 4.0)
        self.floor_insulated = kw.get("floor_insulated", True)
        self.uninsulated_floor_r = kw.get("uninsulated_floor_r", 3.0)   # slab + finish (TYP)
        # exposure per surface: a key of catalog.EXPOSURES or a temperature (deg F)
        self.walls = dict(front="sales", back="kitchen", left="kitchen", right="kitchen")
        self.walls.update(kw.get("walls", {}))
        self.ceiling = kw.get("ceiling", "plenum")
        self.floor = kw.get("floor", "slab")
        self.exterior_f = float(kw.get("exterior_f", 95.0))      # outdoor design dry bulb (walls / ceiling outdoors)
        self.roof_ambient_f = float(kw.get("roof_ambient_f", 105.0))   # condensing-unit design ambient on the roof
        self.inflow_f = float(kw.get("inflow_f", 90.0))          # air that comes in through the doors
        self.inflow_rh = float(kw.get("inflow_rh", 0.50))
        self.usage = kw.get("usage", "typical")
        self.product = kw.get("product", "general")
        self.product_lb_day = _opt_float(kw.get("product_lb_day"))   # None: lb = room volume ft3 (Heatcraft)
        self.entering_f = _opt_float(kw.get("entering_f"))           # None: box type default
        self.pulldown_h = kw.get("pulldown_h", 24.0)
        self.light_w = _opt_float(kw.get("light_w"))      # None: 1 W per ft2 of floor
        self.light_hours = float(kw.get("light_hours", 24.0))
        self.people = _opt_float(kw.get("people"))        # None: 1 per 25,000 ft3
        self.people_hours = float(kw.get("people_hours", 24.0))
        self.motor_hp = _opt_float(kw.get("motor_hp"))    # None: from the evaporators (or 1 HP / 12,500 ft3)
        self.display_doors = int(kw.get("display_doors", 0))
        self.door_w_in = kw.get("door_w_in", 30.0)
        self.door_h_in = kw.get("door_h_in", 75.0)
        self.entry_doors = int(kw.get("entry_doors", 1))
        self.entry_w_in = kw.get("entry_w_in", 36.0)
        self.entry_h_in = kw.get("entry_h_in", 78.0)
        self.safety = float(kw.get("safety", 0.10))
        self.run_hours = _opt_float(kw.get("run_hours"))  # None: box type default
        self.td_f = _opt_float(kw.get("td_f"))            # None: box type default
        self.max_evaporators = kw.get("max_evaporators", 2)      # on a wall; for an L in each wing
        self.wings = kw.get("wings")
        self.wall_len = kw.get("wall_len")
        self._area = kw.get("floor_area")

    # -- derived ----------------------------------------------------------
    @property
    def bt(self):
        return C.BOX_TYPES[self.box_type]

    @property
    def floor_area(self):
        return self.width_ft * self.depth_ft if self._area is None else self._area

    @property
    def volume(self):
        return self.floor_area * self.height_ft

    @property
    def td(self):
        return self.td_f if self.td_f is not None else self.bt.evap_td_f

    @property
    def sst_f(self):
        return self.bt.design_f - self.td

    @property
    def runtime(self):
        return self.run_hours if self.run_hours is not None else self.bt.run_hours

    def outside_f(self, exposure):
        if isinstance(exposure, (int, float)):
            return float(exposure)
        label, t = C.EXPOSURES[exposure]
        return self.exterior_f if t is None else t

    def door_area_ft2(self):
        return self.display_doors * self.door_w_in * self.door_h_in / 144.0


class Line(object):
    def __init__(self, group, label, btu_day, note=u""):
        self.group, self.label, self.btu_day, self.note = group, label, btu_day, note

    def __repr__(self):
        return "<Line {0} {1:.0f}>".format(self.label, self.btu_day)


class LoadResult(object):
    def __init__(self):
        self.lines = []
        self.subtotal = 0.0
        self.safety_btu = 0.0
        self.total_day = 0.0
        self.run_hours = 16.0
        self.box_btuh = 0.0
        self.doors_btuh = 0.0
        self.required_btuh = 0.0
        self.air_changes = 0.0
        self.air_btu_ft3 = 0.0
        self.motor_hp = 0.0

    def group_total(self, group):
        return sum(l.btu_day for l in self.lines if l.group == group)


# ---------------------------------------------------------------------------
# Load
# ---------------------------------------------------------------------------
def box_load(d, motor_hp=None):
    """LoadResult for BoxDesign d. motor_hp overrides d.motor_hp (used for the evaporator feedback pass)."""
    bt = d.bt
    r = LoadResult()
    t_box = bt.design_f
    panel = C.panel_for(d.panel_in)
    u_panel = 1.0 / panel.r_design

    # 1. transmission
    door_area = d.door_area_ft2()
    for wall in WALLS:
        length = d.wall_len[wall] if d.wall_len else (d.width_ft if wall in ("front", "back") else d.depth_ft)
        area = length * d.height_ft
        if wall == "front":
            area = max(0.0, area - door_area)
        t_out = d.outside_f(d.walls.get(wall, "conditioned"))
        q = area * u_panel * (t_out - t_box) * 24.0
        r.lines.append(Line("transmission", L_WALLS[wall] if d.wings else u"{0} wall".format(wall.capitalize()), q,
                            u"{0:.0f} ft², {1:.0f} °F out".format(area, t_out)))
    t_ceil = d.outside_f(d.ceiling)
    r.lines.append(Line("transmission", u"Ceiling", d.floor_area * u_panel * (t_ceil - t_box) * 24.0,
                        u"{0:.0f} ft², {1:.0f} °F above".format(d.floor_area, t_ceil)))
    u_floor = u_panel if d.floor_insulated else 1.0 / d.uninsulated_floor_r
    t_floor = d.outside_f(d.floor)
    r.lines.append(Line("transmission", u"Floor", d.floor_area * u_floor * (t_floor - t_box) * 24.0,
                        u"{0:.0f} ft², {1:.0f} °F below{2}".format(d.floor_area, t_floor, u"" if d.floor_insulated else u", not insulated")))

    # 2. infiltration
    usage_label, mult = C.USAGE[d.usage]
    ac = C.interp(C.AIR_CHANGES[bt.ac_table], d.volume) * mult
    per_ft3 = air_heat_per_ft3(d.inflow_f, d.inflow_rh, d.sst_f)
    r.air_changes, r.air_btu_ft3 = ac, per_ft3
    r.lines.append(Line("infiltration", u"Air changes", d.volume * ac * per_ft3,
                        u"{0:.1f} changes/24 h ({1}), {2:.2f} Btu/ft³ at {3:.0f} °F {4:.0f} % RH".format(
                            ac, usage_label.split(u" (")[0].lower(), per_ft3, d.inflow_f, d.inflow_rh * 100.0)))

    # 3. product
    prod = C.PRODUCTS[d.product]
    lb = d.product_lb_day if d.product_lb_day is not None else d.volume
    t_in = d.entering_f if d.entering_f is not None else bt.entering_f
    q = 0.0
    if t_in > t_box:
        hours_k = 24.0 / max(1.0, d.pulldown_h)
        if t_box >= prod.freeze_f or t_in <= prod.freeze_f:
            cp = prod.cp_above if t_box >= prod.freeze_f else prod.cp_below
            q = lb * cp * (t_in - t_box)
        else:   # freezes in the box
            q = lb * (prod.cp_above * (t_in - prod.freeze_f) + prod.latent + prod.cp_below * (prod.freeze_f - t_box))
        q *= hours_k
    r.lines.append(Line("product", u"Product", q, u"{0:.0f} lb/day {1} in at {2:.0f} °F".format(
        lb, prod.label.lower(), t_in)))
    if prod.resp and not bt.frozen:
        r.lines.append(Line("product", u"Respiration", lb * prod.resp, u"{0:.1f} Btu/lb·24 h".format(prod.resp)))

    # 4. miscellaneous
    light_w = d.light_w if d.light_w is not None else d.floor_area * 1.0
    r.lines.append(Line("misc", u"Lights", light_w * C.WATT_BTUH * d.light_hours,
                        u"{0:.0f} W × {1:.0f} h".format(light_w, d.light_hours)))
    people = d.people if d.people is not None else d.volume / 25000.0
    r.lines.append(Line("misc", u"People", people * C.interp(C.PEOPLE_BTU_DAY, t_box) * d.people_hours / 24.0,
                        u"{0:.2f} person × {1:.0f} h".format(people, d.people_hours)))
    if motor_hp is None:
        motor_hp = d.motor_hp if d.motor_hp is not None else d.volume / 12500.0
    r.motor_hp = motor_hp
    r.lines.append(Line("misc", u"Motors (evaporator fans)", motor_hp * C.motor_btuh_per_hp(motor_hp) * 24.0,
                        u"{0:.3f} HP inside".format(motor_hp)))

    r.subtotal = sum(l.btu_day for l in r.lines)
    r.safety_btu = r.subtotal * d.safety
    r.total_day = r.subtotal + r.safety_btu
    r.run_hours = d.runtime
    r.box_btuh = r.total_day / r.run_hours
    r.doors_btuh = d.display_doors * C.GLASS_DOOR_BTUH[d.box_type]
    r.required_btuh = r.box_btuh + r.doors_btuh
    return r


# ---------------------------------------------------------------------------
# Selection
# ---------------------------------------------------------------------------
class Selection(object):
    def __init__(self):
        self.load = None
        self.evaporator = None
        self.evap_count = 0
        self.evap_wall = None
        self.evap_wings = None            # an L: [(count, "side" / "back" / None) of each wing]
        self.evap_btuh = 0.0
        self.condensing_unit = None
        self.cu_btuh = 0.0
        self.sst_f = 0.0
        self.ambient_f = 0.0
        self.notes = []

    @property
    def system_btuh(self):
        return min(self.evap_btuh, self.cu_btuh) if self.condensing_unit and self.evaporator else 0.0

    @property
    def evap_ok(self):
        return self.evaporator is not None and self.evap_btuh >= self.load.required_btuh - 1e-6

    @property
    def cu_ok(self):
        return self.condensing_unit is not None and self.cu_btuh >= self.load.required_btuh - 1e-6


UNIT_GAP_FT = 1.0     # end clearance beside / between unit coolers on a wall (TYP)


def fits_on_wall(e, n, wall_len_ft):
    return n * e.w_in / 12.0 + (n + 1) * UNIT_GAP_FT <= wall_len_ft + 1e-9


def select_evaporators(btuh, d):
    """(unit, count, wall): the fewest, then smallest, unit coolers covering btuh at the box TD that fit on a wall and
    whose air throw reaches the opposite wall.

    wall "side": on a side wall, blowing along the door wall (keeps the air off the glass doors); "back": on the back
    wall above the shelving, blowing toward the doors, used when the units are longer than the box is deep."""
    low = d.bt.frozen
    cands = [e for e in C.EVAPORATORS if e.low_temp == low]
    cands.sort(key=lambda e: e.btuh_10td)
    for n in range(1, max(1, d.max_evaporators) + 1):
        for e in cands:
            if e.capacity(d.td) * n < btuh:
                continue
            if fits_on_wall(e, n, d.depth_ft) and e.throw_ft >= d.width_ft:
                return e, n, "side"
            if fits_on_wall(e, n, d.width_ft) and e.throw_ft >= d.depth_ft:
                return e, n, "back"
    # nothing fits a wall: the fewest, smallest units that carry the load; wall None = "does not fit" (rules warn)
    for n in range(1, max(1, d.max_evaporators) + 1):
        for e in cands:
            if e.capacity(d.td) * n >= btuh:
                return e, n, None
    return (cands[-1], max(1, d.max_evaporators), None) if cands else (None, 0, None)


WING_PART = 0.7       # least part of its own floor's load a wing's unit coolers carry; the other wing makes up the rest


def select_for_wings(btuh, d):
    """(unit, count, wall, [(count, wall) per wing]) for an L: one model everywhere, at least one unit in every wing so
    the air reaches the whole floor; together they carry the load, each wing most of its own part."""
    cands = sorted((e for e in C.EVAPORATORS if e.low_temp == d.bt.frozen), key=lambda e: e.btuh_10td)
    if not cands:
        return None, 0, None, []

    def walls_for(e, ns):
        """Never both wings' units on one wall: where they would be, both hang on their own back wall."""
        out = [wall_for(e, n, w) for n, w in zip(ns, d.wings)]
        for i in (0, 1):
            if d.wings[i].shared and out[i] == "side" and out[1 - i] == "back":
                out[i] = wall_for(e, ns[i], d.wings[i], False)
        return out

    def wall_for(e, n, w, side=True):
        if side and w.side and fits_on_wall(e, n, w.depth) and e.throw_ft >= w.length:
            return "side"
        return "back" if fits_on_wall(e, n, w.back_len) and e.throw_ft >= w.depth else None

    def carries(e, ns):
        cap = e.capacity(d.td)
        return cap * sum(ns) >= btuh and all(cap * n >= WING_PART * w.part * btuh for n, w in zip(ns, d.wings))
    top = max(1, d.max_evaporators)
    combos = sorted(((a, b) for a in range(1, top + 1) for b in range(1, top + 1)),
                    key=lambda ns: (sum(ns), -ns[0] if d.wings[0].part >= d.wings[1].part else -ns[1]))
    for ns in combos:
        for e in cands:
            walls = walls_for(e, ns)
            if carries(e, ns) and None not in walls:
                return e, sum(ns), "side" if "side" in walls else "back", list(zip(ns, walls))
    e, ns = next(((e, ns) for ns in combos for e in cands if carries(e, ns)), (cands[-1], (top, top)))
    return e, sum(ns), None, list(zip(ns, walls_for(e, ns)))


def _select(btuh, d):
    return select_for_wings(btuh, d) if d.wings else select_evaporators(btuh, d) + (None,)


def select_condensing_unit(btuh, sst_f, ambient_f, low_temp):
    cands = [u for u in C.CONDENSING_UNITS if u.low_temp == low_temp]
    cands.sort(key=lambda u: u.btuh_rated)
    for u in cands:
        if u.capacity(sst_f, ambient_f) >= btuh:
            return u
    return cands[-1] if cands else None


def design(d):
    """Load + equipment for BoxDesign d. Feeds the selected evaporators' fan motors back into the load."""
    s = Selection()
    load = box_load(d)
    evap, n, wall, parts = _select(load.required_btuh, d)
    if d.motor_hp is None:
        for _ in range(3):
            if evap is None:
                break
            load = box_load(d, motor_hp=evap.fan_hp * n)
            e2, n2, w2, parts = _select(load.required_btuh, d)
            if (e2, n2) == (evap, n):
                break
            evap, n, wall = e2, n2, w2
    s.load = load
    s.evaporator, s.evap_count, s.evap_wall, s.evap_wings = evap, n, wall, parts
    s.evap_btuh = evap.capacity(d.td) * n if evap else 0.0
    s.sst_f, s.ambient_f = d.sst_f, d.roof_ambient_f
    cu = select_condensing_unit(load.required_btuh, d.sst_f, d.roof_ambient_f, d.bt.frozen)
    s.condensing_unit = cu
    s.cu_btuh = cu.capacity(d.sst_f, d.roof_ambient_f) if cu else 0.0
    if evap is not None and not s.evap_ok:
        s.notes.append(u"Largest unit cooler(s) short of the load: split the box or add evaporators.")
    if cu is not None and not s.cu_ok:
        s.notes.append(u"Largest condensing unit short of the load: use two systems.")
    return s


def btuh_per_ft3(sel, d):
    return sel.load.required_btuh / d.volume if d.volume else 0.0


# Rule-of-thumb band (Btuh per ft3 of box) used only as a sanity check
SANITY_BTUH_PER_FT3 = {"cooler": (4.0, 25.0), "freezer": (4.0, 25.0)}
