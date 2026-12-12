# -*- coding: utf-8 -*-
"""Walk-in catalog: box types, panels, products, equipment, refrigerants, NEC tables and code references.

Pure Python (IronPython 2.7 / CPython 3). Units: feet for boxes, inches for panels/clearances, deg F, Btu.

Values marked TYP are representative design values, not a manufacturer's nameplate: the UI shows them as
"typ." and they are replaced when a real equipment table is loaded. Tables from published references say so.
"""

import io
import json
import os
import math

TYP = "typ."          # value source flags
NAMEPLATE = "nameplate"

# ---------------------------------------------------------------------------
# Code references (shown next to every check)
# ---------------------------------------------------------------------------
REFS = {
    "cold_holding": u"FDA Food Code 2022 3-501.16(A)(2)",
    "thermometer": u"FDA Food Code 2022 4-204.112(A)",
    "lighting": u"FDA Food Code 2022 6-303.11(A)",
    "shielding": u"FDA Food Code 2022 6-202.11",
    "off_floor": u"FDA Food Code 2022 3-305.11(A)(3)",
    "floors": u"FDA Food Code 2022 6-101.11, 6-201.11, 6-201.13",
    "indirect_waste": u"IPC 802.1.1, IMC 307.2",
    "condensate": u"IMC 307.2 (3/4\" min., 1/8\" per ft min.)",
    "line_set": u"typical line sizes; confirm with the condensing unit manufacturer",
    "cu_clear": u"manufacturer clearance (typ.)",
    "wicf_insulation": u"10 CFR 431.306(a)(3)-(4)",
    "wicf_doors": u"10 CFR 431.306(a)(1)-(2), (b)",
    "wicf_fans": u"10 CFR 431.306(a)(5)-(6)",
    "wicf_lights": u"10 CFR 431.306(a)(7)",
    "refrigerant_gwp": u"40 CFR 84 subpart B (EPA Technology Transitions, 2026 reconsideration)",
    "a2l_charge": u"ASHRAE 15 / UL 60335-2-89 (verify)",
    "roof_access": u"IMC 306.5",
    "roof_guard": u"IMC 304.11",
    "intake_sep": u"IMC 401.4",
    "nec_mca": u"NEC 2023 440.33, 440.4(B)",
    "nec_mocp": u"NEC 2023 440.22(A), 240.6(A)",
    "nec_disconnect": u"NEC 2023 440.14, 440.12",
    "nec_service_rcpt": u"NEC 2023 210.63, 210.8(B)",
    "nec_continuous": u"NEC 2023 210.19(A), 210.20(A)",
    "nec_wet": u"NEC 2023 410.10",
    "load_method": u"Heatcraft / ASHRAE box-load method",
    "front_space": u"IBC 1018.3, ADA 403.5.1",
    "entry_space": u"IBC 1010.1.5, ADA 404.2.4.1",
    "aisle": u"design practice (36\" min. aisle)",
    "light_rows": u"design practice: linear fixtures in a row along the aisle",
    "safety_release": u"OSHA 29 CFR 1910.36(d): a door on the way out opens from inside at all times",
    "safety_practice": u"design practice; confirm with the box manufacturer and the local code",
    "egress_light": u"IBC 1008 (means of egress illumination), where the local code asks for it",
}

# ---------------------------------------------------------------------------
# Box types
# ---------------------------------------------------------------------------


class BoxType(object):
    def __init__(self, key, label, design_f, max_f, min_r_walls, min_r_floor, run_hours, defrost, evap_td_f,
                 glass_panes, entering_f, ac_table, people_hours=None):
        self.key = key
        self.label = label
        self.design_f = design_f          # box design temperature
        self.max_f = max_f                # food-safety maximum (cold holding / frozen)
        self.min_r_walls = min_r_walls    # walls, ceiling, doors (10 CFR 431.306)
        self.min_r_floor = min_r_floor    # floor (None = no federal minimum)
        self.run_hours = run_hours        # condensing-unit run time per 24 h
        self.defrost = defrost            # "off_cycle" / "electric"
        self.evap_td_f = evap_td_f        # box temp - saturated suction temp
        self.glass_panes = glass_panes    # min panes for display doors (10 CFR 431.306(b))
        self.entering_f = entering_f      # default temperature of product loaded in
        self.ac_table = ac_table          # "above" / "below" 32 F air-change table

    @property
    def frozen(self):
        return self.design_f < 32.0


BOX_TYPES = {
    "cooler": BoxType("cooler", u"Cooler (35 °F)", 35.0, 41.0, 25.0, None, 16.0, "off_cycle", 10.0, 2,
                      40.0, "above"),
    "freezer": BoxType("freezer", u"Freezer (−10 °F)", -10.0, 0.0, 32.0, 28.0, 18.0, "electric", 10.0, 3,
                       0.0, "below"),
}
BOX_TYPE_ORDER = ("cooler", "freezer")

# ---------------------------------------------------------------------------
# Insulated panels (foamed-in-place polyurethane). r_label: aged R as labelled for 10 CFR 431 compliance (TYP,
# verify with the panel manufacturer). r_design: conservative R used in the load (Heatcraft: 4" = R-25, k 0.16).
# ---------------------------------------------------------------------------


class Panel(object):
    def __init__(self, thickness_in, r_label, r_design, label):
        self.thickness_in = thickness_in
        self.r_label = r_label
        self.r_design = r_design
        self.label = label


PANELS = [
    Panel(4.0, 32.0, 25.0, u'4" urethane (R-32 labelled)'),
    Panel(5.0, 40.0, 31.25, u'5" urethane (R-40 labelled)'),
    Panel(6.0, 48.0, 37.5, u'6" urethane (R-48 labelled)'),
]


def panel_for(thickness_in):
    best = None
    for p in PANELS:
        if best is None or abs(p.thickness_in - thickness_in) < abs(best.thickness_in - thickness_in):
            best = p
    return best


# Outside temperatures by what a surface faces (deg F). "exterior" and "roof" come from the design inputs.
EXPOSURES = {
    "conditioned": (u"Conditioned space", 75.0),
    "kitchen": (u"Kitchen / back of house", 90.0),
    "sales": (u"Sales floor", 75.0),
    "unconditioned": (u"Unconditioned space", 95.0),
    "plenum": (u"Ceiling plenum", 90.0),
    "ceiling_solar": (u"Under roof (solar)", 115.0),
    "slab": (u"Slab on grade", 55.0),
    "exterior": (u"Outdoors", None),
}

# ---------------------------------------------------------------------------
# Published tables (Heatcraft "Quick Calculations" reference card, 2009; same values as ASHRAE)
# ---------------------------------------------------------------------------
# Average air changes per 24 h for storage rooms due to door openings and infiltration: volume ft3 -> changes
AIR_CHANGES = {
    "above": [(200, 44.0), (250, 38.0), (300, 34.5), (400, 29.5), (500, 26.0), (600, 23.0), (800, 20.0),
              (1000, 17.5), (1500, 14.0), (2000, 12.0), (3000, 9.5), (4000, 8.2), (5000, 7.2), (6000, 6.5),
              (8000, 5.5), (10000, 4.9), (15000, 3.9)],
    "below": [(200, 33.5), (250, 29.0), (300, 26.2), (400, 22.5), (500, 20.0), (600, 18.0), (800, 15.3),
              (1000, 13.5), (1500, 11.0), (2000, 9.3), (3000, 7.4), (4000, 6.3), (5000, 5.6), (6000, 5.0),
              (8000, 4.3), (10000, 3.8), (15000, 3.0)],
}
# Heat equivalent of occupancy, Btu per 24 h per person, by room temperature
PEOPLE_BTU_DAY = [(-10.0, 33600.0), (0.0, 31200.0), (10.0, 28800.0), (20.0, 25200.0), (30.0, 22800.0),
                  (40.0, 20160.0), (50.0, 17280.0)]
# Heat equivalent of electric motors, Btuh per HP, motor and its work inside the room: (max HP, Btuh/HP)
MOTOR_BTUH_PER_HP_INSIDE = [(0.5, 4250.0), (3.0, 3700.0), (20.0, 2950.0)]
# Reach-in glass display door load, Btuh per door, run-time adjusted (Heatcraft card)
GLASS_DOOR_BTUH = {"cooler": 960.0, "freezer": 1730.0}
WATT_BTUH = 3.412

USAGE = {   # door-opening infiltration multiplier on the average air changes
    "light": (u"Light (storage, few openings)", 1.0),
    "typical": (u"Typical (2× average, Heatcraft typical)", 2.0),
    "heavy": (u"Heavy (frequent restocking)", 3.0),
}


def interp(table, x, log_x=False):
    """Piecewise-linear lookup in [(x, y), ...] sorted by x; clamps at both ends."""
    if x <= table[0][0]:
        return table[0][1]
    if x >= table[-1][0]:
        return table[-1][1]
    for (a, ya), (b, yb) in zip(table, table[1:]):
        if a <= x <= b:
            if log_x:
                f = (math.log(x) - math.log(a)) / (math.log(b) - math.log(a))
            else:
                f = (x - a) / float(b - a)
            return ya + f * (yb - ya)
    return table[-1][1]


def motor_btuh_per_hp(hp):
    for max_hp, v in MOTOR_BTUH_PER_HP_INSIDE:
        if hp <= max_hp:
            return v
    return MOTOR_BTUH_PER_HP_INSIDE[-1][1]


# ---------------------------------------------------------------------------
# Products (ASHRAE Refrigeration Handbook typical properties; TYP)
# cp_above / cp_below: Btu/lb.F; latent: Btu/lb; freeze_f: highest freezing point; resp: Btu/lb.24h at storage
# ---------------------------------------------------------------------------


class Product(object):
    def __init__(self, key, label, cp_above, cp_below, latent, freeze_f, resp=0.0):
        self.key, self.label = key, label
        self.cp_above, self.cp_below, self.latent, self.freeze_f, self.resp = cp_above, cp_below, latent, \
            freeze_f, resp


PRODUCTS = {
    "general": Product("general", u"General (Heatcraft typical)", 0.90, 0.45, 100.0, 27.0),
    "beverage": Product("beverage", u"Beverages / dairy drinks", 0.95, 0.48, 120.0, 29.0),
    "dairy": Product("dairy", u"Dairy / cheese", 0.80, 0.45, 90.0, 28.0),
    "produce": Product("produce", u"Produce (fresh)", 0.92, 0.47, 128.0, 30.0, resp=1.0),
    "meat": Product("meat", u"Meat / poultry", 0.77, 0.40, 100.0, 28.0),
    "frozen": Product("frozen", u"Frozen food", 0.90, 0.45, 100.0, 27.0),
}
PRODUCT_ORDER = ("general", "beverage", "dairy", "produce", "meat", "frozen")

# ---------------------------------------------------------------------------
# Refrigerants. GWP: AR4 100-yr values as used by EPA. safety: ASHRAE 34 class.
# ---------------------------------------------------------------------------
REFRIGERANTS = {
    "R-404A": (3922.0, "A1"),
    "R-448A": (1387.0, "A1"),
    "R-449A": (1397.0, "A1"),
    "R-454C": (148.0, "A2L"),
    "R-455A": (148.0, "A2L"),
    "R-744": (1.0, "A1"),
}
REFRIGERANT_ORDER = ("R-454C", "R-455A", "R-448A", "R-449A", "R-744", "R-404A")
DEFAULT_REFRIGERANT = "R-454C"

# EPA Technology Transitions, retail food refrigeration - remote condensing units (walk-ins with remote CU).
# Interim limit from the 2026 reconsideration rule; 150 / 300 from 2032-01-01 (rule under D.C. Circuit review:
# keep these as data).
GWP_REMOTE_CU_INTERIM = 1400.0
GWP_REMOTE_CU_2032_LARGE = 150.0      # charge >= 200 lb
GWP_REMOTE_CU_2032_SMALL = 300.0      # charge < 200 lb
GWP_2032_YEAR = 2032

# ---------------------------------------------------------------------------
# Equipment: equipment.json, typical data laid out like Heatcraft / Bohn published capacity data
# ---------------------------------------------------------------------------


class Evaporator(object):
    """Low-profile / medium-profile unit cooler. capacity at 10 F TD."""

    def __init__(self, model, btuh_10td, fans, fan_w, cfm, throw_ft, w_in, d_in, h_in, defrost_w=0.0,
                 low_temp=False, source=TYP):
        self.model = model
        self.btuh_10td = float(btuh_10td)
        self.fans = fans
        self.fan_w = float(fan_w)              # per fan, ECM
        self.cfm = cfm
        self.throw_ft = float(throw_ft)
        self.w_in, self.d_in, self.h_in = w_in, d_in, h_in
        self.defrost_w = float(defrost_w)      # electric defrost heaters (freezer models)
        self.low_temp = low_temp
        self.source = source

    def capacity(self, td_f):
        return self.btuh_10td * td_f / 10.0

    @property
    def fan_hp(self):
        return self.fans * self.fan_w / 746.0


def _evaps():
    out = []
    # (btuh @10TD, fans, throw ft); length about 10" + 18" per fan (low-profile unit coolers, TYP)
    for cap, fans, throw in [(2500, 1, 20), (4000, 1, 22), (5500, 2, 24), (7000, 2, 26), (9000, 3, 30),
                             (11000, 3, 32), (14000, 3, 35), (17000, 4, 40), (21000, 4, 45), (26000, 5, 50)]:
        w = 10 + 18 * fans
        out.append(Evaporator(u"LP-{0:03d} (cooler)".format(cap // 100), cap, fans, 30.0, 550 * fans, throw,
                              w, 17, 14))
        low_cap = int(round(cap * 0.95))
        out.append(Evaporator(u"LP-{0:03d}E (freezer)".format(cap // 100), low_cap, fans, 30.0, 550 * fans, throw,
                              w + 4, 18, 15, defrost_w=600.0 + 450.0 * fans, low_temp=True))
    return out


def _bracket(xs, x):
    i = 0
    while i < len(xs) - 2 and x > xs[i + 1]:
        i += 1
    return i


def _table(rows, cols, grid, r, c):
    """Bilinear in a table (rows ascending, cols ascending), carried straight on past its edges."""
    i, j = _bracket(rows, r), _bracket(cols, c)
    tr = (r - rows[i]) / float(rows[i + 1] - rows[i]) if len(rows) > 1 else 0.0
    tc = (c - cols[j]) / float(cols[j + 1] - cols[j]) if len(cols) > 1 else 0.0

    def at(a, b):
        return float(grid[min(a, len(rows) - 1)][min(b, len(cols) - 1)])
    lo = at(i, j) + (at(i, j + 1) - at(i, j)) * tc
    hi = at(i + 1, j) + (at(i + 1, j + 1) - at(i + 1, j)) * tc
    return lo + (hi - lo) * tr


EQUIPMENT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "equipment.json")


def load_equipment(path=None):
    """(unit coolers, condensing units, ambient columns, source) from equipment.json."""
    with io.open(path or EQUIPMENT_PATH, encoding="utf-8") as f:
        d = json.load(f)
    src = d.get("source", TYP)
    evs = []
    for e in d["unit_coolers"]:
        evs.append(Evaporator(e["model"], e["btuh_10td"], e["fans"], e["fan_w"], e["cfm"], e["throw_ft"],
                              e["w_in"], e["d_in"], e["h_in"], defrost_w=e.get("defrost_w", 0.0),
                              low_temp=e["temp"] == "low", source=src))
        evs[-1].rating_sst_f = e.get("rating_sst_f")
    cus = []
    for u in d["condensing_units"]:
        rows = list(u["sst_f"])
        low = u["temp"] == "low"
        rate = -20.0 if low else 25.0
        cols = list(d["ambient_f"])
        cu = CondensingUnit(u["model"], u["hp"], low, _table(rows, cols, u["capacity_btuh"], rate, 95.0), rate,
                            u["w_in"], u["d_in"], u["h_in"], u["weight_lb"], u["fans"], source=src)
        cu.sst_rows, cu.grid, cu.elec = rows, [list(r) for r in u["capacity_btuh"]], dict(u.get("electrical") or {})
        cus.append(cu)
    return evs, cus, list(d["ambient_f"]), src


EVAPORATORS = _evaps()


class CondensingUnit(object):
    """Air-cooled condensing unit. Capacity (Btuh) at the rating SST and 95 F ambient; derated 1 %/F above."""

    def __init__(self, model, hp, low_temp, btuh_rated, sst_rated, w_in, d_in, h_in, weight_lb, fans,
                 source=TYP):
        self.model = model
        self.hp = hp
        self.low_temp = low_temp
        self.btuh_rated = float(btuh_rated)
        self.sst_rated = sst_rated
        self.w_in, self.d_in, self.h_in = w_in, d_in, h_in
        self.weight_lb = weight_lb
        self.fans = fans
        self.source = source
        # clearances, inches (TYP manufacturer minimums)
        self.clear_service_in = 36.0
        self.clear_sides_in = 24.0
        self.clear_discharge_in = 48.0

        self.sst_rows = None            # capacity table: SST rows (F) by AMBIENT_F columns, Btu/h
        self.grid = None
        self.elec = {}                  # {voltage key: {"rla", "lra", "fan_fla", "mca", "mop"}}

    def capacity(self, sst_f, ambient_f):
        """Capacity at sst_f / ambient_f, read from the capacity table between its rows and columns (straight on
        past its edges). Without a table: about 2 %/F of SST and 1 %/F of ambient above 95 F (TYP)."""
        if self.grid:
            return max(0.0, _table(self.sst_rows, AMBIENT_F, self.grid, sst_f, ambient_f))
        k = 1.0 + 0.02 * (sst_f - self.sst_rated)
        k *= 1.0 - 0.01 * max(0.0, ambient_f - 95.0)
        return max(0.0, self.btuh_rated * k)

    def lra(self, voltage_key):
        return (self.elec.get(voltage_key) or {}).get("lra")

    def electrical(self, voltage_key):
        """(rla, fan_fla, mca, mocp) at a voltage key in VOLTAGES: the table's, else TYP scaling by HP."""
        e = self.elec.get(voltage_key)
        if e:
            return e["rla"], e["fan_fla"], e["mca"], int(e["mop"])
        v = VOLTAGES[voltage_key]
        rla = round(self.hp * v.rla_per_hp, 1)
        fan = round(self.fans * v.cu_fan_fla, 1)
        mca = round(1.25 * rla + fan, 1)
        mocp = std_ocpd_down(2.25 * rla + fan)
        mocp = max(mocp, std_ocpd_up(mca))
        return rla, fan, mca, mocp


class Voltage(object):
    def __init__(self, key, label, volts, phase, rla_per_hp, cu_fan_fla):
        self.key, self.label, self.volts, self.phase = key, label, volts, phase
        self.rla_per_hp = rla_per_hp       # compressor RLA per HP (TYP)
        self.cu_fan_fla = cu_fan_fla       # condenser fan FLA each (TYP)

    @property
    def poles(self):
        return 3 if self.phase == 3 else 2


VOLTAGES = {
    "208-230/1": Voltage("208-230/1", u"208-230 V 1-phase", 208.0, 1, 5.8, 1.1),
    "208-230/3": Voltage("208-230/3", u"208-230 V 3-phase", 208.0, 3, 3.6, 1.1),
    "460/3": Voltage("460/3", u"460 V 3-phase", 460.0, 3, 1.8, 0.6),
}
VOLTAGE_ORDER = ("208-230/3", "208-230/1", "460/3")
DEFAULT_VOLTAGE = "208-230/3"


def _cus():
    out = []
    med = [(0.75, 6000, 1), (1.0, 8500, 1), (1.5, 12000, 1), (2.0, 16000, 1), (3.0, 23000, 1), (4.0, 30000, 2),
           (5.0, 37000, 2), (6.0, 44000, 2), (7.5, 54000, 2)]
    low = [(1.5, 5500, 1), (2.0, 7000, 1), (3.0, 10500, 1), (4.0, 14000, 2), (5.0, 17500, 2), (6.0, 21000, 2),
           (7.5, 26000, 2), (10.0, 34000, 2)]
    for hp, cap, fans in med:
        w = 30 if fans == 1 else 48
        out.append(CondensingUnit(u"CU-M{0:03d} ({1} HP, med temp)".format(int(hp * 10), _hp_txt(hp)), hp, False,
                                  cap, 25.0, w + 6 * (hp > 2), 22 + 2 * (hp > 3), 20 + 4 * (hp > 1.5),
                                  int(120 + 45 * hp), fans))
    for hp, cap, fans in low:
        w = 30 if fans == 1 else 48
        out.append(CondensingUnit(u"CU-L{0:03d} ({1} HP, low temp)".format(int(hp * 10), _hp_txt(hp)), hp, True,
                                  cap, -20.0, w + 6 * (hp > 2), 22 + 2 * (hp > 3), 20 + 4 * (hp > 1.5),
                                  int(130 + 45 * hp), fans))
    return out


def _hp_txt(hp):
    if abs(hp - 0.75) < 1e-6:
        return u"3/4"
    if abs(hp - round(hp)) < 1e-6:
        return u"{0}".format(int(round(hp)))
    return u"{0:g}".format(hp)


CONDENSING_UNITS = _cus()
EQUIPMENT_SOURCE = TYP
AMBIENT_F = [90, 95, 100, 105, 110, 115]
try:                                            # the table; the built-in typical lists above stay as the fallback
    EVAPORATORS, CONDENSING_UNITS, AMBIENT_F, EQUIPMENT_SOURCE = load_equipment()
except Exception:
    pass

# ---------------------------------------------------------------------------
# Lighting and other electrical items (TYP)
# ---------------------------------------------------------------------------
BOX_LIGHT_LUMENS = 4000.0       # 4 ft vapor-tight LED
BOX_LIGHT_W = 30.0
DOOR_LIGHT_W = 20.0             # vertical LED strip per mullion
LIGHT_CU = 0.60                 # coefficient of utilization, small white box
LIGHT_LLF = 0.80                # light-loss factor
MIN_FC_AT_30IN = 10.0           # Food Code 6-303.11(A)(1)
DOOR_HEATER_W = {"cooler": 46.0, "freezer": 184.0}     # display-door frame / glass anti-sweat heaters per door
ENTRY_DOOR_HEATER_W = {"cooler": 0.0, "freezer": 60.0}  # entry-door frame heater
RECEPTACLE_VA = 180.0           # NEC 220.14(I)
MIN_SHELF_BOTTOM_IN = 6.0       # Food Code 3-305.11(A)(3)
MIN_AISLE_IN = 36.0
EVAP_BACK_CLEAR_IN = 12.0       # behind a unit cooler (TYP)

# ---------------------------------------------------------------------------
# NEC tables
# ---------------------------------------------------------------------------
STD_OCPD = [15, 20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 90, 100, 110, 125, 150, 175, 200, 225, 250, 300, 350, 400]
# 310.16, copper, 75 C column: (AWG / kcmil, ampacity)
CU_75C = [("14", 20), ("12", 25), ("10", 35), ("8", 50), ("6", 65), ("4", 85), ("3", 100), ("2", 115),
          ("1", 130), ("1/0", 150), ("2/0", 175), ("3/0", 200), ("4/0", 230), ("250", 255), ("300", 285),
          ("350", 310), ("500", 380)]
SMALL_CONDUCTOR_MAX_OCPD = {"14": 15, "12": 20, "10": 30}   # 240.4(D) (not for HACR circuits, 240.4(G))


# Refrigerant line sizes, copper OD in inches: (up to Btu/h, OD). TYP, up to 75 ft; one size up beyond.
SUCTION_OD = {
    False: [(7000.0, 0.625), (16000.0, 0.875), (32000.0, 1.125), (54000.0, 1.375), (90000.0, 1.625)],     # cooler
    True: [(5000.0, 0.625), (8000.0, 0.875), (15000.0, 1.125), (27000.0, 1.375), (45000.0, 1.625)],       # freezer
}
LIQUID_OD = [(18000.0, 0.375), (42000.0, 0.5), (90000.0, 0.625)]
ACR_OD = [0.375, 0.5, 0.625, 0.875, 1.125, 1.375, 1.625, 2.125]
LONG_RUN_FT = 75.0
CONDENSATE_NOMINAL_IN = 0.75

# Glass display door frame: the vendor table door_frames.json (one entry per vendor; 'default' is used). Adding a
# vendor is a change to that file, not to the code. The door size in the list is the leaf; the leaves stand
# DOOR_GAP_IN apart, so the opening in the cooler wall is doors x (leaf + DOOR_GAP_IN) wide and leaf +
# DOOR_HEAD_SILL_IN high.
class DoorFrame(object):
    """One vendor's frame, from door_frames.json."""

    def __init__(self, d):
        self.key, self.name, self.source = d["key"], d.get("name") or d["key"], d.get("source") or u""
        self.gap_in = float(d["gap_mm"]) / 25.4
        self.head_sill_in = float(d["head_sill_mm"]) / 25.4
        self.mullion_in = float(d["mullion_in"])
        self.jamb_in = float(d["jamb_in"])
        self.flange_in = float(d.get("flange_mm") or 0.0) / 25.4
        self.type_suffix = d.get("type_suffix") or u""


def load_door_frames(path=None):
    """(frames by key, the default key) from the vendor table."""
    import io
    import json
    import os
    path = path or os.path.join(os.path.dirname(os.path.abspath(__file__)), "door_frames.json")
    with io.open(path, encoding="utf-8") as fh:
        data = json.load(fh)
    frames = dict((v["key"], DoorFrame(v)) for v in data["vendors"])
    return frames, data.get("default") or data["vendors"][0]["key"]


DOOR_FRAMES, DOOR_FRAME_KEY = load_door_frames()
DOOR_FRAME = DOOR_FRAMES[DOOR_FRAME_KEY]
DOOR_GAP_IN = DOOR_FRAME.gap_in             # between two door leaves, and half of it at each end
DOOR_HEAD_SILL_IN = DOOR_FRAME.head_sill_in     # opening height over the leaf height: frame head and sill
DOOR_MULLION_IN = DOOR_FRAME.mullion_in     # frame and door rails seen between the glass of two doors
DOOR_JAMB_IN = DOOR_FRAME.jamb_in           # ... and at each end, at the head and at the sill
DOOR_FLANGE_IN = DOOR_FRAME.flange_in       # the frame's flange over the wall face, all round (tip to tip)


def door_pitch_in(leaf_w_in):
    """Centre to centre of two display doors."""
    return leaf_w_in + DOOR_GAP_IN


def door_opening_in(doors, leaf_w_in, leaf_h_in):
    """(width, height) of the opening in the cooler wall for a frame of `doors` doors."""
    return doors * door_pitch_in(leaf_w_in), leaf_h_in + DOOR_HEAD_SILL_IN


# Space around the box in a room (inches): preferred, and the least the codes allow
WALL_GAP_IN = 0.0               # air between the box and the room walls (TYP)
PATH_MIN_IN = 36.0              # accessible route (ADA 403.5.1)
FRONT_MIN_IN = 44.0             # aisle in front of the glass doors; preferred: door leaf + 36" to pass an open door
ENTRY_PREF_IN = 60.0            # front approach, pull side of the entry door (ADA 404.2.4.1)
ENTRY_MIN_IN = 44.0             # landing in the direction of travel (IBC 1010.1.5)
ENTRY_SPACE_W_IN = 60.0         # along the wall at the entry door: 36" door, 18" at the latch
NEIGHBOR_MIN_IN = 44.0          # least width left in the next room when a wall moves into it (IBC 1020.3 corridor)
DRAIN_OUTLET_IN = 2.0           # drain outlet above the bottom of a unit cooler


# Family type names of the equipment (equipment_family.py makes them, asbuilt.py reads them back)
def unit_cooler_type_name(e):
    return e.model.replace(u"(", u"").replace(u")", u"").strip()


def condensing_unit_type_name(cu, voltage_key):
    return u"{0} {1}".format(cu.model.replace(u"(", u"").replace(u")", u"").replace(u",", u"").strip(),
                             voltage_key.replace(u"/", u"V-") + u"ph")


def std_ocpd_down(amps):
    """Largest standard OCPD rating <= amps (minimum 15)."""
    best = STD_OCPD[0]
    for s in STD_OCPD:
        if s <= amps + 1e-9:
            best = s
    return best


def std_ocpd_up(amps):
    """Smallest standard OCPD rating >= amps."""
    for s in STD_OCPD:
        if s >= amps - 1e-9:
            return s
    return STD_OCPD[-1]


def conductor_for(amps, max_ocpd=None):
    """Smallest copper 75 C conductor with ampacity >= amps (and, for non-HACR circuits, allowed on max_ocpd)."""
    for awg, amp in CU_75C:
        if amp + 1e-9 < amps:
            continue
        if max_ocpd is not None and awg in SMALL_CONDUCTOR_MAX_OCPD and SMALL_CONDUCTOR_MAX_OCPD[awg] < max_ocpd:
            continue
        return awg
    return CU_75C[-1][0]


def fmt_awg(awg):
    if "/" in awg:
        return u"{0} AWG".format(awg)
    if int(awg) >= 250:
        return u"{0} kcmil".format(awg)
    return u"#{0} AWG".format(awg)
