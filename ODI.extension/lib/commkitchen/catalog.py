# -*- coding: utf-8 -*-
"""Commercial kitchen catalog: equipment, code reference values and formatting. Pure Python, inches.

Sizes are typical published values for compact convenience-store kitchens (7-Eleven / Laredo Taco, QT
Kitchens, Casey's): 15-1/2" fryers, 24"/36" griddles, True T-23 / T-49 reach-ins (27" / 54" wide, ~30" deep),
ice maker on bin, 3-compartment sink with 18"x18" bowls and two 18" drainboards, 17"x15" hand sink, 24"x24"
mop basin, wall-hung gas tankless water heater. Code values that are set locally (hand sink distance,
splash guard, aisle) are settings, with the usual value as default - confirm with the AHJ / health
department.
"""
import math
import re

# ---------------------------------------------------------------------------
# Code reference values (defaults; most are user settings in the window)
# ---------------------------------------------------------------------------
HOOD_OVERHANG = 6.0          # IMC 507.12 (2021): canopy overhangs 6" min beyond the appliance top on open sides
HOOD_BOTTOM = 78.0           # 6'-6" AFF hood front lip (listed-hood practice; front lip <= 4 ft above cook surface)
HOOD_HEIGHT = 24.0           # canopy box height
HOOD_DEPTH = 48.0            # wall canopy depth (30" appliances + 6" overhang + front lip margin)
HOOD_SIZES = (48.0, 72.0, 96.0, 120.0, 144.0, 168.0, 192.0, 216.0, 240.0)   # 4 ft and up, 2 ft steps
HOOD_FINISH_EXT = 18.0       # stainless wall finish past each hood end (and on a corner return)

# IMC 507.13 (2021) Table: cfm per linear ft of hood, wall-mounted canopy
EXHAUST_CFM_PER_FT = {"light": 200.0, "medium": 300.0, "heavy": 400.0, "extra": 550.0}
DUTY_ORDER = ("light", "medium", "heavy", "extra")
DUCT_V_MIN = 500.0           # IMC 506.3.4 / NFPA 96 8.2: 500 fpm min in grease duct
DUCT_V_MAX = 2500.0          # NFPA 96 8.2.1.1 (older editions) upper design limit
DUCT_V_DESIGN = 1500.0       # typical design velocity
# Exhaust units (typical practice, the user's rule): one fan and hood collar per 2,500-3,000 cfm. A hood that needs
# more is split into equal units, each with its own collar, grease duct and upblast fan. Each grease duct is the
# smallest round size at 2,000 fpm or less (1,500-2,500 fpm design range; 500 fpm minimum, IMC 506.3.4).
FAN_CFM_MAX = 3000.0
FAN_CFM_TYPICAL = (2500.0, 3000.0)
DUCT_V_TARGET = 2000.0
DUCT_DIAS = (10.0, 12.0, 14.0, 16.0, 18.0, 20.0, 22.0, 24.0, 26.0, 28.0)
HOOD_FAMILY = u"ODI - CK Type I Hood"
FAN_FAMILY = u"ODI - CK Upblast Exhaust Fan"


def exhaust_units(cfm):
    """How many exhaust units (fan + collar + duct) a hood's cfm takes: 3,000 cfm each at most."""
    return max(1, int(math.ceil(cfm / FAN_CFM_MAX - 1e-9))) if cfm else 1


def grease_duct(cfm):
    """Round grease duct (in) for one unit's cfm: the smallest at DUCT_V_TARGET fpm or less."""
    for d in DUCT_DIAS:
        if cfm / (math.pi * (d / 24.0) ** 2) <= DUCT_V_TARGET + 1e-6:
            return d
    return DUCT_DIAS[-1]


def collar_spacing(hood_len, n):
    """Collar to collar (in) on a hood of n units: the hood in n equal parts, a collar in the middle of each. The family
    is built that long (n x spacing), so its collars stay where they are drawn."""
    if n < 2:
        return 0.0
    return round(hood_len / float(n), 2)


def collar_offsets(n, spacing):
    """Collars along the hood from its middle (in)."""
    return [(k - (n - 1) / 2.0) * spacing for k in range(n)]


def hood_family(n, neck, spacing=0.0):
    """The generated hood for n exhaust units with neck-inch collars (n > 1: built n x spacing long)."""
    if n < 2:
        return u"{0} {1:.0f}in".format(HOOD_FAMILY, neck)
    return u"{0} {1}x{2:.0f}in {3:g}in apart".format(HOOD_FAMILY, n, neck, round(spacing, 2))


def fan_family(neck):
    return u"{0} {1:.0f}in".format(FAN_FAMILY, neck)


def parse_exhaust_family(name):
    """('hood', n, neck, spacing) / ('fan', 1, neck, 0) for a generated variant's name, else None."""
    m = re.match(u"^" + re.escape(HOOD_FAMILY) + u" (?:(\\d+)x)?(\\d+)in(?: ([\\d.]+)in apart)?$", name or u"")
    if m:
        return ("hood", int(m.group(1) or 1), float(m.group(2)), float(m.group(3) or 0))
    m = re.match(u"^" + re.escape(FAN_FAMILY) + u" (\\d+)in$", name or u"")
    if m:
        return ("fan", 1, float(m.group(1)), 0.0)
    return None
MUA_FRACTION = 0.85          # IMC 508.1: makeup air ~ equal to exhaust; 80-90 % dedicated MUA, rest transferred
MUA_DIFFUSER_CFM = 600.0     # per 24"x24" perforated MUA diffuser at low throw
MUA_MIN_FROM_HOOD = 72.0     # keep MUA supply 6 ft+ from the hood edge so it does not disturb capture (practice)

FRYER_FLAME_GAP = 16.0       # NFPA 96 12.1.2.3: 16" fryer to surface flame, or 8" high steel baffle

AISLE_MIN = 36.0             # one-sided walkway minimum (practice / OSHA egress)
AISLE_WORK = 42.0            # single-cook work aisle (default)
WORK_WIDTH = 24.0            # standing width a worker needs in front of an item

HANDSINK_MAX_DIST = 240.0    # 20 ft to every food station (local health dept; 20-25 ft typical; FDA 5-204.11)
SPLASH_TRIGGER = 18.0        # FDA 5-203.11 practice: hand sink within 18" of food / warewashing -> splash guard
SINK_GAP = 12.0              # cleaning sinks to cooking, prep and refrigeration (FDA 3-305.11), or a splash guard
ENTRY_REACH = 96.0           # the first hand sink: this close to the way in, or to the prep table
ELL_LEG = 60.0              # an L is worth bending when each wing goes this far past the other
SPLASH_HEIGHT = 12.0         # guard height above rim (6" min typical, local)

PULL_MIN = 120.0             # IFC 904.13.1.1 / CMC 513.5: manual actuation 10 ft - 20 ft from the hood,
PULL_MAX = 240.0             #   in the path of egress (NFPA 96 10.5: location acceptable to the AHJ)
K_EXT_MAX = 360.0            # NFPA 10 6.6.2 / IFC 906.4: Class K within 30 ft travel of the cooking appliances

INDIRECT_MAX = 48.0          # practice: receptor within 4 ft of the fixture (IPC 802.2.2: indirect pipe 15 ft max)
WH_DRAIN_MAX = 72.0          # T&P relief to an indirect receptor (IPC 504.6) - floor sink close to the heater
LOW_ITEM = 12.0              # floor basins this low do not block a wall-hung unit's service space
WH_CLEAR = 30.0              # 30" x 30" working space in front of the water heater (IFGC 306 / maker)
DOOR_LEAF = 36.0
DOOR_JAMB = 4.0

# Hot water (Food Code 5-202.12 hand sinks 100 F min; 4-501.19 wash 110 F min; IPC 416.5 ASSE 1070 <= 110 F)
INLET_F = 50.0
SETPOINT_F = 140.0
TANKLESS_BTU = 199000.0
TANKLESS_EFF = 0.95

# Gravity grease interceptor (GGI), precast concrete, buried outside the building.
# DFU of the fixtures that drain to it: IPC Table 709.1 (fixtures listed), Table 709.2 (by trap / outlet size),
# IPC 709.4 (an indirect receptor carries the DFU of what discharges to it, not less than its own value).
# IPC 1003.3 does not tabulate GGI capacity; the DFU -> gallons table most AHJs use is UPC Table 1014.3.6.
# Confirm with the AHJ / sewer district - many set their own minimum (GI_MIN_GAL).
GGI_DFU_TABLE = ((8, 500), (21, 750), (35, 1000), (90, 1250), (172, 1500), (216, 2000), (307, 2500),
                 (342, 3000), (428, 4000), (576, 5000), (720, 7500), (2112, 10000), (2640, 15000))
GI_MIN_GAL = 500
# Typical precast outside dimensions (W along the building, L away from it, H), inches - check the maker's.
GGI_DIMS = {500: (54, 84, 66), 750: (60, 96, 72), 1000: (66, 108, 72), 1250: (72, 114, 78), 1500: (72, 126, 84),
            2000: (84, 132, 84), 2500: (90, 144, 90), 3000: (96, 156, 96), 4000: (102, 180, 96),
            5000: (108, 204, 102), 7500: (120, 240, 108), 10000: (132, 276, 114), 15000: (144, 336, 120)}
GGI_GAP = 60.0               # tank face 5 ft from the building (footing / excavation clearance)
GGI_INLET_DROP = 3.0         # outlet invert 3" below the inlet invert (typical precast)
IC_GAP = 36.0                # inspection / sampling chamber this far past the interceptor's outlet face

# Sanitary: IPC 704.1 slope (1/4" per ft below 3", 1/8" per ft 3" and up), IPC 906.1 trap arm length,
# IPC 912 combination waste and vent (floor sinks / floor drains), IPC 708 cleanouts.
SAN_COVER = 12.0             # invert of the highest under-slab pipe below the floor
PLUG_MAX_KW = 10.0           # above this equipment is wired direct (no cord and plug)
AIR_GAP_MIN = 1.0            # IPC 802.3.1: 2 x pipe dia, 1" min, above the receptor flood rim

# Domestic water: WSFU (IPC Table E103.3(2), public / restaurant) and demand (Table E103.3(3), flush tank).
WSFU = {"hand_sink": (1.5, 1.5, 2.0), "three_comp": (3.0, 3.0, 4.0), "prep_sink": (1.5, 1.5, 2.0),
        "dump_sink": (1.5, 1.5, 2.0), "mop_sink": (2.25, 2.25, 3.0), "ice": (0.5, 0.0, 0.5)}
WSFU_GPM = ((1, 3.0), (2, 5.0), (3, 6.5), (4, 8.0), (5, 9.4), (6, 10.7), (8, 12.8), (10, 14.6), (12, 16.0),
            (14, 17.0), (16, 18.0), (18, 18.8), (20, 19.6), (25, 21.5), (30, 23.3), (40, 26.3), (50, 29.1))
COPPER_ID = ((0.375, 0.430), (0.5, 0.545), (0.75, 0.785), (1.0, 1.025), (1.25, 1.265), (1.5, 1.505), (2.0, 1.985))
V_COLD, V_HOT = 8.0, 5.0     # fps design limits (copper, practice / CDA)

# Gas: IFGC Table 402.4(2) - Schedule 40 steel, < 2 psi, 0.5" w.c. drop, 0.60 SG; cfh by length (ft).
GAS_BTU_PER_CF = 1000.0
GAS_SIZES = (0.5, 0.75, 1.0, 1.25, 1.5, 2.0)
GAS_TABLE = ((10, (172, 360, 678, 1390, 2090, 4020)), (20, (118, 247, 466, 957, 1430, 2760)),
             (30, (95, 199, 374, 768, 1150, 2220)), (40, (81, 170, 320, 657, 985, 1900)),
             (50, (72, 151, 284, 583, 873, 1680)), (60, (65, 137, 257, 528, 791, 1520)),
             (80, (56, 117, 220, 452, 677, 1300)), (100, (50, 104, 195, 400, 600, 1160)),
             (125, (44, 92, 173, 355, 532, 1020)), (150, (40, 83, 157, 322, 482, 928)))
GAS_METER_FT = 25.0          # meter to the kitchen wall (setting)

# Roof / mechanical
ROOF_ABOVE_CEILING = 72.0    # roof deck above the ceiling: room for the duct and pipe layers (setting: roof height)
FAN_CURB = 18.0              # fan curb; discharge 40" above the roof (IMC 506.3.13.1)
INTAKE_SEP = 120.0           # IMC 501.3.1 / NFPA 96 7.8.2: exhaust outlet 10 ft from air intakes
HOOD_SP = 0.625              # in. w.c. across a listed baffle-filter hood at rated cfm (typical)

# Cooling (ASHRAE Fundamentals ch. 18 method, simplified): sensible / latent Btu/h
PEOPLE_GAIN = (275.0, 475.0)       # per person, light bench / kitchen work
HOODED_RADIANT = {"fryer": 0.015, "griddle24": 0.04, "griddle36": 0.04, "charbroil24": 0.06, "hotplate12": 0.05, "range36": 0.05,
                  "pizza_conv": 0.15, "fry_dump": 0.30}   # share of a hooded appliance's input reaching the room
HOODED_RADIANT_DEFAULT = 0.03
UNHOODED_SENS = {"ventless": 0.30, "hot_hold": 0.35, "fry_dump": 0.4, "food_display48": 0.5, "prep_table48": 0.9,
                 "reachin_ref1": 0.9, "reachin_ref2": 0.9, "reachin_frz1": 0.9, "reachin_frz2": 0.9, "ice": 1.5}
ENVELOPE_BTU_SF = 10.0              # roof / exterior wall allowance
COOL_DT = 20.0                      # supply air 20 F below room
SUP_DIFF_CFM = 650.0                # 24x24 louvered 4-way, 14" neck (~610 fpm), NC 30
RET_GRILLE_CFM = 1000.0             # 24x24 return grille at ~400 fpm face velocity
RTU_TONS = (2.0, 3.0, 4.0, 5.0, 6.0, 7.5, 8.5, 10.0, 12.5, 15.0)

# Lighting: FDA Food Code 6-303.11 - 50 fc where food is prepared, 20 fc at handwashing / warewashing
FOOD_FC = 50.0
TROFFER_LM = 5000.0
TROFFER_W = 40.0
LIGHT_CU, LIGHT_LLF = 0.65, 0.85

# ---------------------------------------------------------------------------
# Equipment
# ---------------------------------------------------------------------------
FLOOR, WALL, WALLHIGH, CEILING, EXTERIOR, HOOD, UNDER, INFLOOR, ATTACH, BURIED, ROOF = (
    "floor", "wall", "wallhigh", "ceiling", "exterior", "hood", "under", "infloor", "attach", "buried", "roof")


class Equip(object):
    """One equipment type.

    mount      floor (stands on the floor, against a wall) | wall (wall-hung, floor-level body) |
               wallhigh (wall device above work surfaces) | ceiling | exterior (outside the door) |
               hood | under (under another item: grease interceptor) | infloor (floor sink)
    hood       'required' (grease / smoke producing: IMC 507.2), 'allowed', 'no'
    duty       IMC 507.13 duty class when under the hood
    station    food station: every one must have a hand sink within the set distance
    indirect   drains through an air gap to a floor sink (IPC 802)
    hw_gpm     hot water flow while in use (tankless sizing)
    """

    def __init__(self, key, label, family, cat, w, d, h, mount=FLOOR, z0=0.0, short=None, hood="no", duty=None,
                 open_flame=False, fryer=False, station=False, indirect=False, drain=None, cw=None, hw=None,
                 gas=0.0, kw=0.0, hw_gpm=0.0, cold=False, corner_ok=False, swing=0.0, rgb=(148, 163, 184),
                 wall_pref="auto", ref="", desc="", work=True, **extra):
        self.key, self.Label, self.family, self.cat = key, label, family, cat
        self.w, self.d, self.h = float(w), float(d), float(h)
        self.mount, self.z0 = mount, float(z0)
        self.short = short or key.upper()
        self.hood, self.duty, self.open_flame, self.fryer = hood, duty, open_flame, fryer
        self.station, self.indirect = station, indirect
        self.drain, self.cw, self.hw = drain, cw, hw
        self.gas, self.kw, self.hw_gpm = float(gas), float(kw), float(hw_gpm)
        self.cold, self.corner_ok, self.swing = cold, corner_ok, float(swing)
        self.rgb, self.wall_pref, self.ref, self.desc = rgb, wall_pref, ref, desc
        self.work = work            # needs a work / access aisle in front
        for k, v in extra.items():
            setattr(self, k, v)

    @property
    def Key(self):
        return self.key


HOT_RGB = (239, 68, 68)
COLD_RGB = (59, 130, 246)
WASH_RGB = (20, 184, 166)
SERV_RGB = (168, 85, 247)
DRY_RGB = (161, 98, 7)
FIRE_RGB = (220, 38, 38)

_E = [
    # --- hot line (under the Type I hood) -------------------------------------------------
    Equip("fryer", u"Fryer, gas 40-50 lb (15-1/2\")", "ODI - CK Fryer 15", "specialty", 15.5, 30.5, 46.0,
          short=u"FRY", hood="required", duty="medium", fryer=True, station=True, gas=105000.0, rgb=HOT_RGB,
          ref=u"IMC 507.2 Type I hood; NFPA 96 12.1.2.3 (16\" from surface flames)"),
    Equip("griddle24", u"Griddle 24\" on equipment stand", "ODI - CK Griddle 24", "specialty", 24.0, 30.0, 40.0,
          short=u"GRD", hood="required", duty="medium", station=True, gas=60000.0, rgb=HOT_RGB,
          ref=u"IMC 507.2; medium duty (IMC 202)"),
    Equip("griddle36", u"Griddle 36\" on equipment stand", "ODI - CK Griddle 36", "specialty", 36.0, 30.0, 40.0,
          short=u"GRD", hood="required", duty="medium", station=True, gas=90000.0, rgb=HOT_RGB,
          ref=u"IMC 507.2; medium duty (IMC 202)"),
    Equip("charbroil24", u"Charbroiler 24\" (gas, under-fired)", "ODI - CK Charbroiler 24", "specialty", 24.0, 30.0,
          40.0, short=u"CHB", hood="required", duty="heavy", open_flame=True, station=True, gas=80000.0, rgb=HOT_RGB,
          ref=u"IMC 507.2; heavy duty (IMC 202) - sets the hood to 400 cfm/ft"),
    Equip("hotplate12", u"Hot plate 2-burner 12\" (open burners)", "ODI - CK Hot Plate 12", "specialty", 12.0, 30.0,
          40.0, short=u"HP", hood="required", duty="medium", open_flame=True, station=True, gas=50000.0,
          rgb=HOT_RGB, ref=u"IMC 507.2; open burners - 16\" or baffle from fryers (NFPA 96 12.1.2.3)"),
    Equip("range36", u"Range 36\", 6 open burners, oven base (gas)", "ODI - CK Range 36 6-Burner", "specialty", 36.0,
          32.0, 40.0, short=u"RNG", hood="required", duty="medium", open_flame=True, station=True, gas=215000.0,
          rgb=HOT_RGB, ref=u"IMC 507.2; medium duty (IMC 202); 16\" or baffle from fryers (NFPA 96 12.1.2.3)"),
    Equip("pizza_conv", u"Conveyor pizza oven, countertop 32\" (on stand)", "ODI - CK Conveyor Oven 32", "specialty",
          32.0, 30.0, 58.0, short=u"PZ", hood="required", duty="medium", station=True, kw=13.0, rgb=HOT_RGB,
          ref=u"IMC 202: conveyor pizza ovens are medium duty"),
    Equip("fry_dump", u"Fry dump / holding station 15\"", "ODI - CK Fry Dump Station 15", "specialty", 15.0, 30.0,
          40.0, short=u"DMP", hood="allowed", station=True, kw=1.5, rgb=(249, 115, 22),
          ref=u"Heat lamp holding; no grease vapor - may sit under or beside the hood"),
    Equip("baffle", u"Steel baffle 8\" above the fryer (fryer next to open flames)", "ODI - CK Fryer Baffle",
          "specialty", 1.0, 30.0, 54.0, mount=ATTACH, short=u"B", rgb=(71, 85, 105),
          ref=u"NFPA 96 12.1.2.3: steel baffle 8\" high between a fryer and surface flames closer than 16\"",
          work=False),
    # --- hood ----------------------------------------------------------------------------
    Equip("hood", u"Type I wall canopy hood with UL 300 wet-chemical suppression", "ODI - CK Type I Hood", "mech",
          96.0, HOOD_DEPTH, HOOD_BOTTOM + HOOD_HEIGHT, mount=HOOD, z0=HOOD_BOTTOM, short=u"HOOD", rgb=(71, 85, 105),
          ref=u"IMC 507; NFPA 96; NFPA 17A / UL 300", work=False),
    Equip("ansul", u"Hood suppression system cabinet (wet chemical, UL 300)", "ODI - CK Suppression Cabinet",
          "firealarm", 12.0, 8.0, 90.0, mount=WALLHIGH, z0=60.0, short=u"SUP", rgb=FIRE_RGB,
          ref=u"NFPA 17A; NFPA 96 10.1; automatic gas / electric shutoff (NFPA 96 10.4)", work=False),
    # --- cold / prep ----------------------------------------------------------------------
    Equip("prep_table48", u"Refrigerated sandwich prep table 48\"", "ODI - CK Prep Table Refrigerated 48",
          "specialty", 48.0, 30.0, 43.0, short=u"PREP", station=True, cold=True, kw=0.5, rgb=COLD_RGB,
          ref=u"Food prep station: hand sink within reach (FDA 5-204.11)"),
    Equip("worktable48", u"Stainless work table 48\" x 30\"", "ODI - CK Work Table 48", "specialty", 48.0, 30.0, 36.0,
          short=u"WT", station=True, rgb=(148, 163, 184), ref=u"Food prep station"),
    Equip("ventless", u"Rapid-cook oven, ventless (UL 710B) on 30\" stand", "ODI - CK Ventless Oven 30", "specialty",
          30.0, 30.0, 58.0, short=u"OVN", hood="allowed", station=True, kw=6.0, rgb=(249, 115, 22),
          ref=u"UL 710B / KNLZ listed recirculating: no Type I hood when the AHJ accepts the listing (IMC 507.1)"),
    Equip("hot_hold", u"Heated holding cabinet, half-size", "ODI - CK Holding Cabinet", "specialty", 23.0, 31.0, 40.0,
          short=u"HHC", station=True, kw=1.5, rgb=(249, 115, 22), ref=u"Hot holding 135 F min (FDA 3-501.16)"),
    Equip("reachin_ref1", u"Reach-in refrigerator 1-door (27\")", "ODI - CK Reach-In Refrigerator 1D", "specialty",
          27.0, 30.0, 83.0, short=u"REF", cold=True, kw=0.4, swing=24.0, rgb=COLD_RGB,
          ref=u"True T-23 class; keep away from the hood (heat)"),
    Equip("reachin_ref2", u"Reach-in refrigerator 2-door (54\")", "ODI - CK Reach-In Refrigerator 2D", "specialty",
          54.0, 30.0, 83.0, short=u"REF", cold=True, kw=0.6, swing=26.0, rgb=COLD_RGB,
          ref=u"True T-49 class; keep away from the hood (heat)"),
    Equip("reachin_frz1", u"Reach-in freezer 1-door (27\")", "ODI - CK Reach-In Freezer 1D", "specialty", 27.0, 30.0,
          83.0, short=u"FRZ", cold=True, kw=0.8, swing=24.0, rgb=(37, 99, 235),
          ref=u"True T-23F class; keep away from the hood (heat)"),
    Equip("reachin_frz2", u"Reach-in freezer 2-door (54\")", "ODI - CK Reach-In Freezer 2D", "specialty", 54.0, 30.0,
          83.0, short=u"FRZ", cold=True, kw=1.2, swing=26.0, rgb=(37, 99, 235),
          ref=u"True T-49F class; keep away from the hood (heat)"),
    Equip("ice", u"Ice machine on bin (30\", air-cooled)", "ODI - CK Ice Machine 30", "specialty", 30.0, 34.0, 80.0,
          short=u"ICE", cold=True, indirect=True, drain=0.75, cw=0.375, kw=1.2, rgb=(14, 165, 233),
          ref=u"IPC 802.1.1: indirect waste with air gap to a floor sink; FDA 5-402.11"),
    Equip("shelving", u"Dry storage shelving 48\" x 24\"", "ODI - CK Shelving 48", "specialty", 48.0, 24.0, 74.0,
          short=u"SHLF", rgb=DRY_RGB, ref=u"Store food 6\" min above the floor (FDA 3-305.11)"),
    Equip("food_display48", u"Food display counter 48\" (heated / refrigerated, sneeze guard)", "ODI - CK Food Display 48",
          "specialty", 48.0, 30.0, 52.0, short=u"DISP", station=True, kw=1.5, rgb=(217, 119, 6),
          ref=u"FDA 3-306.11 food guard; open / counter side toward the store"),
    # --- warewashing / plumbing -------------------------------------------------------------
    Equip("three_comp", u"3-compartment sink, 18\"x18\" bowls, two 18\" drainboards", "ODI - CK 3-Compartment Sink",
          "plumbing", 90.0, 24.0, 44.0, short=u"3-COMP", indirect=True, drain=2.0, cw=0.5, hw=0.5, hw_gpm=2.2,
          rgb=WASH_RGB, bowl=18.0, bowl_depth=12.0, bowls=3, drainboard=18.0,
          bowl_drain=1.5,
          ref=u"FDA 4-301.12 (largest utensil), 4-301.13 (drainboards), 4-501.19 (110 F wash); each bowl drains "
              u"separately to the floor sink with an air gap (IPC 802.3.1); grease interceptor IPC 1003.3.1"),
    Equip("dry_shelf", u"Wall shelf for utensil drying, 72\" x 14\" (above the 3-compartment sink)",
          "ODI - CK Drying Shelf 72", "specialty", 72.0, 14.0, 62.0, mount=ATTACH, z0=52.0, short=u"DRY", rgb=WASH_RGB,
          ref=u"FDA 4-901.11 air drying, 4-301.13 drainboards / racks; slatted, 8\"+ above the faucet", work=False),
    Equip("prep_sink", u"Prep sink 1-compartment 18\"x18\" with 18\" drainboard", "ODI - CK Prep Sink", "plumbing",
          38.0, 24.0, 44.0, short=u"PS", indirect=True, drain=1.5, cw=0.5, hw=0.5, hw_gpm=1.5, station=True,
          rgb=WASH_RGB, bowl=18.0, bowl_depth=12.0, bowls=1, drainboard=18.0,
          ref=u"Food prep sink: indirect waste (IPC 802.1.2; FDA 5-402.11)"),
    Equip("dump_sink", u"Dump sink 1-compartment 18\"x18\"", "ODI - CK Dump Sink", "plumbing", 24.0, 24.0, 44.0,
          short=u"DS", indirect=True, drain=1.5, cw=0.5, hw=0.5, hw_gpm=1.0, rgb=WASH_RGB, bowl=18.0,
          bowl_depth=12.0, bowls=1, drainboard=0.0, ref=u"Beverage / liquid dump: indirect waste (local health)"),
    Equip("hand_sink", u"Hand sink, wall-hung 17\"x15\" (soap, towels, sign)", "ODI - CK Hand Sink", "plumbing",
          17.0, 15.0, 34.0, mount=WALL, short=u"HS", drain=1.5, cw=0.5, hw=0.5, hw_gpm=0.5, rgb=(16, 185, 129),
          ref=u"FDA 5-202.12 (100 F min, mixing valve), 5-203.11, 5-204.11 (accessible, convenient), 6-301.11/12/14"),
    Equip("mop_sink", u"Mop basin 24\"x24\" floor-mounted (service sink)", "ODI - CK Mop Sink", "plumbing",
          24.0, 24.0, 10.0, short=u"MS", drain=3.0, cw=0.5, hw=0.5, hw_gpm=2.5, corner_ok=True, rgb=SERV_RGB,
          ref=u"FDA 5-203.13 service sink; hose connection vacuum breaker (ASSE 1011)"),
    Equip("water_heater", u"Tankless water heater, gas 199,000 Btu/h, condensing (wall-hung above the mop sink)",
          "ODI - CK Tankless Water Heater", "mech", 18.0, 10.0, 84.0, mount=WALLHIGH, z0=56.0, short=u"WH",
          gas=TANKLESS_BTU, rgb=SERV_RGB,
          ref=u"IPC 501 / IFGC; relief and condensate to the mop sink (IPC 504.6, IMC 307.2); ASSE 1070 mixing to "
              u"hand sinks (IPC 416.5); sediment trap (IFGC 408.4)", work=False),
    Equip("grease_int", u"Gravity grease interceptor, precast concrete, buried outside", "ODI - CK Grease Interceptor",
          "plumbing", 54.0, 84.0, 66.0, mount=BURIED, short=u"GGI", rgb=(120, 113, 108),
          ref=u"IPC 1003.3 / 1003.3.1; DFU per IPC 709; capacity per UPC Table 1014.3.6 (AHJ)", work=False),
    Equip("insp_chamber", u"Inspection / sampling chamber, precast 24\" (after the interceptor)",
          "ODI - CK Inspection Chamber", "plumbing", 30.0, 30.0, 48.0, mount=BURIED, short=u"IC", rgb=(120, 113, 108),
          ref=u"Sample port on the interceptor outlet before other waste joins (local FOG / pretreatment ordinance, "
              u"AHJ); access to the building sewer (IPC 708.1)", work=False),
    Equip("floor_sink", u"Floor sink 12\"x12\" pan type, 8\" deep, half grate", "ODI - CK Floor Sink 12x12", "plumbing",
          12.0, 12.0, 0.0, mount=INFLOOR, short=u"FS", drain=3.0, rgb=(30, 41, 59),
          ref=u"IPC 802.4 receptor; trap primer (IPC 1002.4)", work=False),
    # --- fire / life safety -----------------------------------------------------------------
    Equip("pull_station", u"Hood manual pull station", "ODI - CK Hood Pull Station", "firealarm", 5.0, 3.0, 50.0,
          mount=WALLHIGH, z0=44.0, short=u"MP", rgb=FIRE_RGB,
          ref=u"IFC 904.13.1.1: 10-20 ft from the hood in the path of egress; ADA 308 (48\" max)", work=False),
    Equip("k_ext", u"Class K fire extinguisher 6 L on bracket", "ODI - CK Class K Extinguisher", "firealarm", 8.0, 8.0,
          52.0, mount=WALLHIGH, z0=30.0, short=u"K", rgb=FIRE_RGB,
          ref=u"NFPA 10 6.6.2 / IFC 906.4: within 30 ft of the cooking appliances; top 5 ft max (NFPA 10 6.1.3.8)",
          work=False),
    Equip("horn_strobe", u"Fire alarm horn / strobe", "ODI - CK Horn Strobe", "firealarm", 6.0, 3.0, 86.0,
          mount=WALLHIGH, z0=80.0, short=u"HS/FA", rgb=FIRE_RGB,
          ref=u"NFPA 72 18.5.5: lens 80\"-96\" AFF; suppression actuation alarms the building (IFC 904.3.5)", work=False),
    Equip("fuel_shutoff", u"Fuel / power cut-off and manual reset (gas valve + shunt trip under the hood)",
          "ODI - CK Fuel Shutoff Reset", "firealarm", 6.0, 3.0, 50.0, mount=WALLHIGH, z0=44.0, short=u"CUT", rgb=FIRE_RGB,
          ref=u"NFPA 96 10.4: suppression shuts off gas and power to everything it protects; manual reset", work=False),
    Equip("hood_switch", u"Hood fan / light switch", "ODI - CK Hood Switch", "elec", 5.0, 2.0, 50.0,
          mount=WALLHIGH, z0=44.0, short=u"SF", rgb=(234, 179, 8),
          ref=u"IMC 507.1 / 508.1.1: fan interlocked with makeup air and the appliances; NEC 404.8 (6'-7\" max)", work=False),
    Equip("light_switch", u"Light switch, at the door", "ODI - CK Light Switch", "elec", 3.0, 2.0, 50.0,
          mount=WALLHIGH, z0=44.0, short=u"S", rgb=(234, 179, 8),
          ref=u"IECC C405.2 lighting control at the entrance; NEC 404.8; ADA 308 (48\" max)", work=False),
    Equip("ss_panel", u"Stainless steel wall finish at the hood", "ODI - CK Stainless Wall Panel", "generic", 96.0, 0.25,
          80.0, mount=ATTACH, z0=4.0, short=u"SS", rgb=(148, 163, 184),
          ref=u"FDA 6-201.11 smooth, cleanable; noncombustible wall at the hood (IMC 507.9)", work=False),
    Equip("heat_det", u"Heat detector, fixed temperature / rate of rise", "ODI - CK Heat Detector", "firealarm", 6.0,
          6.0, 2.0, mount=CEILING, short=u"HD", rgb=FIRE_RGB,
          ref=u"NFPA 72 17.6: heat (not smoke) detection in cooking areas", work=False),
    Equip("mua", u"Makeup air diffuser 24\"x24\" perforated", "ODI - CK MUA Diffuser 24x24", "airterm", 24.0, 24.0,
          3.0, mount=CEILING, short=u"MUA", rgb=(14, 165, 233),
          ref=u"IMC 508.1: makeup air ~ equal to exhaust; low velocity, away from the hood", work=False),
    # --- cooling, lighting, power ------------------------------------------------------------
    Equip("sup_diff", u"Supply diffuser 24\"x24\" louvered (cooling)", "ODI - CK Supply Diffuser 24x24", "airterm",
          24.0, 24.0, 3.0, mount=CEILING, short=u"SD", rgb=(56, 189, 248),
          ref=u"Kitchen cooling from the rooftop unit (IMC 403 ventilation, ASHRAE 62.1)", work=False),
    Equip("ret_grille", u"Return grille 24\"x24\" (cooling)", "ODI - CK Return Grille 24x24", "airterm",
          24.0, 24.0, 3.0, mount=CEILING, short=u"RG", rgb=(148, 163, 184),
          ref=u"Return kept away from the hood (do not compete with the exhaust)", work=False),
    Equip("light", u"LED troffer 2x4, gasketed, sealed lens (food zone)", "ODI - CK LED Troffer 2x4", "light",
          48.0, 24.0, 5.0, mount=CEILING, short=u"LT", kw=TROFFER_W / 1000.0, rgb=(250, 204, 21),
          ref=u"FDA 6-303.11 (50 fc prep), 6-202.11 (shielded lamps); NSF / IP65 lens", work=False),
    Equip("recept", u"Receptacle, GFCI (equipment)", "ODI - CK Receptacle GFCI", "elec", 3.0, 2.0, 5.0,
          mount=ATTACH, short=u"GFCI", rgb=(234, 179, 8),
          ref=u"NEC 210.8(B)(2): GFCI in commercial kitchens; NEC 422 appliance circuits", work=False),
    Equip("disconnect", u"Disconnect switch (hard-wired equipment)", "ODI - CK Disconnect", "elec", 6.0, 4.0, 66.0,
          mount=ATTACH, z0=56.0, short=u"DSC", rgb=(202, 138, 4),
          ref=u"NEC 422.31: disconnecting means in sight of the appliance; dedicated branch circuit", work=False),
    Equip("exh_fan", u"Upblast grease exhaust fan on curb (UL 762)", "ODI - CK Upblast Exhaust Fan", "mech",
          36.0, 36.0, 40.0, mount=ROOF, short=u"EF", rgb=(71, 85, 105),
          ref=u"IMC 506.5 / NFPA 96 ch. 8: hinged curb, 40\" above roof, 10 ft from intakes", work=False),
    Equip("mua_unit", u"Makeup air unit, rooftop, gas-fired, interlocked with the exhaust fan", "ODI - CK Makeup Air Unit",
          "mech", 40.0, 84.0, 42.0, mount=ROOF, short=u"MAU", rgb=(14, 165, 233),
          ref=u"IMC 508.1 / 508.1.1 (interlock, tempered); intake 10 ft from exhaust (IMC 501.3.1)", work=False),
    Equip("rtu", u"Rooftop unit, packaged cooling (kitchen)", "ODI - CK Rooftop Unit", "mech", 48.0, 74.0, 40.0,
          mount=ROOF, short=u"RTU", rgb=(56, 189, 248),
          ref=u"Cooling load per ASHRAE Fundamentals ch. 18 (estimate); OA intake 10 ft from exhaust", work=False),
]

EQUIP = dict((e.key, e) for e in _E)
HOT_KEYS = ("fryer", "griddle24", "griddle36", "range36", "charbroil24", "hotplate12", "pizza_conv", "fry_dump")
LINE_KEYS = ("prep_table48", "worktable48", "ventless", "hot_hold", "reachin_ref1", "reachin_ref2", "reachin_frz1",
             "reachin_frz2", "ice", "shelving", "food_display48", "three_comp", "prep_sink", "dump_sink", "hand_sink", "mop_sink")

# Drainage fixture units of what drains to the grease interceptor / sanitary (IPC Table 709.1 / 709.2).
DFU = {"three_comp": 2.0, "prep_sink": 2.0, "dump_sink": 2.0, "ice": 1.0, "hand_sink": 1.0, "mop_sink": 3.0,
       "floor_sink": 2.0, "water_heater": 0.0}
DFU_NOTE = {"three_comp": u"sink, per 1-1/2\" bowl outlet (709.2)", "prep_sink": u"sink (709.1)",
            "dump_sink": u"sink (709.1)", "ice": u"3/4\" indirect (709.2)", "hand_sink": u"lavatory (709.1)",
            "mop_sink": u"service sink (709.1)", "floor_sink": u"floor drain / receptor (709.1, 709.4)",
            "water_heater": u"relief - not counted"}
for _k, _e in EQUIP.items():                  # per drain outlet; a prepared family / the ODI DFU parameter overrides it
    _e.dfu = DFU.get(_k)

# Cleaning: one group, the mop sink at its outer end, the dump sink (then a prep sink) on the side of the kitchen.
CLEAN_KEYS = ("mop_sink", "three_comp", "dump_sink")        # what must not splash on the rest
CLEAN_GROUP = ("mop_sink", "three_comp", "dump_sink", "prep_sink")
PREP_KEYS = ("prep_table48", "worktable48")

# Where an item goes when its wall is "auto", first choice first. The hood wall is always 'back'; the first prep table
# is opposite the cook line.
DEFAULT_WALL = {
    "prep_table48": "front", "worktable48": "front", "ventless": "back", "hot_hold": "back",
    "three_comp": "front", "prep_sink": "front", "dump_sink": "front", "hand_sink": "front", "mop_sink": "front",
    "reachin_ref1": "back", "reachin_ref2": "back", "reachin_frz1": "back", "reachin_frz2": "back",
    "ice": "back", "shelving": "right",
}

# Default kitchen: two fryers, a 36" griddle, a six-burner range (the griddle keeps the fryers 16"+ from the open
# burners, so no baffle); then everything else, to be unticked or changed.
DEFAULT_HOT = ["fryer", "fryer", "griddle36", "range36"]
DEFAULT_LINE = [("prep_table48", 1, "auto"), ("ventless", 1, "auto"), ("three_comp", 1, "auto"),
                ("dump_sink", 1, "auto"), ("mop_sink", 1, "auto"), ("hand_sink", 1, "auto"), ("reachin_ref1", 1, "auto"),
                ("reachin_frz1", 1, "auto"), ("ice", 1, "auto")]

# Keyword recognition of families that are not ODI's (Kitchen Check): first match wins.
KEYWORDS = [
    ("hood", ("type i hood", "kitchen hood", "exhaust hood", "canopy hood", " hood")),
    ("ansul", ("ansul", "suppression", "wet chemical")),
    ("fryer", ("fryer",)),
    ("fry_dump", ("dump station", "fry dump", "holding station")),
    ("charbroil24", ("charbroil", "broiler")),
    ("griddle36", ("griddle 36", "griddle - 36", "36\" griddle")),
    ("griddle24", ("griddle", "flat top", "flattop")),
    ("hotplate12", ("hot plate", "hotplate")),
    ("range36", ("range", "6 burner", "six burner", "6-burner")),
    ("pizza_conv", ("conveyor", "pizza oven")),
    ("ventless", ("ventless", "turbochef", "merrychef", "rapid cook", "speed oven", "oven")),
    ("hot_hold", ("holding cabinet", "warmer", "hot hold")),
    ("three_comp", ("3 comp", "3-comp", "three comp", "3 compartment", "three-compartment", "pot sink")),
    ("prep_sink", ("prep sink", "food prep sink", "vegetable sink")),
    ("dump_sink", ("dump sink", "dipper")),
    ("hand_sink", ("hand sink", "handsink", "hand wash", "lavatory")),
    ("mop_sink", ("mop", "service sink", "janitor")),
    ("floor_sink", ("floor sink", "floor drain", "trench")),
    ("grease_int", ("grease interceptor", "grease trap")),
    ("water_heater", ("water heater", "tankless")),
    ("ice", ("ice machine", "ice maker", "icemaker", "ice")),
    ("reachin_frz2", ("2 door freezer", "2-door freezer", "two door freezer", "t-49f")),
    ("reachin_frz1", ("freezer",)),
    ("reachin_ref2", ("2 door refrigerator", "2-door refrigerator", "two door refrigerator", "t-49")),
    ("reachin_ref1", ("refrigerator", "reach-in", "reach in", "cooler")),
    ("prep_table48", ("sandwich", "prep table", "pizza prep", "make table")),
    ("worktable48", ("work table", "worktable", "table")),
    ("dry_shelf", ("drying shelf",)),
    ("shelving", ("shelving", "shelf", "rack")),
    ("pull_station", ("pull station", "manual release", "remote pull")),
    ("k_ext", ("class k", "extinguisher")),
    ("horn_strobe", ("horn", "strobe")),
    ("heat_det", ("heat detector",)),
    ("food_display48", ("food display", "display case", "sneeze")),
    ("ss_panel", ("stainless wall", "stainless steel panel", "wall panel")),
    ("hood_switch", ("hood switch", "fan switch")),
    ("light_switch", ("light switch", "lighting switch", "wall switch", "single pole")),
    ("fuel_shutoff", ("shutoff", "shunt trip", "gas reset")),
    ("disconnect", ("disconnect",)),
    ("mua_unit", ("makeup air unit", "make-up air unit", "mau")),
    ("mua", ("makeup air", "make-up air", "mua")),
    ("exh_fan", ("exhaust fan", "upblast")),
    ("rtu", ("rooftop unit", "rtu")),
    ("sup_diff", ("supply diffuser", "supply grille")),
    ("ret_grille", ("return grille", "return register")),
    ("light", ("troffer", "light fixture")),
    ("recept", ("receptacle", "gfci")),
]


def bowl_width(eq, w=None):
    """Bowl width of a sink `w` long: a 3-compartment sink longer than the catalog's has wider bowls between its
    drainboards (the family and the floor sinks under it agree)."""
    n = int(getattr(eq, "bowls", 1) or 1)
    b = float(getattr(eq, "bowl", 0.0) or 0.0)
    if eq.key == "three_comp" and w:
        b = max(b, (float(w) - 2.0 * float(getattr(eq, "drainboard", 0.0) or 0.0)) / n)
    return b


def ggi_size(dfu, min_gal=GI_MIN_GAL):
    """Gallons for `dfu` (UPC Table 1014.3.6), not less than min_gal."""
    gal = GGI_DFU_TABLE[-1][1]
    for lim, g in GGI_DFU_TABLE:
        if dfu <= lim + 1e-9:
            gal = g
            break
    return max(gal, int(min_gal or 0))


def ggi_dims(gal):
    best = None
    for g in sorted(GGI_DIMS):
        if g >= gal:
            best = g
            break
    return GGI_DIMS[best or max(GGI_DIMS)]


def ggi_family(gal):
    return u"ODI - CK Grease Interceptor {0} gal".format(int(gal))


def wsfu_gpm(wsfu):
    """Demand gpm for a WSFU load (IPC Table E103.3(3), flush tank, interpolated)."""
    t = WSFU_GPM
    if wsfu <= 0:
        return 0.0
    if wsfu <= t[0][0]:
        return t[0][1] * wsfu / t[0][0]
    for (a, ga), (b, gb) in zip(t, t[1:]):
        if wsfu <= b:
            return ga + (gb - ga) * (wsfu - a) / float(b - a)
    return t[-1][1]


def copper_size(gpm, vmax, min_size=0.5):
    for nom, idia in COPPER_ID:
        if nom < min_size - 1e-9:
            continue
        cap = vmax * idia * idia * 2.448
        if gpm <= cap + 1e-9:
            return nom
    return COPPER_ID[-1][0]


def gas_size(cfh, length_ft, min_size=0.5):
    """Smallest pipe (IFGC Table 402.4(2)) for cfh at the longest length (next length up)."""
    row = GAS_TABLE[-1][1]
    for L, caps in GAS_TABLE:
        if length_ft <= L + 1e-9:
            row = caps
            break
    for nom, cap in zip(GAS_SIZES, row):
        if nom >= min_size - 1e-9 and cfh <= cap + 1e-9:
            return nom
    return GAS_SIZES[-1]


def recognize(name):
    """Catalog key for a family / type name (ODI family names first, then keywords). None if unknown."""
    low = (name or u"").lower()
    for e in _E:
        if e.family.lower() in low:
            return e.key
    for key, words in KEYWORDS:
        for w in words:
            if w in low:
                return key
    return None


# ---------------------------------------------------------------------------
# Formatting
# ---------------------------------------------------------------------------
def fmt_ft_in(inches):
    """Format inches as 7'-6 1/2" (nearest 1/8")."""
    if inches is None:
        return "-"
    neg = inches < 0
    v = abs(inches)
    eighths = int(round(v * 8.0))
    ft = eighths // 96
    rem = eighths - ft * 96
    whole = rem // 8
    frac = rem - whole * 8
    frac_s = ""
    if frac:
        num, den = frac, 8
        while num % 2 == 0:
            num //= 2
            den //= 2
        frac_s = " {0}/{1}".format(num, den)
    s = "{0}'-{1}{2}\"".format(ft, whole, frac_s)
    return "-" + s if neg else s


def parse_ft_in(text, bare="ft"):
    """Inches from 7'-4", 7' 4", 88", 7.5', 7 4 (feet inches) or a bare number in `bare` units. None if not a length."""
    import re
    t = (text or u"").strip().replace(u"’", "'").replace(u"”", '"').replace("''", '"')
    if not t:
        return None
    num = r"(\d+(?:\.\d*)?|\.\d+)"
    frac = r"(?:\s*[- ]?\s*(\d+)\s*/\s*(\d+))?"

    def val(n, a=None, b=None):
        v = float(n)
        if a and b and float(b) != 0:
            v += float(a) / float(b)
        return v
    m = re.match(r"^" + num + r"\s*'\s*-?\s*(?:" + num + frac + r"\s*\"?)?$", t)
    if m:
        return float(m.group(1)) * 12.0 + (val(m.group(2), m.group(3), m.group(4)) if m.group(2) else 0.0)
    m = re.match(r"^" + num + frac + r"\s*\"$", t)
    if m:
        return val(m.group(1), m.group(2), m.group(3))
    m = re.match(r"^(\d+)\s+" + num + frac + r"$", t)
    if m:
        return float(m.group(1)) * 12.0 + val(m.group(2), m.group(3), m.group(4))
    m = re.match(r"^" + num + r"$", t)
    if m:
        return float(m.group(1)) * (12.0 if bare == "ft" else 1.0)
    return None


def fmt_pipe(d):
    """Format a pipe diameter in inches as 1-1/2", 3/4", 2"."""
    if d is None:
        return "-"
    whole = int(d)
    frac = d - whole
    names = {0.25: "1/4", 0.375: "3/8", 0.5: "1/2", 0.75: "3/4"}
    fs = None
    for k, n in names.items():
        if abs(frac - k) < 1e-6:
            fs = n
    if abs(frac) < 1e-6:
        return '{0}"'.format(whole)
    if fs is None:
        return '{0:.2f}"'.format(d)
    if whole == 0:
        return '{0}"'.format(fs)
    return '{0}-{1}"'.format(whole, fs)
