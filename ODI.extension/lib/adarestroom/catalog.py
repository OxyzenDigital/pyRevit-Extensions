# -*- coding: utf-8 -*-
"""Fixture, accessory and finish catalog with ADA / IPC / IMC reference values.

All dimensions are in INCHES. References:
    ADA  = 2010 ADA Standards for Accessible Design
    IPC  = International Plumbing Code (2021)
    IMC  = International Mechanical Code (2021)
    IBC  = International Building Code (2021)
Values marked "typ." are common design values; verify against the local code
and the manufacturer's cut sheet before issuing drawings.
"""

# ---------------------------------------------------------------------------
# ADA dimensional rules (inches)
# ---------------------------------------------------------------------------
TURNING_DIAMETER = 60.0             # ADA 304.3.1 circular turning space
WC_CL_MIN, WC_CL_MAX = 16.0, 18.0   # ADA 604.2 WC centerline from side wall
WC_CLEAR_WIDTH = 60.0               # ADA 604.3.1 measured from side wall
WC_CLEAR_DEPTH = 56.0               # ADA 604.3.1 measured from rear wall
WC_SEAT_MIN, WC_SEAT_MAX = 17.0, 19.0  # ADA 604.4
CFS_WIDTH, CFS_DEPTH = 30.0, 48.0   # ADA 305.3 clear floor space
LAV_RIM_MAX = 34.0                  # ADA 606.3
LAV_KNEE_MIN = 27.0                 # ADA 306.3.3 knee clearance height
LAV_CFS_UNDER = 17.0                # ADA 306.2.3 / 306.3.3 CFS extends under lav
URINAL_RIM_MAX = 17.0               # ADA 605.2
URINAL_DEPTH_MIN = 13.5             # ADA 605.2 rim projection
GRAB_TOP_MIN, GRAB_TOP_MAX = 33.0, 36.0   # ADA 609.4
GRAB_WALL_GAP = 1.5                 # ADA 609.3 space between bar and wall
GRAB_BELOW_CLEAR = 1.5              # ADA 609.3 projecting objects below bar
GRAB_ABOVE_CLEAR = 12.0             # ADA 609.3 projecting objects above bar
SIDE_BAR_LEN = 42.0                 # ADA 604.5.1
SIDE_BAR_START_MAX = 12.0           # ADA 604.5.1 max from rear wall
SIDE_BAR_END_MIN = 54.0             # ADA 604.5.1 min extent from rear wall
REAR_BAR_LEN = 36.0                 # ADA 604.5.2
REAR_BAR_WALL_SIDE = 12.0           # ADA 604.5.2 past CL toward side wall
REAR_BAR_OPEN_SIDE = 24.0           # ADA 604.5.2 past CL toward open side
TP_FRONT_MIN, TP_FRONT_MAX = 7.0, 9.0   # ADA 604.7 in front of WC to dispenser CL
TP_OUTLET_MIN, TP_OUTLET_MAX = 15.0, 48.0  # ADA 604.7
MIRROR_OVER_LAV_MAX = 40.0          # ADA 603.3 bottom of reflecting surface
MIRROR_OTHER_MAX = 35.0             # ADA 603.3 (not over lav)
REACH_HIGH = 48.0                   # ADA 308.2.1 unobstructed forward reach
REACH_LOW = 15.0                    # ADA 308.2.1
REACH_OVER_LAV = 44.0               # ADA 308.2.2 reach over 20"-25" obstruction
FLUSH_CONTROL_MAX = 44.0            # ADA 604.6 / 308
MIRROR_DOOR_MARGIN = 12.0           # privacy: mirror kept this far beyond the door jambs, seen across the room
DOOR_HEAD = 84.0                    # door 80" + head trim: wall above is usable (exit sign, emergency light)
BABY_SIDE_GAP = 6.0                 # wall kept clear each side of the baby changing station
BABY_DRYER_GAP = 18.0               # hand dryer: never above, 18" min to the side (air blast / noise at the infant)
BABY_ZONE_TOP = 80.0                # nothing mounted above the station below this height
EMERGENCY_AREA_SF = 300.0           # IBC 1008.3.3: emergency illumination in public toilet rooms > 300 sf
PROTRUSION_MAX = 4.0                # ADA 307.2 objects 27"-80" AFF
KNEE_MIN = 27.0                     # ADA 307.2 / 306.3: below this an object is on the floor space
TOE_REACH = 17.0                    # ADA 306.2.3: toe space counts 6" past the 11" knee depth at 9" AFF
HEADROOM = 80.0                     # ADA 307.4 vertical clearance
SWITCH_LATCH_MAX = 18.0             # ODI: light switch within 18" of the door latch edge
SWITCH_LATCH_OFFSET = 6.0           # ODI: switch near edge this far from the latch edge (clear of the trim)
DOOR_CLEAR_MIN = 32.0               # ADA 404.2.3
DOOR_STOP_ALLOWANCE = 3.0           # leaf width minus clear opening (typ.)
PULL_DEPTH, PULL_LATCH = 60.0, 18.0  # ADA 404.2.4.1 front approach, pull side
PUSH_DEPTH, PUSH_LATCH = 48.0, 12.0  # ADA 404.2.4.1 front approach, push side (closer + latch)
FIXTURE_SIDE_MIN = 15.0             # IPC 405.3.1: fixture CL to a side wall / obstruction
FIXTURE_CC_MIN = 30.0               # IPC 405.3.1: fixture CL to CL
HINGE_RETURN = 4.0                  # wall return beside the hinge jamb (typ.)
HINGE_OFF_MIN, HINGE_OFF_MAX = 2.0, 36.0   # range of the hinge-side offset option
LEAF_HANDLE_GAP = 4.0               # ODI: open leaf to a folded station behind it (lever handle + stop)
LEAF_ALCOVE = 24.0                  # hinge offset from which the wall beside the open leaf is ordinary wall
CORRIDOR_WIDTH = 60.0               # default corridor clear width outside the door
EGRESS_WIDTH_MIN = 44.0             # IBC 1020.2 corridor width (occupant load > 49; 36" below)
DOOR_PROJECTION_MAX = 7.0           # IBC 1005.7.1: open door may reduce the required width by 7" max
WORK_SURFACE_MIN, WORK_SURFACE_MAX = 28.0, 34.0  # ADA 902.3 (baby changing)
SIGN_TACTILE_MIN, SIGN_TACTILE_MAX = 48.0, 60.0  # ADA 703.4.1 baseline heights
SIGN_LATCH_OFFSET = 9.0             # ADA 703.4.2 18"x18" CFS centred on sign, beyond swing


REVISION = [0]                      # goes up when your standard families change the sizes (standards.py)


class Option(object):
    """Bindable catalog option: Label + arbitrary attributes."""

    def __init__(self, key, label, **kwargs):
        self.Key = key
        self.Label = label
        for k, v in kwargs.items():
            setattr(self, k, v)

    def __repr__(self):
        return "<Option {0}>".format(self.Key)

    def __str__(self):
        return self.Label


def by_key(options, key, default=None):
    for o in options:
        if o.Key == key:
            return o
    return default if default is not None else (options[0] if options else None)


# ---------------------------------------------------------------------------
# Plumbing fixtures
#   width/depth: plan footprint; depth = projection from finished wall
#   dfu: drainage fixture units (IPC Table 709.1, public)
#   wsfu_c / wsfu_h / wsfu: water supply fixture units (IPC Table E103.3(2), public)
#   trap/drain/vent: inches (IPC 709.1, 906.2); cw/hw: branch supply (IPC 604.5)
#   psi: minimum flow pressure at the fixture (IPC Table 604.3, typ.)
#   flush_valve: True if flushometer valve (changes demand curve)
# ---------------------------------------------------------------------------
WATER_CLOSETS = [
    Option("wc_floor_tank", u'Floor-mounted, tank type, elongated (17"-19" seat)',
           family="ODI - ADA Water Closet - Floor Tank",
           width=20.0, depth=30.0, seat=17.5, flush_h=36.0, rough_in=12.0, wall_hung=False,
           dfu=4, trap=3.0, drain=3.0, vent=2.0, cw=0.5, hw=None,
           wsfu_c=5.0, wsfu_h=0.0, wsfu=5.0, psi=20.0, flush_valve=False),
    Option("wc_wall_valve", u'Wall-hung, flush valve, elongated (17"-19" seat)',
           family="ODI - ADA Water Closet - Wall Hung",
           width=15.0, depth=27.0, seat=17.5, flush_h=40.0, rough_in=None, wall_hung=True,
           dfu=4, trap=3.0, drain=3.0, vent=2.0, cw=1.0, hw=None,
           wsfu_c=10.0, wsfu_h=0.0, wsfu=10.0, psi=25.0, flush_valve=True),
]

LAVATORIES = [
    Option("lav_wall", u'Wall-hung lavatory 20"x18" (rim 34" max)',
           family="ODI - ADA Lavatory - Wall Hung",
           width=20.0, depth=18.0, rim=34.0, knee=29.0,
           dfu=1, trap=1.25, drain=1.5, vent=1.25, cw=0.5, hw=0.5,
           wsfu_c=1.5, wsfu_h=1.5, wsfu=2.0, psi=8.0, flush_valve=False),
    Option("lav_vanity", u'Vanity counter 36"x22", undermount bowl (rim 34" max)',
           family="ODI - ADA Lavatory - Vanity 36",
           width=36.0, depth=22.0, rim=34.0, knee=29.0,
           dfu=1, trap=1.25, drain=1.5, vent=1.25, cw=0.5, hw=0.5,
           wsfu_c=1.5, wsfu_h=1.5, wsfu=2.0, psi=8.0, flush_valve=False),
]

URINALS = [
    Option("urinal_ada", u'Wall-hung urinal, elongated rim 17" max AFF, flush valve',
           family="ODI - ADA Urinal - Wall Hung",
           width=18.0, depth=15.0, rim=17.0, flush_h=44.0,
           dfu=4, trap=2.0, drain=2.0, vent=1.5, cw=0.75, hw=None,
           wsfu_c=5.0, wsfu_h=0.0, wsfu=5.0, psi=15.0, flush_valve=True),
]

FLOOR_DRAIN = Option("floor_drain", u'Floor drain 2" w/ trap primer',
                     family="ODI - Floor Drain",
                     width=6.0, depth=6.0,
                     dfu=2, trap=2.0, drain=2.0, vent=1.5, cw=None, hw=None,
                     wsfu_c=0.0, wsfu_h=0.0, wsfu=0.0, psi=0.0, flush_valve=False)

# ---------------------------------------------------------------------------
# Accessories (wall mounted unless noted)
#   width: along wall; proj: projection from wall; z0/z1: bottom/top AFF
#   oper: operable part height AFF (reach range check)
# ---------------------------------------------------------------------------
# How far from what they serve accessories may stand (inches past its side; a planning convention, not a code limit)
SOAP_REACH = 12.0
GFCI_REACH = 30.0
WC_REACH = 24.0

ACC = {
    "grab_side": Option("grab_side", u'Side grab bar 42" x 1-1/2" dia.', family="ODI - ADA Grab Bar",
                        width=SIDE_BAR_LEN, proj=GRAB_WALL_GAP + 1.5, top=34.0, dia=1.5),
    "grab_rear": Option("grab_rear", u'Rear grab bar 36" x 1-1/2" dia.', family="ODI - ADA Grab Bar",
                        width=REAR_BAR_LEN, proj=GRAB_WALL_GAP + 1.5, top=34.0, dia=1.5),
    "grab_vert": Option("grab_vert", u'Vertical grab bar 18" (ICC A117.1-2017 604.5.1)',
                        family="ODI - ADA Grab Bar Vertical 18", width=1.5, proj=GRAB_WALL_GAP + 1.5,
                        z0=40.0, z1=58.0, from_rear=40.0),
    "tp": Option("tp", u'Toilet paper dispenser, twin roll (outlet 19" AFF)', family="ODI - Toilet Paper Dispenser",
                 width=11.0, proj=4.0, z0=19.0, z1=26.0, oper=19.0),
    "napkin": Option("napkin", u'Sanitary napkin disposal', family="ODI - Sanitary Napkin Disposal",
                     width=9.0, proj=4.0, z0=12.0, z1=24.0, oper=24.0),
    "seat_cover": Option("seat_cover", u'Seat cover dispenser (top 48" max)', family="ODI - Seat Cover Dispenser",
                         width=16.0, proj=2.0, z0=46.0, z1=57.0, oper=48.0),
    "mirror": Option("mirror", u'Mirror 18"x36" (bottom 40" max over lav)', family="ODI - Mirror 18x36",
                     width=18.0, proj=1.0, z0=39.0, z1=75.0, oper=None),
    "soap": Option("soap", u'Soap dispenser (operable 40" AFF)', family="ODI - Soap Dispenser",
                   width=5.0, proj=4.0, z0=40.0, z1=48.0, oper=40.0),
    "towel": Option("towel", u'Paper towel dispenser, semi-recessed (operable 44" AFF)',
                    family="ODI - Paper Towel Dispenser", width=12.0, proj=4.0, z0=44.0, z1=60.0, oper=44.0),
    "dryer": Option("dryer", u'Hand dryer, 4" max projection (operable 40" AFF)', family="ODI - Hand Dryer",
                    width=12.0, proj=4.0, z0=40.0, z1=52.0, oper=40.0),
    "hook": Option("hook", u'Coat hook (48" max AFF)', family="ODI - Coat Hook",
                   width=2.0, proj=3.0, z0=46.0, z1=48.0, oper=48.0),
    "baby": Option("baby", u'Baby changing station, horizontal (surface 34" AFF)', family="ODI - Baby Changing Station",
                   width=35.0, proj=4.0, proj_open=21.5, z0=34.0 - 20.0, z1=34.0 + 2.0, surface=34.0, oper=48.0),
    "switch": Option("switch", u'Occupancy sensor wall switch (48" max AFF, latch side)',
                     family="ODI - Occupancy Sensor Switch", width=3.0, proj=0.5, z0=42.0, z1=47.0, oper=46.0),
    "gfci": Option("gfci", u'GFCI duplex receptacle near lavatory (44" AFF)', family="ODI - GFCI Receptacle",
                   width=3.0, proj=0.5, z0=40.0, z1=45.0, oper=44.0),
    "sign": Option("sign", u'ADA room sign (tactile 48"-60" AFF, latch side)', family="ODI - ADA Room Sign",
                   width=8.0, proj=0.25, z0=50.0, z1=58.0, oper=None),
    "emergency": Option("emergency", u'Emergency light, battery unit over the door (inside, 86" AFF)',
                        family="ODI - Emergency Light Battery Unit", width=12.0, proj=4.0, z0=86.0, z1=92.0,
                        oper=None),
    "strobe": Option("strobe", u'Fire alarm visual strobe (lens 80"-96" AFF, NFPA 72 18.5.5)',
                     family="ODI - Fire Alarm Visual Strobe", width=5.0, proj=2.5, z0=80.0, z1=85.0, oper=None),
}

# Ceiling air devices (centred on their point; size in plan, height above the ceiling face)
SUPPLY_GRILLE = Option("supply", u'Supply air grille 24"x24" lay-in (8" neck)', family="ODI - Supply Air Grille",
                       width=24.0, length=24.0, height=10.0, neck=8.0)
EXHAUST_FAN = Option("exhaust", u'Ceiling exhaust fan (12"x12" grille, 6" duct)', family="ODI - Exhaust Fan Ceiling",
                     width=12.0, length=12.0, height=8.0, neck=6.0)
OCC_SENSOR_CEILING = Option("occ_ceiling", u'Ceiling occupancy sensor, dual technology (360 deg)',
                            family="ODI - Occupancy Sensor Ceiling", width=4.5, length=4.5, height=1.5)
SUPPLY_RATIO = 0.8          # supply = 80 % of exhaust so the toilet room stays negative (IMC 403.2.1)

# ---------------------------------------------------------------------------
# Finishes
# ---------------------------------------------------------------------------
WALL_FINISHES = [
    Option("tile_full", u'Ceramic tile 1/2" (full height to ceiling)', thickness=0.5, height="ceiling",
           material="ODI - RR Wall Tile, Ceramic 4x12", rgb=(232, 230, 224)),
    Option("tile_48", u'Ceramic tile 1/2" wainscot to 48" AFF', thickness=0.5, height=48.0,
           material="ODI - RR Wall Tile, Ceramic 4x12", rgb=(232, 230, 224)),
    Option("frp_full", u'FRP panel 1/8" (full height)', thickness=0.125, height="ceiling",
           material="ODI - RR FRP Panel", rgb=(245, 245, 240)),
    Option("none", u'None (reference planes only)', thickness=0.0, height=None, material=None, rgb=None),
]

FLOOR_FINISHES = [
    Option("porcelain", u'Porcelain tile 1/2" (12"x24"), slip resistant', thickness=0.5,
           material="ODI - RR Floor Tile, Porcelain 12x24", rgb=(150, 145, 138), grid=(24.0, 12.0)),
    Option("quarry", u'Quarry tile 1/2" (6"x6")', thickness=0.5,
           material=u'ODI - RR Floor Tile, Quarry 6x6', rgb=(165, 110, 95), grid=(6.0, 6.0)),
    Option("epoxy", u'Seamless epoxy 1/4" w/ integral cove', thickness=0.25,
           material="ODI - RR Floor, Epoxy", rgb=(120, 128, 135), grid=None),
    Option("none", u'None', thickness=0.0, material=None, rgb=None, grid=None),
]

CEILINGS = [
    Option("act_2x2", u'ACT 2x2 moisture/mold resistant', material="ODI - RR ACT 2x2 Moisture Resistant",
           rgb=(250, 250, 248), grid=(24.0, 24.0), thickness=0.75),
    Option("gwb", u'Moisture-resistant gypsum board, painted', material="ODI - RR GWB Ceiling, MR Painted",
           rgb=(252, 252, 252), grid=None, thickness=0.625),
    Option("none", u'None', material=None, rgb=None, grid=None, thickness=0.0),
]

CEILING_HEIGHTS = [
    Option("8-0", u"8'-0\"", inches=96.0),
    Option("8-6", u"8'-6\"", inches=102.0),
    Option("9-0", u"9'-0\"", inches=108.0),
    Option("10-0", u"10'-0\"", inches=120.0),
]

DOOR_WIDTHS = [
    Option("36", u'3\'-0" leaf (33" clear)', leaf=36.0),
    Option("34", u'2\'-10" leaf (31" clear: fails 32" min)', leaf=34.0),
    Option("42", u'3\'-6" leaf (39" clear)', leaf=42.0),
]

ROOM_TYPES = [
    Option("unisex", u"Single-user, unisex / family", urinal=False, napkin=True),
    Option("men", u"Single-user, men (with urinal option)", urinal=True, napkin=False),
    Option("women", u"Single-user, women", urinal=False, napkin=True),
]

WET_TOGETHER = 96.0         # planning: wet fixtures up to this much wall apart, edge to edge, are together
WET_FAR = 144.0             # planning: beyond this they are far apart

LAV_POSITIONS = [
    Option("auto", u"Auto (smallest room)"),
    Option("back", u"On the WC's wall"),
    Option("side", u"Opposite side wall, facing the WC"),
]

DOOR_POSITIONS = [
    Option("auto", u"Auto (smallest room)"),
    Option("front_far", u"Front wall, far from WC"),
    Option("front_near", u"Front wall, WC side"),
    Option("side", u"Side wall opposite WC, near front"),
]

CORRIDOR_SIDES = [
    Option("front", u"Along the front wall only", side=False),
    Option("front_side", u"Front wall and the side wall opposite the WC", side=True),
]

# DWV network (dwvmath / dwv): which end of the row the drain main leaves from, and its slope
DWV_OUTLETS = [
    Option("hi", u"Row end (far from the first room's WC corner)"),
    Option("lo", u"Row start (first room's WC corner)"),
]
DWV_SLOPES = [
    Option("q", u"1/4\" per ft (any size)", slope=0.25),
    Option("e", u"1/8\" per ft (3\" and larger, IPC 704.1)", slope=0.125),
]

SWINGS = [
    Option("auto", u"Auto (smallest room)"),
    Option("in", u"In-swing"),
    Option("out", u"Out-swing (into corridor)"),
]

SIZE_MODES = [
    Option("optimum", u"Optimum (smallest compliant room)"),
    Option("fixed", u"Fixed clear size (check / fit)"),
]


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
    """Inches from a length typed the Revit way: 7'-4", 7' 4", 7'4 1/2", 88", 7.5', 7 4 (feet inches),
    or a bare number in `bare` units ('ft' as Revit's ft-in fields, or 'in'). None when it is not a length."""
    import re
    t = (text or u"").strip().replace(u"’", "'").replace(u"”", '"').replace("''", '"')
    if not t:
        return None
    neg = t.startswith("-")
    if neg:
        t = t[1:].strip()
    num = r"(\d+(?:\.\d*)?|\.\d+)"
    frac = r"(?:\s*[- ]?\s*(\d+)\s*/\s*(\d+))?"

    def val(n, a=None, b=None):
        v = float(n)
        if a and b and float(b) != 0:
            v += float(a) / float(b)
        return v
    m = re.match(r"^" + num + r"\s*'\s*-?\s*(?:" + num + frac + r"\s*\"?)?$", t)
    if m:
        ft = float(m.group(1))
        inch = val(m.group(2), m.group(3), m.group(4)) if m.group(2) else 0.0
        return (-1 if neg else 1) * (ft * 12.0 + inch)
    m = re.match(r"^" + num + frac + r'\s*"$', t)
    if m:
        return (-1 if neg else 1) * val(m.group(1), m.group(2), m.group(3))
    m = re.match(r"^(\d+)\s+" + num + frac + r"$", t)          # "7 4" / "7 4 1/2": feet then inches
    if m and bare == "ft":
        return (-1 if neg else 1) * (float(m.group(1)) * 12.0 + val(m.group(2), m.group(3), m.group(4)))
    m = re.match(r"^" + num + frac + r"$", t)
    if m:
        v = val(m.group(1), m.group(2), m.group(3))
        return (-1 if neg else 1) * (v * 12.0 if bare == "ft" else v)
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
