# -*- coding: utf-8 -*-
"""Counter space catalog: store formats, what stands on the counter, casework and code reference values.
Pure Python, inches.

Three kinds of value, marked where they are set:
    Code      a section of a model code or federal rule (2010 ADA Standards, FDA Food Code 2022, 21 CFR 1140)
    Mfr       a typical published size of a fixture: replace with the owner's fixture schedule
    Practice  what convenience stores commonly do. The format table below is practice: the area ranges are the
              NACS store formats, the counts are a starting point and no chain's prototype
"""

import math

from commkitchen.catalog import fmt_ft_in, parse_ft_in  # noqa: F401  (one copy of the formatters)

SOURCE = u"Counter Space"

# ---------------------------------------------------------------------------------------------------------------------
# Code reference values
# ---------------------------------------------------------------------------------------------------------------------
ADA_COUNTER_H = 36.0         # Code: ADA 904.4.1, the accessible portion of a sales counter is 36" high at most
ADA_COUNTER_LEN = 36.0       # Code: ADA 904.4.1, and 36" long at least (parallel approach)
ADA_CFS = (48.0, 30.0)       # Code: ADA 305.3, clear floor space alongside it
ADA_ROUTE = 36.0             # Code: ADA 403.5.1
ADA_TURN = 60.0              # Code: ADA 304.3.1, a wheelchair turns in a 60" circle
ADA_DOOR = 32.0              # Code: ADA 404.2.3, clear width of a door or gate
ADA_REACH_HIGH = 48.0        # Code: ADA 308, a card reader a customer uses
WORK_AREA_SMALL = 1000.0     # Code: ADA 206.2.8 exception 1, sq ft: no common-use route needed inside a smaller one

AISLE_ONE = 36.0             # Practice: one cashier works and turns; nobody passes
AISLE_PASS = 42.0            # Practice: a second person edges past
AISLE_TWO = 48.0             # Practice: two cashiers back to back, one passing with a carton
AISLE_MAX = 60.0             # Practice: past this every sale is two steps to the back bar
QUEUE_PERSON = 24.0          # Practice: one waiting customer along a queue (18" body depth and the space kept)
QUEUE_GOOD = 60.0
SHELF_REACH = 72.0           # Practice: the highest shelf most staff reach without a step
SHELF_MAX = 84.0
HANDOFF_MAX = 30.0           # Practice: goods and change pass across 30" without a stretch
GATE_W = 36.0

REFS = {
    "counter": u"ADA 227.3, 904.4.1",
    "cfs": u"ADA 904.4.1, 305.3",
    "route": u"ADA 403.5.1",
    "turn": u"ADA 304.3.1",
    "work": u"ADA 203.9, 206.2.8",
    "gate": u"ADA 203.9, 404.2.3",
    "reader": u"ADA 707, 308",
    "tobacco": u"21 CFR 1140.16(c)",
    "handsink": u"FDA 5-203.11, 5-204.11",
    "hot": u"FDA 3-501.16",
    "opening": u"FDA 6-202.15",
    "glazing": u"ADA 904.6",
    "ceiling": u"IBC 1208.2",
    "reach": u"ADA 308",
    "circuit": u"NEC 210.19, 210.20, 210.23",
}


# ---------------------------------------------------------------------------------------------------------------------
# Store formats (Practice; the area ranges after the NACS formats)
# ---------------------------------------------------------------------------------------------------------------------
class Format(object):
    """lo <= sales area < hi (sq ft). registers: points of sale at the counter; bins: scratch ticket games on the
    counter; tobacco: 4 ft sections of back bar; queue: clear floor in front of the counter (in)."""

    def __init__(self, key, name, lo, hi, registers, bins, tobacco, queue, aisle):
        self.key, self.name, self.lo, self.hi = key, name, float(lo), float(hi)
        self.registers, self.bins, self.tobacco = registers, bins, tobacco
        self.queue, self.aisle = float(queue), float(aisle)

    @property
    def range_text(self):
        if self.lo <= 0.0:
            return u"under {0:,.0f} sq ft".format(self.hi)
        if self.hi >= 1e8:
            return u"over {0:,.0f} sq ft".format(self.lo)
        return u"{0:,.0f} to {1:,.0f} sq ft".format(self.lo, self.hi)


FORMATS = (
    Format("kiosk", u"Kiosk", 0, 800, 1, 8, 1, 60, 36),
    Format("mini", u"Mini", 800, 1500, 1, 12, 2, 60, 42),
    Format("limited", u"Limited selection", 1500, 2400, 2, 16, 2, 60, 48),
    Format("traditional", u"Traditional", 2400, 2800, 2, 24, 3, 72, 48),
    Format("expanded", u"Expanded", 2800, 4000, 3, 32, 4, 72, 48),
    Format("hyper", u"Hyper", 4000, 5000, 3, 40, 4, 84, 48),
    Format("travel", u"Travel center", 5000, 1e9, 4, 48, 5, 96, 48),
)


def format_for(area_sf):
    a = max(float(area_sf or 0.0), 0.0)
    for f in FORMATS:
        if f.lo <= a < f.hi:
            return f
    return FORMATS[-1]


# ---------------------------------------------------------------------------------------------------------------------
# The counter in pieces (Practice, from the fixture sizes below)
# ---------------------------------------------------------------------------------------------------------------------
POS_W = 24.0                 # a register: screen, scanner, cash drawer below, the card reader on the customers' side
LAND_W = 24.0                # where the customer sets the goods down, beside it
FOOD_W = 42.0                # a 36" heated case and air at its sides
DISPLAY_W = 24.0             # clear counter for impulse displays, between registers
TERMINAL_W = 18.0            # the lottery terminal and its printer
BIN_W, BIN_TIERS = 4.5, 4    # a scratch ticket dispenser; they stand in tiers stepping up to the back
UNIT_WIDTHS = (24.0, 14.0, 12.0)      # Mfr: acrylic (plexiglass) counter merchandisers and ticket cabinets come about
                                      # 12, 14 and 24 in wide, with shelves or tiers in them
UNIT_COLS = {24.0: 5, 14.0: 3, 12.0: 2}       # dispensers side by side in a ticket cabinet of that width
UNIT_GAP = 1.0
DEPTHS = (24.0, 27.0, 30.0, 33.0, 36.0)       # Practice: counter depths, the smallest a register fits on to the
                                              # deepest goods still pass across (30 in is the usual)
LEDGE_H, LEDGE_D = 42.0, 6.0          # Practice: the raised ledge on the customers' side at a register: it screens the
                                      # cash drawer and the screen, and carries the card reader
BIN_TIER_D, BIN_TIER_H = 3.5, 5.0
TOBACCO_W = 48.0             # Mfr: back bar tobacco fixtures come 2, 3 and 4 ft wide, 14" to 18" deep
PACK_W, SHELF_PITCH = 2.25, 6.0       # a pack facing; shelf to shelf
SINK_BOWL_DROP, FAUCET_H = 5.0, 8.0          # Mfr: a drop-in hand sink's bowl below the top; its faucet above
SLAT_SHELF_D, SLAT_PITCH = 12.0, 12.0       # Practice: 12 in open shelves on slatwall, a foot apart
LIGHT_VA = {"pendant": 25.0, "panel": 40.0}  # Mfr: an LED pendant; an LED flat panel 2 x 4 ft
PENDANT_LOW = 84.0           # Practice: pendants hang to 7 ft over the counter: over both heads, under the eye line
PENDANT_PITCH = 48.0         # Practice: about one every 4 ft of counter
PANEL_PITCH = 96.0           # Practice: flat panels about 8 ft apart in a row
OVERHEAD = 80.0              # ADA 307.4: what is higher than this stands over people, not in their way
CEILING_MIN = 90.0           # IBC 1208.2: 7 ft 6 in at least over an occupiable floor
PASS_H = 12.0                # Practice: the opening under security glazing at a register, for goods and change
SWITCH_Z = (28.0, 32.0)      # ADA 308: controls within 15 to 48 in of the floor
LIGHT_W_FT = 4.0             # Mfr: LED shelf lighting draws about 4 W a foot
DT_BAY_W = 60.0              # the back bar given up to a drive-through window in the wall behind
DT_WINDOW = (48.0, 42.0)     # Mfr: pass-through units are 36" to 54" wide
DT_SHELF_D = 18.0
SINK_BAY_W = 24.0
CASE_WIDTHS = (72.0, 60.0, 48.0, 36.0, 30.0, 24.0, 18.0, 12.0, 6.0)
BACK_WIDTHS = (48.0, 36.0, 24.0, 12.0)
TOE_H, TOE_SET = 4.0, 3.0
BACK_SPLASH = 4.0            # between the back counter's top and the shelving
OUTLET_Z = 18.0


def bin_units(bins):
    """Widths of the ticket cabinets that hold that many dispensers, 4 tiers each: 24 in ones (20 dispensers), then
    the smallest that takes the rest."""
    bins = max(int(bins), 0)
    out = []
    full = BIN_TIERS * UNIT_COLS[24.0]
    while bins > full:
        out.append(24.0)
        bins -= full
    if bins > 0:
        out.append([w for w in sorted(UNIT_WIDTHS) if UNIT_COLS[w] * BIN_TIERS >= bins][0])
    return out


def bin_columns(bins):
    """Dispensers side by side in the cabinets (their capacity is that times the tiers)."""
    return sum(UNIT_COLS[w] for w in bin_units(bins))


def bins_w(bins):
    u = bin_units(bins)
    return sum(u) + UNIT_GAP * max(len(u) - 1, 0)


def fill_units(length):
    """Merchandiser widths that fit a length of counter, the widest first, a gap between them."""
    out, left = [], float(length)
    for w in UNIT_WIDTHS:
        while left >= w - 1e-6:
            out.append(w)
            left -= w + UNIT_GAP
    return out


def depth_for(d):
    """The standard depth nearest to d."""
    return min(DEPTHS, key=lambda v: abs(v - float(d or 30.0)))


def lottery_w(bins):
    """The stretch of counter the terminal and the dispensers take, in whole 6"."""
    if bins <= 0:
        return 0.0
    return math.ceil((TERMINAL_W + bins_w(bins) + 2.0) / 6.0 - 1e-9) * 6.0


def facings(n_sections, shelf_h):
    """Pack facings on n 4 ft sections whose shelving is shelf_h high (a 6\" header at the top)."""
    rows = int(max(shelf_h - 6.0, 0.0) // SHELF_PITCH)
    return int(n_sections) * int((TOBACCO_W - 2.0) // PACK_W) * rows


class Item(object):
    """Something that stands on a counter. w along the counter, d across it, h above it. kw: nameplate."""

    def __init__(self, key, label, family, w, d, h, kw=0.0, ref=u"", rgb=(148, 163, 184), cat="specialty", short=None):
        self.key, self.label, self.family = key, label, family
        self.w, self.d, self.h, self.kw = float(w), float(d), float(h), float(kw)
        self.ref, self.rgb, self.cat, self.short = ref, rgb, cat, short or label.split(u",")[0]

    @property
    def powered(self):
        return self.kw > 0.0


DARK, GREEN, ORANGE, RED, BLUE, GOLD, GREY, TEAL = ((71, 85, 105), (34, 139, 84), (217, 119, 6), (190, 70, 60),
                                                    (59, 130, 196), (202, 138, 4), (148, 163, 184), (13, 148, 136))

_I = [
    Item("pos", u"Register: touch screen, scanner, cash drawer, card reader", "ODI - CT POS Register", 20.0, 16.0, 18.0,
         kw=0.3, rgb=DARK, short=u"Register",
         ref=u"Dedicated 120 V 20 A circuit, isolated ground where the POS maker asks; two data drops; the card reader "
             u"on the customers' side within reach (ADA 707, 308)"),
    Item("lotto_term", u"Lottery terminal with ticket printer", "ODI - CT Lottery Terminal", 16.0, 14.0, 16.0, kw=0.2,
         rgb=GOLD, short=u"Lottery terminal",
         ref=u"Placed where the state lottery's retailer agreement says; 120 V and a data or cellular link"),
    Item("lotto_bins", u"Scratch ticket cabinet, acrylic, 4 tiers", "ODI - CT Ticket Dispensers", 24.0, 14.0, 20.0,
         rgb=GOLD, short=u"Ticket cabinet",
         ref=u"Acrylic, locked, the tickets facing the customer, drawn out by the cashier"),
    Item("impulse", u"Counter merchandiser, acrylic with shelves (lighters, candy, phone cards)",
         "ODI - CT Counter Merchandiser", 12.0, 10.0, 14.0, rgb=GREEN, short=u"Merchandiser",
         ref=u"Acrylic, 12, 14 or 24 in wide; kept low: the cashier sees over it to the door"),
    Item("food_case", u"Heated food display case, 36 in, 2 shelf", "ODI - CT Heated Food Case 36", 36.0, 24.0, 26.0,
         kw=1.8, rgb=ORANGE, short=u"Hot case",
         ref=u"Dedicated 120 V 20 A circuit; holds 135 F or above (FDA 3-501.16); served by the staff from behind"),
    Item("dt_pos", u"Drive-through register", "ODI - CT POS Register Compact", 16.0, 14.0, 16.0, kw=0.3, rgb=DARK,
         short=u"Drive-through register", ref=u"Dedicated 120 V 20 A circuit; two data drops"),
    Item("shelf_light", u"Shelf light, LED strip in a valance", "ODI - CT Shelf Light", 48.0, 2.0, 1.5, rgb=GOLD,
         cat="light", short=u"Shelf light",
         ref=u"Hard-wired LED, about 4 W a foot; all of them on one lighting circuit, switched at the gate"),
    Item("pendant", u"Pendant light, LED", "ODI - CT Pendant Light", 12.0, 12.0, 12.0, rgb=GOLD, cat="light",
         short=u"Pendant", ref=u"Over the counter, hung to 7 ft: it lights the transaction and stays over people"),
    Item("panel", u"Flat panel light, LED 2 x 4 ft", "ODI - CT Flat Panel Light", 48.0, 24.0, 3.0, rgb=GOLD, cat="light",
         short=u"Flat panel", ref=u"Recessed in the ceiling, about 40 W"),
    Item("camera", u"Security camera, dome", "ODI - CT Security Camera", 6.0, 6.0, 5.0, rgb=DARK, cat="security",
         short=u"Camera", ref=u"On the ceiling: one over each register on the cash drawer and the customer, one on "
                              u"the back bar and the safe. Power over Ethernet: a data drop each"),
    Item("switch", u"Light switches, marker", "ODI - CT Light Switch Marker", 4.0, 1.0, 4.0, rgb=DARK, cat="lightdev",
         short=u"Switches", ref=u"Where the counter's lights are switched: inside the gate, on the cashiers' side, "
                                u"within reach (ADA 308)"),
    Item("glazing", u"Security glazing", "ODI - CT Security Glazing", 48.0, 1.0, 60.0, rgb=TEAL, cat="generic",
         short=u"Security glazing", ref=u"Glazing along the counter's front from the top to the ceiling, an opening at "
                                       u"each register; a speak-through at each (ADA 904.6)"),
    Item("hand_sink", u"Hand sink, drop-in, with a gooseneck faucet", "ODI - CT Hand Sink", 16.0, 18.0, 13.0, rgb=BLUE,
         cat="plumbing", short=u"Hand sink", ref=u"Set in the back bar's top, within reach of where food is handed "
                                               u"over (FDA 5-203.11); soap, towels and a sign. Water, waste and vent "
                                               u"by the plumber"),
    Item("recept", u"Receptacle, duplex 20 A", "ODI - CT Receptacle", 3.0, 0.5, 4.5, rgb=GOLD, cat="elec",
         short=u"Outlet", ref=u"One register or machine per circuit (NEC 210.23)"),
]
ITEMS = dict((i.key, i) for i in _I)

# ---------------------------------------------------------------------------------------------------------------------
# Choices
# ---------------------------------------------------------------------------------------------------------------------
FOODS = (("none", u"No food at the counter"), ("case", u"A heated case of wrapped food"),
         ("service", u"Food service: a heated case and a pickup counter"))
DRIVES = (("none", u"No drive-through"), ("back", u"A window in the wall behind"),
          ("end", u"A window in the wall at the closed end"))
GATE_ENDS = (("right", u"At the customers' right"), ("left", u"At the customers' left"))
ENDS = (("wall", u"Runs into a wall"), ("panel", u"Closed with an end panel"))
BACKINGS = (("wall", u"A wall that is there"), ("new", u"A new full-height wall"))
TOPS = (("solid", u"Solid surface, 1-1/2\" built-up edge"), ("quartz", u"Quartz, 3 cm"),
        ("steel", u"Stainless steel, 16 ga"), ("laminate", u"Plastic laminate"))
TOP_NAMES = dict(TOPS)
SHAPES = (("straight", u"Straight, against a wall"), ("L", u"L: a second wing at the left end"),
          ("Linv", u"Inverted L: a second wing at the right end"), ("island", u"Island, free-standing"))
L_SHAPES = ("L", "Linv")
ROUTE_BEHIND = 44.0          # ADA 403.5.1 / IBC 1018.3: the route round an island, 44 in where it serves the floor
SIDE_DISPLAY_W = 48.0        # the second wing's display counter, at least
NO_TOP = ("gate", "open", "gap")      # front counter pieces with no top: the gate, the corner's way through, the offset
LIGHTINGS = (("pendant", u"Pendants over the counter"), ("panel", u"Flat panels in the ceiling"),
             ("none", u"None: the store's own lights"))
LIGHT_KEYS = ("shelf_light", "pendant", "panel")
BACK_SHELVES = (("slat", u"12 in open shelves on slatwall"), ("case", u"Shelving units with closed sides"))
BASES = (("showcase", u"Protected display: glass front, opened from the staff side"),
         ("open", u"Open shelves: the customers help themselves"),
         ("cabinet", u"Closed cabinet, a panel to the customers"))
DEPTH_CHOICES = tuple((d, u"{0:g} in{1}".format(d, {24.0: u": the smallest a register fits on",
                                                    30.0: u": the usual", 36.0: u": the deepest goods pass across"
                                                    }.get(d, u""))) for d in DEPTHS)

SEG_NAMES = {"open": u"Way through at the corner", "gap": u"Opening between the wings", "corner": u"Corner",
             "pos": u"Register", "landing": u"Set-down counter", "lottery": u"Lottery", "display": u"Impulse displays",
             "food": u"Hot food case", "pickup": u"Food pickup", "gate": u"Staff gate"}
BAY_NAMES = {"tobacco": u"Tobacco shelving", "novelty": u"Novelty shelving", "slat": u"Slatwall shelving", "sink": u"Hand sink",
             "dt": u"Drive-through window", "filler": u"Filler"}
BASE_NAMES = {"showcase": u"Glass showcase base", "open": u"Open shelf base", "cabinet": u"Counter cabinet",
              "filler": u"Filler panel",
              "back_base": u"Back bar base cabinet", "back_safe": u"Back bar base with drop safe",
              "back_sink": u"Back bar base with hand sink", "back_filler": u"Back bar filler"}


def top_family(mat):
    return u"ODI - CT Countertop {0}".format({"solid": u"Solid Surface", "quartz": u"Quartz", "steel": u"Stainless",
                                               "laminate": u"Laminate"}[mat])
