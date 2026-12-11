# -*- coding: utf-8 -*-
"""Coffee station catalog: machines, accessories, casework, finishes and code reference values. Pure Python, inches.

Sizes and loads are typical published values of the machines convenience stores use (BUNN, Curtis, Franke, Cornelius,
Lancer, FBD, Panasonic, Amana): replace them with the equipment schedule's. Values a health department or an owner
sets (counter height, aisle, light level) are settings, with the usual value as the default.
"""

from commkitchen.catalog import fmt_ft_in, fmt_pipe, parse_ft_in  # noqa: F401  (one copy of the formatters)

SOURCE = u"Coffee Station"

# mounts
COUNTER, INCOUNTER, UNDER, WALL, FLOORSINK, ABOVE = "counter", "incounter", "under", "wall", "floor", "above"
SPACE = "space"                # a stretch of counter kept clear
ON_TOP = (COUNTER, INCOUNTER, SPACE)      # what stands in a row along the counter, and can change places

# ---------------------------------------------------------------------------------------------------------------------
# Code reference values
# ---------------------------------------------------------------------------------------------------------------------
ADA_COUNTER_MAX = 34.0       # the counter is the obstruction a customer reaches over: 34" high at most (ADA 308.3.2)
ADA_REACH_DEPTH = 24.0       # and 24" deep at most
ADA_REACH_SHALLOW = 10.0     # up to 10" deep the reach is 48" high
ADA_REACH_HIGH = 48.0        # ADA 308.3.1 / 308.3.2
ADA_REACH_OVER = 46.0        # over an obstruction 10" to 24" deep (ADA 308.3.2)
ADA_REACH_LOW = 15.0
ADA_CFS = (48.0, 30.0)       # clear floor space, parallel approach (ADA 305.3)
ADA_ROUTE = 36.0             # accessible route (ADA 403.5.1)
AISLE_GOOD = 48.0            # two people pass; one waits while another walks by
AISLE_QUEUE = 60.0           # a queue in front of the machines and a wheelchair turning space (ADA 304.3.1)
STD_COUNTER = 36.0

AIR_GAP_MIN = 1.0            # IPC 802.3.1: twice the pipe's diameter, not under 1"
DRAIN_SLOPE = 0.25           # in per ft (IPC 704.1, pipes 2-1/2" and under)
INDIRECT_TRAP_H = 30.0       # IPC 802.3 (2021: 802.2): an indirect pipe over 30" horizontal (54" developed) has a trap
INDIRECT_TRAP_DEV = 54.0
FS_SIZE = 12.0               # 12" x 12" floor sink
FS_LINES = 6                 # indirect lines over the open half of one floor sink
FS_DFU = 2.0                 # IPC Table 709.1 (floor drain / receptor), 709.4: not less than what discharges to it
FS_DRAIN = 3.0
WATER_PSI_MIN, WATER_PSI_MAX = 20.0, 90.0

OUTLET_H_OVER_COUNTER = 8.0  # receptacle centre above the counter: behind the machine, over the backsplash
LIGHT_FC_MIN = 20.0          # FDA Food Code 6-303.11(B): 215 lux at self-service
LIGHT_FC_GOOD = 50.0         # FDA 6-303.11(C) 540 lux where staff work with food; the usual task level in a store
HALF_WALL_H = 60.0           # a station standing free in the sales floor backs onto a 5 ft wall
HEADROOM = 80.0              # ADA 307.4

REFS = {
    "reach": u"ADA 904.5.1, 308.3",
    "cfs": u"ADA 305.3",
    "route": u"ADA 403.5.1, IBC 1018",
    "indirect": u"IPC 802.1, 802.3.1; FDA 5-402.11",
    "receptor": u"IPC 802.4",
    "backflow": u"IPC 608.17.1.1, 608.17.1.2",
    "gfci": u"NEC 210.8(B)(4)",
    "circuit": u"NEC 210.19, 210.20, 210.23",
    "finish": u"FDA 6-101.11, 6-201.11, 6-201.13",
    "light": u"FDA 6-303.11, 6-202.11",
    "turn": u"ADA 304.3.1",
    "seam": u"FDA 4-202.16",
}


class Equip(object):
    """w along the counter, d out from the wall, h above what it stands on.
    kw / volts: nameplate; cw / drain: connection sizes (in) or None; controls: where a customer's hand goes, above
    the counter; setback: how far behind the machine's front that is."""

    def __init__(self, key, label, family, w, d, h, mount=COUNTER, cat="specialty", short=None, kw=0.0, volts=120,
                 cw=None, drain=None, dfu=0.0, gph=0.0, controls=None, setback=0.0, ref=u"", rgb=(148, 163, 184),
                 wet=False, self_serve=True, zone=u"", rank=50, look="machine"):
        self.key, self.label, self.family = key, label, family
        self.w, self.d, self.h = float(w), float(d), float(h)
        self.mount, self.cat, self.short = mount, cat, short or label.split(u",")[0]
        self.kw, self.volts = float(kw), int(volts)
        self.cw, self.drain, self.dfu, self.gph = cw, drain, float(dfu), float(gph)
        self.controls, self.setback = controls, float(setback)
        self.ref, self.rgb, self.wet, self.self_serve = ref, rgb, wet, self_serve
        self.zone, self.rank, self.look = zone, rank, look      # zone: what the customer does there; rank: its
        #                                                         place in the usual order; look: how its family is drawn

    @property
    def Label(self):
        return self.label

    @property
    def powered(self):
        return self.kw > 0.0


BROWN, RED, BLUE, TEAL, GREY, DARK, GREEN = ((146, 94, 54), (190, 70, 60), (59, 130, 196), (13, 148, 136),
                                             (148, 163, 184), (71, 85, 105), (34, 139, 84))
ORANGE, PURPLE = (217, 119, 6), (124, 58, 237)

_E = [
    # ---- coffee -----------------------------------------------------------------------------------------------------
    Equip("brewer", u"Coffee brewer, twin, with thermal servers", "ODI - CS Coffee Brewer Twin", 20.0, 22.5, 35.0,
          kw=6.0, volts=208, cw=0.375, drain=0.75, dfu=0.5, gph=18.0, controls=14.0, setback=1.0, rgb=BROWN,
          short=u"Brewer", ref=u"Wired direct, 120/208-240 V 28 A, no cord; 3/8\" filtered cold water; drip tray to the floor sink"),
    Equip("btc", u"Bean-to-cup coffee machine", "ODI - CS Bean-to-Cup Machine", 20.0, 24.0, 40.0,
          kw=3.45, volts=208, cw=0.375, drain=0.75, dfu=0.5, gph=8.0, controls=14.0, setback=0.5, rgb=BROWN,
          short=u"Bean-to-cup", ref=u"Dedicated circuit; 3/8\" filtered cold water; drip tray and grounds rinse to the "
                                     u"floor sink"),
    Equip("capp", u"Cappuccino / hot chocolate dispenser, 5 flavor", "ODI - CS Cappuccino Dispenser", 19.5, 24.0, 33.0,
          kw=1.8, volts=120, cw=0.375, drain=0.75, dfu=0.5, gph=4.0, controls=14.0, setback=0.5, rgb=RED,
          short=u"Cappuccino", ref=u"Dedicated 120 V 20 A circuit; 3/8\" cold water; drip tray to the floor sink"),
    Equip("hot_water", u"Hot water dispenser, 5 gal", "ODI - CS Hot Water Dispenser", 8.0, 19.0, 28.5,
          kw=1.85, volts=120, cw=0.375, drain=0.75, dfu=0.5, gph=5.0, controls=12.0, setback=0.5, rgb=RED,
          short=u"Hot water", ref=u"Dedicated 120 V 20 A circuit; 3/8\" cold water"),
    # ---- cold -------------------------------------------------------------------------------------------------------
    Equip("iced", u"Iced coffee / cold brew dispenser, 2 tap", "ODI - CS Iced Beverage Dispenser", 12.0, 24.0,
          32.0, kw=0.72, volts=120, cw=0.375, drain=0.75, dfu=0.5, gph=6.0, controls=12.0, setback=0.5, rgb=BLUE,
          short=u"Iced", wet=True, ref=u"120 V; 3/8\" filtered cold water; drip tray to the floor sink"),
    Equip("fountain", u"Ice / beverage dispenser, 8 valve, 30 in", "ODI - CS Ice Beverage Dispenser 30", 30.0, 30.5,
          35.5, kw=0.8, volts=120, cw=0.5, drain=1.0, dfu=1.0, gph=30.0, controls=12.0, setback=4.0, rgb=BLUE,
          short=u"Fountain", wet=True,
          ref=u"120 V; 1/2\" filtered cold water to the carbonator with a vented ASSE 1022 backflow preventer and no "
              u"copper after it (IPC 608.17.1.1); bin and drip tray drain 1\" to the floor sink"),
    Equip("frozen", u"Frozen carbonated beverage (slushy) dispenser, 4 barrel", "ODI - CS Frozen Beverage Dispenser", 26.0, 32.5, 41.5,
          kw=5.0, volts=208, cw=0.375, drain=0.75, dfu=0.5, gph=6.0, controls=12.0, setback=1.0, rgb=BLUE,
          short=u"Slushy", wet=True,
          ref=u"Dedicated 208-230 V 30 A circuit (L6-30R); 3/8\" filtered cold water with an ASSE 1022 backflow preventer; "
              u"CO2 and syrup lines from the back room; air space as the maker asks; drip tray to the floor sink"),
    # ---- the rest of the counter ------------------------------------------------------------------------------------
    Equip("microwave", u"Microwave oven, commercial, 1000 W", "ODI - CS Microwave", 20.0, 16.5, 12.0,
          kw=1.6, volts=120, controls=8.0, setback=0.0, rgb=DARK, short=u"Microwave",
          ref=u"Dedicated 120 V 20 A circuit (NEMA 5-20R); 2\" air space around it"),
    Equip("creamer", u"Creamer dispenser, refrigerated, 3 flavor", "ODI - CS Creamer Dispenser", 15.5, 24.0, 27.0,
          kw=0.15, volts=120, controls=10.0, setback=0.5, rgb=TEAL, short=u"Creamer",
          ref=u"120 V; holds dairy at 41 F or below (FDA 3-501.16)"),
    Equip("cup_rack", u"Cup dispenser rack, 4 sizes", "ODI - CS Cup Dispenser Rack", 16.0, 22.0, 24.0, rgb=GREEN,
          controls=12.0, short=u"Cups", ref=u"Cups dispensed one at a time, the lip surface covered (FDA 4-904.11)"),
    Equip("cup_tubes", u"In-counter cup dispensers, 3 tubes", "ODI - CS In-Counter Cup Dispensers", 22.0, 7.0, 1.0,
          mount=INCOUNTER, rgb=GREEN, controls=1.0, short=u"Cups",
          ref=u"Spring-loaded tubes through the top, 5-3/4\" cutouts 7-1/8\" on centre, 24\" clear below; cups dispensed one at a time (FDA 4-904.11)"),
    Equip("lid_rack", u"Lid, sleeve and straw organizer", "ODI - CS Lid Organizer", 16.0, 18.0, 16.0, rgb=GREEN,
          controls=10.0, short=u"Lids", ref=u"Lids dispensed so only the one taken is touched (FDA 4-904.11)"),
    Equip("condiment", u"Condiment organizer: sweeteners, stir sticks", "ODI - CS Condiment Organizer", 14.0, 12.0, 8.0,
          rgb=GREEN, controls=6.0, short=u"Condiments", ref=u"Individually wrapped or in dispensers (FDA 3-306.12)"),
    Equip("trash", u"Trash chute through the counter, 6 in", "ODI - CS Trash Chute", 8.0, 8.0, 1.0, mount=INCOUNTER,
          rgb=DARK, controls=1.0, short=u"Trash", ref=u"Bin in the cabinet below"),
    # ---- more coffee and hot drinks ----------------------------------------------------------------------------------
    Equip("airpot", zone=u"coffee", rank=18, label=u"Airpot / thermal server rack, 3 wide", family="ODI - CS Airpot Rack",
          w=24.0, d=14.0, h=22.0, controls=12.0, rgb=BROWN, short=u"Airpots", look="rack",
          ref=u"Filled at a brewer in the back room; no utilities. A drip tray under the spouts"),
    Equip("tea_display", zone=u"coffee", rank=34, label=u"Tea bag and hot cocoa display", family="ODI - CS Tea Display",
          w=12.0, d=10.0, h=14.0, controls=8.0, rgb=GREEN, short=u"Tea bags", look="rack",
          ref=u"Individually wrapped (FDA 3-306.12); beside the hot water"),
    # ---- more cold and frozen ---------------------------------------------------------------------------------------
    Equip("tea_brewer", zone=u"cold", rank=40, label=u"Iced tea brewer with 2 dispensers", family="ODI - CS Iced Tea Brewer",
          w=26.0, d=21.0, h=34.0, kw=1.7, volts=120, cw=0.375, gph=10.0, controls=10.0, setback=0.5, rgb=BLUE,
          short=u"Iced tea", wet=True, ref=u"Dedicated 120 V 20 A circuit; 3/8\" filtered cold water; the dispensers' drip "
                                           u"trays are emptied by hand"),
    Equip("nitro", zone=u"cold", rank=44, label=u"Nitro cold brew dispenser, 2 tap", family="ODI - CS Nitro Cold Brew",
          w=10.0, d=24.0, h=30.0, kw=0.3, volts=120, cw=0.375, drain=0.75, dfu=0.5, gph=4.0, controls=14.0, setback=0.5,
          rgb=BLUE, short=u"Nitro", wet=True,
          ref=u"120 V; 3/8\" filtered cold water; concentrate in bag-in-box below; drip tray to the floor sink"),
    Equip("fountain_44", zone=u"cold", rank=46, label=u"Ice / beverage dispenser, 12 valve, 44 in",
          family="ODI - CS Ice Beverage Dispenser 44", w=44.0, d=30.5, h=38.0, kw=0.8, volts=120, cw=0.5, drain=1.0,
          dfu=1.0, gph=45.0, controls=12.0, setback=4.0, rgb=BLUE, short=u"Fountain 44", wet=True,
          ref=u"120 V; 1/2\" filtered cold water to the carbonator with a vented ASSE 1022 backflow preventer and no "
              u"copper after it (IPC 608.17.1.1); bin and drip tray drain 1\" to the floor sink; an ice maker on top "
              u"adds its own circuit, water and drain"),
    Equip("ice", zone=u"cold", rank=47, label=u"Ice and water dispenser, countertop, nugget ice",
          family="ODI - CS Ice Water Dispenser", w=16.0, d=24.0, h=35.0, kw=0.7, volts=120, cw=0.375, drain=0.75, dfu=0.5,
          gph=8.0, controls=12.0, setback=1.0, rgb=BLUE, short=u"Ice", wet=True,
          ref=u"Dedicated 120 V circuit; 3/8\" filtered cold water; melt water and drip tray to the floor sink"),
    Equip("frozen_2", zone=u"cold", rank=48, label=u"Frozen carbonated beverage (slushy) dispenser, 2 barrel",
          family="ODI - CS Frozen Beverage Dispenser 2", w=17.0, d=32.0, h=36.0, kw=2.6, volts=208, cw=0.375, drain=0.75,
          dfu=0.5, gph=3.0, controls=12.0, setback=1.0, rgb=BLUE, short=u"Slushy 2", wet=True,
          ref=u"Dedicated 208-230 V 20 A circuit; 3/8\" filtered cold water with an ASSE 1022 backflow preventer; CO2 and "
              u"syrup lines from the back room; drip tray to the floor sink"),
    Equip("granita", zone=u"cold", rank=50, label=u"Slush / granita machine, 3 bowl", family="ODI - CS Granita Machine",
          w=22.0, d=20.0, h=33.0, kw=1.1, volts=120, controls=10.0, setback=0.5, rgb=PURPLE, short=u"Slush bowls",
          wet=True, look="bowls", ref=u"Dedicated 120 V 15 A circuit; filled by hand, no water or drain; 6\" air space "
                                      u"at the sides"),
    Equip("juice", zone=u"cold", rank=52, label=u"Refrigerated juice / lemonade dispenser, 2 bowl",
          family="ODI - CS Juice Dispenser", w=15.0, d=17.0, h=27.0, kw=0.4, volts=120, controls=8.0, setback=0.5,
          rgb=PURPLE, short=u"Juice", wet=True, look="bowls", ref=u"120 V; filled by hand, no water or drain"),
    Equip("shake", zone=u"cold", rank=54, label=u"Milkshake / smoothie blender, self-serve",
          family="ODI - CS Shake Blender", w=16.5, d=27.0, h=33.0, kw=1.4, volts=120, cw=0.375, drain=0.75, dfu=0.5,
          gph=3.0, controls=14.0, setback=1.0, rgb=PURPLE, short=u"Shakes", wet=True,
          ref=u"Dedicated 120 V 20 A circuit; water and drain for its rinse cycle where the model has one; the cups "
              u"come from a freezer beside it"),
    Equip("soft_serve", zone=u"cold", rank=56, label=u"Soft serve / frozen yogurt machine, countertop, twin twist",
          family="ODI - CS Soft Serve Machine", w=20.0, d=30.0, h=34.0, kw=3.5, volts=208, controls=14.0, setback=1.0,
          rgb=PURPLE, short=u"Soft serve", wet=True,
          ref=u"Dedicated 208-230 V 20 A circuit; air cooled: 6\" clear at the sides and the back; mix kept at 41 F "
              u"or below (FDA 3-501.16)"),
    # ---- food -------------------------------------------------------------------------------------------------------
    Equip("pastry", zone=u"food", rank=84, label=u"Pastry / donut display case, self-serve",
          family="ODI - CS Pastry Case", w=24.0, d=22.0, h=22.0, controls=8.0, rgb=ORANGE, short=u"Pastry", look="case",
          ref=u"Doors self-closing; tongs or tissue at each door (FDA 3-306.13)"),
    Equip("cold_case", zone=u"food", rank=86, label=u"Refrigerated grab-and-go case, countertop",
          family="ODI - CS Refrigerated Case", w=24.0, d=24.0, h=28.0, kw=0.5, volts=120, controls=10.0, rgb=ORANGE,
          short=u"Cold case", look="case", ref=u"120 V; holds 41 F or below (FDA 3-501.16); condensate evaporated in "
                                               u"the case"),
    Equip("soup", zone=u"food", rank=92, label=u"Soup station, 2 kettles", family="ODI - CS Soup Station",
          w=26.0, d=15.0, h=14.0, kw=0.8, volts=120, controls=12.0, rgb=ORANGE, short=u"Soup",
          ref=u"120 V; holds 135 F or above (FDA 3-501.16); lids and a ladle rest"),
    Equip("roller", zone=u"food", rank=94, label=u"Roller grill with sneeze guard and bun warmer",
          family="ODI - CS Roller Grill", w=23.0, d=19.0, h=20.0, kw=1.5, volts=120, controls=8.0, rgb=ORANGE,
          short=u"Roller grill", look="case",
          ref=u"Dedicated 120 V 20 A circuit; sneeze guard (FDA 3-306.11); ask the health department whether it "
              u"needs a hood: most do not for precooked product"),
    Equip("nacho", zone=u"food", rank=95, label=u"Nacho chip warmer with cheese / chili dispenser",
          family="ODI - CS Nacho Station", w=26.0, d=18.0, h=26.0, kw=0.6, volts=120, controls=10.0, rgb=ORANGE,
          short=u"Nachos", ref=u"120 V; holds 135 F or above (FDA 3-501.16)"),
    Equip("warmer", zone=u"food", rank=96, label=u"Heated food display case, 2 shelf", family="ODI - CS Heated Case",
          w=24.0, d=24.0, h=26.0, kw=1.5, volts=120, controls=10.0, rgb=ORANGE, short=u"Hot case", look="case",
          ref=u"Dedicated 120 V 20 A circuit; holds 135 F or above (FDA 3-501.16); wrapped food"),
    # ---- more of the small things -----------------------------------------------------------------------------------
    Equip("syrup", zone=u"prep", rank=62, label=u"Flavor syrup pump station, 4 bottle", family="ODI - CS Syrup Station",
          w=14.0, d=8.0, h=14.0, controls=12.0, rgb=GREEN, short=u"Syrups", look="rack", ref=u"Pumps, no open containers"),
    Equip("dump", zone=u"prep", rank=66, label=u"Dump sink for ice and unfinished drinks, drop-in",
          family="ODI - CS Dump Sink", w=10.0, d=10.0, h=2.0, drain=1.0, dfu=1.0, controls=1.0, rgb=TEAL, short=u"Dump sink",
          look="well", ref=u"Drains 1\" indirectly to the floor sink; keeps drinks out of the trash chute"),
    Equip("napkin", zone=u"prep", rank=68, label=u"Napkin and straw dispenser", family="ODI - CS Napkin Dispenser",
          w=8.0, d=12.0, h=10.0, controls=6.0, rgb=GREEN, short=u"Napkins", look="rack",
          ref=u"Straws wrapped or dispensed one at a time (FDA 4-904.11)"),
    Equip("space", zone=u"prep", rank=99, label=u"Clear counter, 12 in", family=None, w=12.0, d=0.0, h=0.0, mount=SPACE,
          rgb=GREY, short=u"Clear", ref=u"Counter kept clear: room to set a cup down, or air beside a machine"),
    # ---- under the counter, on the wall, in the floor, above --------------------------------------------------------
    Equip("filter", u"Water filter system, twin cartridge, with shutoff", "ODI - CS Water Filter", 17.0, 6.0, 26.0,
          mount=UNDER, cat="plumbing", cw=0.5, short=u"Filter", rgb=BLUE,
          ref=u"Shutoff, pressure regulator, filter. Each coffee machine and each dispenser has its own backflow preventer "
              u"after it (ASSE 1022 or 1024, IPC 608.17.1); "
              u"3 in below the cartridges to change them"),
    Equip("floor_sink", u"Floor sink 12\"x12\", 8\" deep, half grate", "ODI - CK Floor Sink 12x12", 12.0, 12.0, 0.0,
          mount=FLOORSINK, cat="plumbing", drain=FS_DRAIN, dfu=FS_DFU, short=u"Floor sink", rgb=TEAL,
          ref=u"Indirect waste receptor: readily accessible, not in a closed cabinet (IPC 802.4); trapped and vented"),
    Equip("recept", u"Receptacle, GFCI (equipment)", "ODI - CK Receptacle GFCI", 3.0, 2.0, 5.0, mount=WALL, cat="elec",
          short=u"Outlet", rgb=(202, 138, 4), ref=u"GFCI (NEC 210.8(B)); one machine per circuit"),
    Equip("pendant", u"LED linear pendant, 4 ft, 4000 lm", "ODI - CS LED Linear Pendant 48", 48.0, 4.0, 3.0,
          mount=ABOVE, cat="light", kw=0.04, short=u"Light", rgb=(234, 179, 8),
          ref=u"Shielded or shatter-resistant over open food and cups (FDA 6-202.11)"),
    Equip("downlight", u"LED downlight, 6 in, 2000 lm", "ODI - CS LED Downlight 6", 7.0, 7.0, 5.0,
          mount=ABOVE, cat="light", kw=0.02, short=u"Light", rgb=(234, 179, 8),
          ref=u"Shielded or shatter-resistant over open food and cups (FDA 6-202.11)"),
]
EQUIP = dict((e.key, e) for e in _E)
for _k, _z, _r in (('brewer', 'coffee', 20), ('btc', 'coffee', 20), ('capp', 'coffee', 30), ('hot_water', 'coffee', 32), ('iced', 'cold', 42), ('fountain', 'cold', 46), ('frozen', 'cold', 48), ('microwave', 'food', 90), ('creamer', 'prep', 60), ('cup_rack', 'cups', 10), ('cup_tubes', 'cups', 10), ('lid_rack', 'lids', 70), ('condiment', 'prep', 64), ('trash', 'trash', 80)):
    EQUIP[_k].zone, EQUIP[_k].rank = u"" + _z, _r
LUMENS = {"pendant": 4000.0, "downlight": 2000.0}

COFFEE_KINDS = (("brewer", u"Brewers with thermal servers"), ("btc", u"Bean-to-cup machines"))
BEV_KINDS = (("iced", u"Iced coffee / tea dispensers"), ("fountain", u"Ice / beverage (fountain) dispensers"),
             ("frozen", u"Frozen beverage dispensers"))
CUP_KINDS = (("cup_tubes", u"In-counter tubes"), ("cup_rack", u"Rack on the counter"))

# Everything that can stand on the counter, as the window lists it
GROUPS = (
    (u"Coffee and hot drinks", ("btc", "brewer", "airpot", "capp", "hot_water", "tea_display")),
    (u"Cold and frozen drinks", ("iced", "nitro", "tea_brewer", "fountain", "fountain_44", "ice", "frozen", "frozen_2",
                                 "granita", "juice", "shake", "soft_serve")),
    (u"Food", ("microwave", "roller", "warmer", "nacho", "soup", "pastry", "cold_case")),
    (u"Cups, lids and condiments", ("cup_tubes", "cup_rack", "lid_rack", "condiment", "creamer", "syrup", "napkin",
                                    "dump", "trash", "space")),
)
GROUP_OF = dict((k, ks) for _t, ks in GROUPS for k in ks)
CARBONATED = ("fountain", "fountain_44", "frozen", "frozen_2")
MAX_OF_A_KIND = 8

# ---------------------------------------------------------------------------------------------------------------------
# Casework and finishes
# ---------------------------------------------------------------------------------------------------------------------
TOPS = (("solid", u"Solid surface, 1-1/2\" built-up edge"), ("quartz", u"Quartz, 3 cm"),
        ("steel", u"Stainless steel, 16 ga, marine edge"), ("laminate", u"Plastic laminate, post-formed"))
TOP_NAMES = dict(TOPS)
TOP_NOTES = {
    "solid": u"Non-porous, seams welded, coved backsplash possible: the usual choice at a wet beverage counter.",
    "quartz": u"Non-porous and hard; seams are caulked, so keep them away from the drip trays.",
    "steel": u"The most durable and the easiest to keep clean; marine edge holds a spill on the top.",
    "laminate": u"Water gets into the particleboard at cutouts and seams: not for the wet part of a counter.",
}
CABINETS = (("laminate", u"Plastic laminate on plywood"), ("steel", u"Stainless steel"))
CAB_KINDS = {"doors": u"Base cabinet, doors", "drawers": u"Base cabinet, drawers", "utility": u"Utility bay, open",
             "trash": u"Trash cabinet", "filler": u"Filler panel", "corner": u"Corner cabinet, closed"}
CAB_WIDTHS = (36.0, 30.0, 24.0, 18.0, 12.0)
UTILITY_W = 24.0
TRASH_W = 18.0
TOE_H, TOE_SET = 4.0, 3.0

FINISHES = (("frp", u"FRP panel, 0.09\", white, on the wall board"), ("tile", u"Glazed ceramic wall tile, 6\"x6\""))
FINISH_NAMES = dict(FINISHES)
FINISH_T = {"frp": 0.125, "tile": 0.375}
FINISH_TYPE = {"frp": u"ODI - CS FRP Wall Panel", "tile": u"ODI - CS Ceramic Wall Tile 6x6"}

BACKINGS = (("wall", u"A wall that is there"), ("new", u"A new full-height wall"),
            ("half", u"A 5 ft half wall (station in the sales floor)"))
FLOOR_SINKS = (("auto", u"Automatic"), ("left", u"Left end, under the counter"), ("right", u"Right end, under the counter"),
               ("under", u"Under the wettest machines"), ("front", u"In the floor in front"))
ENDS = (("start", u"The start (the customer's left)"), ("end", u"The end (the customer's right)"))
ELLS = (("none", u"None: a straight run"), ("in", u"Inside: the return comes out along the next wall"),
        ("out", u"Outside: the return goes round the end of the wall"))
ANCHOR_ENDS = (("start", u"From the start (left end)"), ("end", u"From the end (right end)"))
ELL_NAMES = {"in": u"inside corner", "out": u"outside corner"}
LIGHTS = (("pendant", u"Linear pendants over the counter"), ("ceiling", u"Downlights at the ceiling"),
          ("none", u"None"))
FLOWS = (("lr", u"Left to right"), ("rl", u"Right to left"))
SERVICES = (("120/208", u"120/208 V 3-phase"), ("120/240", u"120/240 V 1-phase"))


def cabinet_family(kind, w, mat="laminate"):
    return u"ODI - CS {0} {1:g}{2}".format({"doors": u"Base Cabinet Doors", "drawers": u"Base Cabinet Drawers",
                                            "utility": u"Utility Bay", "trash": u"Trash Cabinet",
                                            "filler": u"Filler Panel", "corner": u"Corner Cabinet"}[kind], w,
                                           u" SS" if mat == "steel" else u"")


def top_family(mat):
    return u"ODI - CS Countertop {0}".format({"solid": u"Solid Surface", "quartz": u"Quartz", "steel": u"Stainless",
                                               "laminate": u"Laminate"}[mat])


def splash_family(mat):
    return u"ODI - CS Backsplash {0}".format({"solid": u"Solid Surface", "quartz": u"Quartz", "steel": u"Stainless",
                                               "laminate": u"Laminate"}[mat])


END_PANEL = u"ODI - CS End Panel"
