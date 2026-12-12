# -*- coding: utf-8 -*-
"""Counter space rules and numbers, run on a layout.Space. Pure Python.

Each rule returns Check objects (the kitchen's class); RULES is the rule set in the order the window lists them.
References are to the 2010 ADA Standards, the FDA Food Code 2022, 21 CFR 1140 and the 2023 NEC: confirm the editions
your AHJ and health department adopted. A reference of 'Practice' is what stores commonly do, not a code.
"""

from commkitchen import elec as E
from commkitchen.rules import Check
from counterspace import catalog as C
from counterspace import layout as L

VOLTS = 120.0


# ---------------------------------------------------------------------------------------------------------------------
# Numbers
# ---------------------------------------------------------------------------------------------------------------------
def queue_people(sp):
    """Customers that wait in line in front of one register without standing in the route past it."""
    return max(0, int((sp.cfg.queue - C.ADA_ROUTE) // C.QUEUE_PERSON)) + 1 if sp.cfg.queue >= C.ADA_ROUTE else 0


def shelf_h(cfg):
    return cfg.back_h - cfg.back_base_h - C.BACK_SPLASH


def tobacco_facings(sp):
    return C.facings(len(sp.bays_of("tobacco")), shelf_h(sp.cfg))


def circuits(sp):
    """[commkitchen.elec.Circuit]: one dedicated 120 V circuit per register and machine, on its own receptacle,
    numbered as they would fill a panel."""
    out = []
    for r in sorted(sp.of("recept"), key=lambda r: r.x):
        p = r.of
        if p is None or not p.powered:
            continue
        c = E.Circuit(p.name, int(VOLTS), 1, p.item.kw * 1000.0, "plug", [r],
                      u"NEMA {0}, dedicated".format(E.NEMA[(120, 20)]), cooking=p.key == "food_case")
        c.item = p
        c.breaker = max(c.breaker, 20)     # a 5-20R is on a 20 A breaker
        out.append(c)
    for name, keys in ((u"Back bar shelf lights", ("shelf_light",)), (u"Counter and customer lights", ("pendant", "panel"))):
        lights = sp.of(*keys)
        if lights:
            c = E.Circuit(u"{0} ({1})".format(name, len(lights)), int(VOLTS), 1, sum(light_va(p) for p in lights),
                          "light", lights, u"hard-wired LED, switched inside the gate")
            c.item = None
            c.breaker = max(c.breaker, 20)
            out.append(c)
    E.number(out)
    return out


def light_va(p):
    if p.key in C.LIGHT_VA:
        return C.LIGHT_VA[p.key]
    return p.w / 12.0 * C.LIGHT_W_FT


def calcs(sp):
    cfg = sp.cfg
    cs = circuits(sp)
    return {"length": sp.L, "counter": sp.counter_len, "depth": cfg.yf, "staff_sf": sp.staff_sf,
            "footprint_sf": sp.footprint_sf, "registers": len(sp.of("pos")), "queue_people": queue_people(sp),
            "facings": tobacco_facings(sp), "tobacco": len(sp.bays_of("tobacco")),
            "novelty_len": sum(b.w for b in sp.bays_of("novelty", "slat")),
            "slat": bool(sp.bays_of("slat")), "lights": len([c for c in cs if c.kind == "light"]),
            "cameras": len(sp.of("camera")), "glazing": sum(p.w for p in sp.of("glazing")),
            "bins": C.bin_columns(cfg.lottery_bins) * C.BIN_TIERS if cfg.lottery_bins > 0 else 0,
            "showcase_len": sum(b.w for b in sp.bases if b.kind == "showcase"),
            "open_len": sum(b.w for b in sp.bases if b.kind == "open"),
            "merch": len(sp.of("impulse")), "merch_len": sum(p.w for p in sp.of("impulse")),
            "va": sum(c.va for c in cs), "circuits": len(cs)}


def report(sp):
    c, cfg, f = calcs(sp), sp.cfg, sp.fmt
    out = [u"Store  {0:,.0f} sq ft of sales area: {1} format ({2})".format(cfg.store_sf, f.name, f.range_text),
           u"Run  {0} long, {1} from the wall behind to the customers' edge; with the customers' floor {2:.0f} sq ft, "
           u"{3:.1f} % of the sales area".format(C.fmt_ft_in(sp.L), C.fmt_ft_in(cfg.yf), c["footprint_sf"],
                                                100.0 * c["footprint_sf"] / max(cfg.store_sf, 1.0)),
           u"Counter  {0} of top at {1}, {2} deep, {3} register(s)".format(
               C.fmt_ft_in(c["counter"]), C.fmt_ft_in(cfg.counter_h), C.fmt_ft_in(cfg.counter_d), c["registers"]),
           u"Display below the top  {0} behind glass (staff side access), {1} of open shelves (customers' side)".format(
               C.fmt_ft_in(c["showcase_len"]), C.fmt_ft_in(c["open_len"])),
           u"Display on the top  {0} acrylic merchandiser(s), {1} of facing".format(
               c["merch"], C.fmt_ft_in(c["merch_len"])),
           u"Staff  {0:.0f} sq ft behind the counter, the aisle {1} wide".format(c["staff_sf"], C.fmt_ft_in(cfg.aisle)),
           u"Customers  {0} clear in front: {1} in line at each register with the way past them open".format(
               C.fmt_ft_in(cfg.queue), c["queue_people"])]
    if c["tobacco"]:
        out.append(u"Tobacco  {0} sections of 4 ft, about {1} pack facings".format(c["tobacco"], c["facings"]))
    if c["novelty_len"]:
        out.append(u"Novelties  {0} of {1}".format(C.fmt_ft_in(c["novelty_len"]), u"12\" open shelves on slatwall"
                                                   if c["slat"] else u"shelving units"))
    if c["bins"]:
        out.append(u"Lottery  a terminal and {0} scratch ticket dispensers".format(c["bins"]))
    out.append(u"Power  {0} 120 V 20 A circuits, {1:.1f} kVA connected{2}; two data drops at each register".format(
        c["circuits"], c["va"] / 1000.0, u", {0} of them for lights".format(c["lights"]) if c["lights"]
        else u""))
    out.append(u"Overhead  {0}{1}; {2}".format(
        u"a ceiling at {0} over the counter and the customers' floor".format(C.fmt_ft_in(cfg.clg_h)) if cfg.ceiling
        else u"no ceiling drawn", u", {0} pendants".format(len(sp.of("pendant"))) if sp.of("pendant") else u"",
        u"{0} flat panels".format(len(sp.of("panel"))) if sp.of("panel") else u"no lights of its own"))
    if c["cameras"] or c["glazing"]:
        out.append(u"Security  {0} camera(s){1}".format(c["cameras"], u", {0} of glazing along the front".format(
            C.fmt_ft_in(c["glazing"])) if c["glazing"] else u""))
    return u"\n".join(out)


def schedule(sp):
    """[(name, size, note)] of what is placed."""
    rows = []
    for s in sp.segs:
        rows.append((s.name, u"{0:g} long".format(s.w) + (u", top at {0:g}".format(s.h) if s.kind not in C.NO_TOP
                                                           else u""),
                     u"accessible portion" if s.ada else u""))
    for b in sp.bays:
        rows.append((b.name, u"{0:g} wide".format(b.w), u""))
    for p in sp.parts:
        if p.item is not None and p.key != "recept":
            rows.append((p.name, u"{0:g} x {1:g} x {2:g}".format(p.w, p.d, p.h),
                         u"{0:g} kW 120 V".format(p.item.kw) if p.powered else u""))
    count = {}
    for b in sp.bases:
        k = (C.BASE_NAMES[b.kind], b.w)
        count[k] = count.get(k, 0) + 1
    for (name, w), n in sorted(count.items()):
        rows.append((u"{0} x {1}".format(n, name), u"{0:g} wide".format(w), u""))
    return rows


# ---------------------------------------------------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------------------------------------------------
def r_size(sp):
    cfg, f = sp.cfg, sp.fmt
    out = [Check(True, u"Practice", u"{0:,.0f} sq ft is a {1} store ({2}): {3} register(s), {4} ticket dispensers, "
                 u"{5} tobacco section(s), {6} clear in front".format(
                     cfg.store_sf, f.name.lower(), f.range_text, f.registers, f.bins, f.tobacco, C.fmt_ft_in(f.queue)),
                 "info", group=u"Size")]
    n = len(sp.of("pos"))
    out.append(Check(n >= f.registers, u"Practice", u"{0} register(s)".format(n) + (
        u"" if n >= f.registers else u": a store this size usually has {0}, or a line forms at the busy hours".format(
            f.registers)), "warn", keys=["pos"], group=u"Size"))
    if cfg.length:
        ok = cfg.length >= sp.need - 0.01
        out.append(Check(ok, u"Layout", u"The run is {0}; what is asked for takes {1}".format(
            C.fmt_ft_in(cfg.length), C.fmt_ft_in(sp.need)) + (u"" if ok else u". Take out a register, the food, some "
                                                              u"ticket dispensers or a tobacco section"),
            group=u"Size"))
    front, back, _n = L.needed_length(cfg)
    if back > front + 0.01:
        out.append(Check(True, u"Layout", u"The back bar sets the length: {0} of sections against {1} of counter. The "
                         u"rest of the counter is display space".format(C.fmt_ft_in(back), C.fmt_ft_in(front)), "info",
                         group=u"Size"))
    share = 100.0 * sp.footprint_sf / max(cfg.store_sf, 1.0)
    limit = 15.0 if cfg.store_sf >= 1500.0 else 25.0          # a kiosk is mostly counter
    out.append(Check(share <= limit, u"Practice", u"The counter, the staff area and the customers' floor in front take "
                     u"{0:.0f} sq ft, {1:.0f} % of the sales area".format(sp.footprint_sf, share) + (
                         u"" if share <= limit else u": more than about {0:.0f} % leaves little for merchandise".format(
                             limit)), "warn", group=u"Size"))
    return out


def r_counter(sp):
    cfg = sp.cfg
    out = []
    for kind, what in (("landing", u"sales counter"), ("pickup", u"food pickup counter")):
        segs = sp.segs_of(kind)
        if not segs:
            continue
        good = [s for s in segs if s.w >= C.ADA_COUNTER_LEN - 0.01 and s.h <= C.ADA_COUNTER_H + 0.01]
        out.append(Check(bool(good), C.REFS["counter"], (
            u"The {0} has a portion {1:g}\" long at {2:g}\" high, the full depth of the top".format(
                what, good[0].w, good[0].h) if good else
            u"The {0} needs a portion 36\" long at least and 36\" high at most".format(what)),
            keys=[kind], group=u"Accessibility"))
    ok = cfg.queue >= C.ADA_CFS[1] - 0.01
    out.append(Check(ok, C.REFS["cfs"], u"A 30\" x 48\" clear floor space alongside each accessible portion" + (
        u"" if ok else u": the floor in front is not 30\" deep"), group=u"Accessibility"))
    if cfg.counter_h > C.ADA_COUNTER_H + 0.01:
        out.append(Check(True, C.REFS["counter"], u"The counter is {0} high: the accessible portions are lowered to "
                         u"36\"".format(C.fmt_ft_in(cfg.counter_h)), "info", group=u"Accessibility"))
    ledges = sp.of("ledge")
    reader = (C.LEDGE_H + 4.0) if ledges else cfg.counter_h + 8.0
    if ledges:
        out.append(Check(True, u"Practice; ADA 904.4.1", u"A {0:g}\" ledge on the customers' side at each register "
                         u"screens the cash drawer and the screen; it stops at the accessible portions, which stay "
                         u"clear at 36\" or less".format(C.LEDGE_H), "info", keys=["ledge"], group=u"Counter"))
    elif cfg.ledge and cfg.counter_h >= C.LEDGE_H - 2.0:
        out.append(Check(True, u"Practice", u"No ledge: the top is already at {0:g}\"".format(cfg.counter_h), "info",
                         group=u"Counter"))
    open_ada = [b for b in sp.bases if b.kind == "open" and b.h + cfg.top_t <= C.ADA_COUNTER_H + 0.01]
    if open_ada:
        out.append(Check(True, u"ADA 308.2; Practice", u"Open shelves below the top: keep what a customer in a "
                         u"wheelchair wants between 15\" and 48\" above the floor; the lowest shelf is for bulk",
                         "info", keys=["open"], group=u"Accessibility"))
    out.append(Check(reader <= C.ADA_REACH_HIGH + 0.01, C.REFS["reader"], u"The card reader, on the customers' side of "
                     u"each register, about {0:g}\" above the floor (48\" at most)".format(reader), "warn",
                     keys=["pos"], group=u"Accessibility"))
    deep = cfg.counter_d > C.HANDOFF_MAX + 0.01
    out.append(Check(not deep, u"Practice", u"The counter is {0} deep: goods and change pass across it".format(
        C.fmt_ft_in(cfg.counter_d)) + (u" with a stretch. 30\" is the usual limit" if deep else u""), "warn",
        keys=["landing"], group=u"Counter"))
    out.append(Check(cfg.counter_d >= 24.0 - 0.01, u"Practice", u"Room on the top for a register and the goods beside "
                     u"it: 24\" is the smallest that works", "warn", keys=["pos"], group=u"Counter"))
    return out


def r_customers(sp):
    cfg, f = sp.cfg, sp.fmt
    q = cfg.queue
    text = u"{0} clear in front of the counter".format(C.fmt_ft_in(q))
    if q < C.ADA_ROUTE - 0.01:
        sev, ok = "fail", False
        text += u": an accessible route is 36\" wide at least"
    elif q < C.ADA_TURN - 0.01:
        sev, ok = "warn", False
        text += u": a customer at the counter closes the way past. 60\" lets a wheelchair turn and one person wait " \
                u"with the route behind them open"
    elif q < f.queue - 0.01:
        sev, ok = "warn", False
        text += u": {0} customer(s) in line at each register. A {1} store usually keeps {2}".format(
            queue_people(sp), f.name.lower(), C.fmt_ft_in(f.queue))
    else:
        sev, ok = "warn", True
        text += u": {0} customer(s) in line at each register, at 24\" each, with a 36\" way past them".format(
            queue_people(sp))
    return [Check(ok, u"ADA 403.5.1, 304.3.1; Practice", text, sev, keys=["queue"], group=u"Customers"),
            Check(True, u"Practice", u"The door and the fuel pumps in the cashier's view; nothing on the counter or "
                  u"in the windows above eye level (CPTED; some cities require it of stores open at night)", "info",
                  group=u"Customers")]


def r_staff(sp):
    cfg = sp.cfg
    a, n = cfg.aisle, len(sp.of("pos")) + len(sp.of("dt_pos"))
    text = u"The cashiers' aisle is {0} wide".format(C.fmt_ft_in(a))
    if a < C.AISLE_ONE - 0.01:
        sev, ok = "fail", False
        text += u": under 36\" a cashier cannot turn with a carton, and nobody in a wheelchair can work there"
    elif n > 1 and a < C.AISLE_TWO - 0.01:
        sev, ok = "warn", False
        text += u": with {0} people working, 48\" lets one pass behind another".format(n)
    elif a > C.AISLE_MAX + 0.01:
        sev, ok = "warn", False
        text += u": over 60\" every sale from the back bar is two steps each way"
    else:
        sev, ok = "warn", True
        text += u": one turns to the back bar in a step" + (u", and one passes behind another" if n > 1 else u"")
    out = [Check(ok, u"Practice; ADA 403.5.1", text, sev, keys=["aisle"], group=u"Staff")]
    gates = sp.segs_of("gate")
    if gates:
        clear = gates[0].w - 3.0
        out.append(Check(clear >= C.ADA_DOOR - 0.01, C.REFS["gate"], u"The staff gate leaves {0:g}\" clear: an "
                         u"employee work area is approached, entered and left through 32\" at least".format(clear),
                         keys=["gate"], group=u"Staff"))
    else:
        out.append(Check(False, C.REFS["gate"], u"No gate: the open end of the aisle is the way in. Keep it 36\" wide "
                         u"and out of the customers' reach of the tobacco", "warn", keys=["aisle"],
                         group=u"Staff"))
    out.append(Check(sp.staff_sf < C.WORK_AREA_SMALL, C.REFS["work"], u"{0:.0f} sq ft behind the counter: {1}".format(
        sp.staff_sf, u"under 1,000 sq ft, so no accessible common-use route is asked for inside it"
        if sp.staff_sf < C.WORK_AREA_SMALL else u"1,000 sq ft or more, so the aisle is an accessible route: 36\" wide, "
        u"with a turning space"), "info", group=u"Staff"))
    top = cfg.back_h
    out.append(Check(top <= C.SHELF_REACH + 12.0 + 0.01, u"Practice", u"Back bar shelving to {0}: {1}".format(
        C.fmt_ft_in(top), u"the stock above 72\" is reached from a step stool; keep the fast sellers between 40\" and "
        u"66\"" if top > C.SHELF_REACH + 0.01 else u"all of it within reach"), "warn", keys=["tobacco", "novelty", "slat"],
        group=u"Staff"))
    if cfg.safe:
        out.append(Check(any(b.kind == "back_safe" for b in sp.bases), u"Practice", u"A drop safe in the back bar "
                         u"behind the first register", "warn", keys=["back_safe"], group=u"Staff"))
    return out


def r_tobacco(sp):
    n = len(sp.bays_of("tobacco"))
    if not n:
        return []
    f = sp.fmt
    out = [Check(True, C.REFS["tobacco"], u"Cigarettes and smokeless tobacco behind the counter, sold face to face: "
                 u"no customer reaches them", "info", keys=["tobacco"], group=u"Tobacco and lottery"),
           Check(n >= f.tobacco, u"Practice", u"{0} tobacco section(s), about {1} pack facings".format(
               n, tobacco_facings(sp)) + (u"" if n >= f.tobacco else u": a {0} store usually has {1}".format(
                   f.name.lower(), f.tobacco)), "warn", keys=["tobacco"], group=u"Tobacco and lottery")]
    return out


def r_lottery(sp):
    cfg = sp.cfg
    if cfg.lottery_bins <= 0:
        return []
    bins = sp.of("lotto_bins")
    top = (bins[0].z1 if bins else 0.0)
    return [Check(True, u"Practice", u"The lottery terminal beside the first register, {0} scratch ticket dispensers "
                  u"facing the customers. The state lottery's retailer agreement sets where they go and what power "
                  u"and data they need".format(cfg.lottery_bins) + u", in {0} acrylic cabinet(s) of {1}\"".format(
                      len(bins), u" + ".join(u"{0:g}".format(b.w) for b in bins)) if bins else u"", "info",
                  keys=["lotto_term", "lotto_bins"], group=u"Tobacco and lottery"),
            Check(top <= 60.0 + 0.01, u"Practice", u"The dispensers stand {0:g}\" above the floor: {1}".format(
                top, u"the cashier sees over them" if top <= 60.0 + 0.01 else u"they block the cashier's view"),
                "warn", keys=["lotto_bins"], group=u"Tobacco and lottery")]


def r_food(sp):
    cfg = sp.cfg
    if cfg.food_here == "none":
        return []
    out = [Check(True, C.REFS["hot"], u"The heated case holds wrapped food at 135 F or above, served by the staff "
                 u"from behind", "info", keys=["food_case"], group=u"Food")]
    if cfg.food_here == "service":
        out.append(Check(bool(sp.bays_of("sink")), C.REFS["handsink"], u"A hand sink in the back bar, within reach of "
                         u"where food is handed over. Its water, waste and vent are not drawn", keys=["back_sink"],
                         group=u"Food"))
    else:
        out.append(Check(False, C.REFS["handsink"], u"No hand sink behind the counter: fine for wrapped food taken "
                         u"from a kitchen; a health department asks for one where food is unwrapped or portioned",
                         "warn", group=u"Food"))
    return out


def r_drive(sp):
    cfg = sp.cfg
    if cfg.drive_here == "none":
        return []
    out = [Check(True, u"Practice", u"The drive-through window {0}, its sill {1} above the floor: 36\" to 42\" above "
                 u"the drive lane suits a car. The tool marks the window; cut the wall and place the window unit "
                 u"yourself".format(u"in the wall behind" if cfg.drive_here == "back" else u"in the wall at the closed end",
                                    C.fmt_ft_in(cfg.dt_sill)), "info", keys=["dt_window"], group=u"Drive-through")]
    if cfg.drive_here == "end":
        ok = cfg.aisle >= C.AISLE_TWO - 0.01
        out.append(Check(ok, u"Practice", u"The window is at the end of the {0} aisle".format(C.fmt_ft_in(cfg.aisle)) + (
            u"" if ok else u": 48\" gives the window's cashier room to turn with a bag"), "warn",
            keys=["dt_window", "aisle"], group=u"Drive-through"))
        if cfg.closed_end != "wall":   # the window's wall closes the end whatever was chosen
            out.append(Check(True, u"Layout", u"The closed end is the wall the window is in", "info",
                             group=u"Drive-through"))
    if cfg.food_here != "none":
        out.append(Check(True, C.REFS["opening"], u"A self-closing window, or an air curtain over it, keeps insects "
                         u"out where food is served", "info", group=u"Drive-through"))
    return out


def r_power(sp):
    cs = circuits(sp)
    plugs = [c for c in cs if c.kind == "plug"]
    out = []
    shelf = sp.of("shelf_light")
    if shelf:
        out.append(Check(True, u"Practice", u"An LED valance lights each section of back bar shelving: {0} on one "
                         u"lighting circuit, {1:.0f} VA".format(len(shelf), sum(light_va(p) for p in shelf)),
                         "info", keys=["shelf_light"], group=u"Power"))
    elif sp.of("tobacco", "novelty", "slat"):
        out.append(Check(False, u"Practice", u"No shelf lighting: goods on the back bar sell from light. Tick "
                         u"\"Shelf lights\" unless the fixtures bring their own", "warn",
                         keys=["tobacco", "novelty", "slat"], group=u"Power"))
    return out + [
            Check(True, C.REFS["circuit"], u"{0} dedicated 120 V 20 A circuits, {1:.1f} kVA connected: every register "
                  u"and machine on its own, the receptacle in the counter's back under the top".format(
                      len(plugs), sum(c.va for c in plugs) / 1000.0), "info", group=u"Power"),
            Check(True, u"Practice", u"Two data drops at each register and one at the lottery terminal; conduit in "
                  u"the slab to the counter before the floor is poured", "info", group=u"Power")]


def r_overhead(sp):
    cfg = sp.cfg
    g = u"Overhead and security"
    out = []
    top = max([p.z1 for p in sp.parts if p.z0 < C.OVERHEAD and p.key != "glazing"] + [cfg.back_h])
    if cfg.ceiling:
        out.append(Check(cfg.clg_h >= C.CEILING_MIN - 0.01, C.REFS["ceiling"], u"The ceiling at {0} over the counter "
                         u"and the customers' floor (7 ft 6 in at least)".format(C.fmt_ft_in(cfg.clg_h)),
                         keys=["queue"], group=g))
    out.append(Check(cfg.clg_h >= top + 6.0, u"Practice", u"{0} between the top of the back bar's shelving and its light "
                     u"and the {1}".format(C.fmt_ft_in(max(cfg.clg_h - top, 0.0)), u"ceiling" if cfg.ceiling
                                           else u"lights' mounting height") +
                     (u"" if cfg.clg_h >= top + 6.0 else u": raise it, or lower the shelving"), "warn",
                     keys=["tobacco", "slat", "novelty"], group=g))
    if cfg.lighting == "none":
        out.append(Check(False, u"Practice", u"No lights over the counter: the transaction is lit by the store's own "
                         u"lights. Pendants or flat panels give the counter about 50 fc", "warn", group=g))
    else:
        pend = sp.of("pendant")
        out.append(Check(True, u"Practice", (u"{0} pendants over the counter, hung to {1:g}\" above the floor".format(
            len(pend), pend[0].z0) if pend else u"{0} flat panels over the counter".format(
            len([p for p in sp.of("panel") if p.y0 < cfg.yf]))) + u", a row of flat panels over the customers' floor; "
            u"on one lighting circuit", "info", keys=["pendant", "panel"], group=g))
    out.append(Check(True, C.REFS["reach"], u"The switches for the counter's lights inside the gate on the cashiers' "
                     u"side, {0:g}\" to {1:g}\" above the floor (15\" to 48\")".format(*C.SWITCH_Z), "info",
                     keys=["switch"], group=g))
    if cfg.glazing:
        out.append(Check(True, C.REFS["glazing"], u"Security glazing along the front with a {0:g}\" opening at each "
                         u"register and at the accessible portion. Give each a speak-through or an intercom, with "
                         u"an assistive listening option".format(C.PASS_H), "info", keys=["glazing"], group=g))
    if cfg.cameras:
        out.append(Check(True, u"Practice", u"{0} dome cameras: one over each register on the cash drawer and the "
                         u"customer, one on the back bar and the safe. Each needs a data drop (Power over Ethernet) "
                         u"back to the recorder".format(len(sp.of("camera"))), "info", keys=["camera"], group=g))
    else:
        out.append(Check(False, u"Practice", u"No cameras: a camera over each register and on the back bar is the "
                         u"usual, and the lottery and the insurer often ask for them", "warn", group=g))
    out.append(Check(True, u"Practice", u"Height strips on the frame of the store's entrance door: not drawn here, "
                     u"the tool does not know the door", "info", group=g))
    return out


RULES = [r_size, r_counter, r_customers, r_staff, r_tobacco, r_lottery, r_food, r_drive, r_power, r_overhead]


def check(sp):
    out = []
    for r in RULES:
        out += r(sp)
    return out


# ---------------------------------------------------------------------------------------------------------------------
# Shapes: the main run and the second wing of an L, or an island
# ---------------------------------------------------------------------------------------------------------------------
SIDE = u"Second wing: "


def r_shape(ws):
    main = ws[0].sp
    cfg = main.cfg
    g = u"Shape"
    out = []
    if cfg.shape == "island":
        out.append(Check(True, C.REFS["route"], u"An island: the back bar stands free with a finished back, and {0} "
                         u"is kept clear behind it for the customers to walk round".format(
                             C.fmt_ft_in(C.ROUTE_BEHIND)), "info", keys=["back_panel"], group=g))
        if cfg.drive != "none":
            out.append(Check(False, u"Layout", u"No drive-through on an island: it has no wall for the window",
                             "warn", group=g))
    if len(ws) < 2:
        return out
    side = ws[1].sp
    out.append(Check(True, u"Layout", u"{0}: the main run {1} along its wall and the second wing {2} along the other, "
                     u"both from the inside corner; a corner top joins the two counters. {3}".format(
                         u"An L" if cfg.shape == "L" else u"An inverted L", C.fmt_ft_in(main.L),
                         C.fmt_ft_in(side.L + cfg.back_d),
                         u"The food counter and its hand sink are on the second wing" if cfg.food != "none" else
                         u"The second wing holds displays"), "info", group=g))
    off = side.segs_of("gap")
    w = off[0].w if off else 0.0
    if w:
        ok = w >= C.AISLE_ONE - 0.01
        out.append(Check(ok, C.REFS["route"], u"An opening of {0} between the corner and the second wing's counter: {1}"
                         .format(C.fmt_ft_in(w), u"a second way in for the staff; a gate in it keeps the customers out"
                                 if ok else u"too narrow to pass (36\" at least): close it or widen it"),
                         "warn" if ok else "fail", keys=["gap"], group=g))
    if cfg.drive == "end":
        out.append(Check(False, u"Layout", u"No drive-through window at the closed end of an L: that end is the corner. "
                         u"Put it in the wall behind", "warn", group=g))
    return out


def check_all(ws):
    """The checks of the main run, the food checks of an L's second wing (marked as such), and the shape's."""
    out = check(ws[0].sp)
    for w in ws[1:]:
        for c in r_food(w.sp):
            c.text = SIDE + c.text
            c.wing = 1
            out.append(c)
    return out + r_shape(ws)


def circuits_all(ws):
    cs = []
    for k, w in enumerate(ws):
        for c in circuits(w.sp):
            if k:
                c.label = SIDE + c.label
            cs.append(c)
    E.number(cs)
    return cs


def schedule_all(ws):
    rows = list(schedule(ws[0].sp))
    for w in ws[1:]:
        rows += [(SIDE + n, s, note) for n, s, note in schedule(w.sp)]
    return rows


def report_all(ws):
    text = report(ws[0].sp)
    for w in ws[1:]:
        sp = w.sp
        text += u"\nSecond wing  {0} along its wall from the corner, {1} of counter: {2}".format(
            C.fmt_ft_in(sp.L + sp.cfg.back_d), C.fmt_ft_in(sp.counter_len),
            u", ".join(s.name.lower() for s in sp.segs if s.kind not in C.NO_TOP))
    return text
