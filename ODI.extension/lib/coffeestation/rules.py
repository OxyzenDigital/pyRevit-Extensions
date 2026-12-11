# -*- coding: utf-8 -*-
"""Coffee station rules and calculations, run on a layout.Station. Pure Python.

Each rule returns Check objects (the kitchen's class); RULES is the rule set in the order the window lists them.
circuits() gives the branch circuits, calcs() the numbers. References are to the 2010 ADA Standards, the 2021 IPC, the
2023 NEC and the FDA Food Code 2022: confirm the editions your AHJ and health department adopted.
"""

import math

from commkitchen import elec as E
from commkitchen.rules import Check
from coffeestation import catalog as C
from coffeestation import layout as L

LIGHT_CU, LIGHT_LLF = 0.6, 0.85
OUTLET_NOTE = {True: u"wired direct, disconnect in sight (NEC 422.31)", False: u"GFCI"}
HARD_WIRED = ("brewer",)                 # no cord on the nameplate


# ---------------------------------------------------------------------------------------------------------------------
# Circuits
# ---------------------------------------------------------------------------------------------------------------------
def volts_poles(cfg, eq):
    if eq.volts <= 120:
        return 120, 1
    return (208 if cfg.service != "120/240" else 240), 2


def circuits(st):
    """[commkitchen.elec.Circuit]: one per powered machine, one for the lights."""
    cfg = st.cfg
    out = []
    for r in [r for leg in st.phys for r in sorted(leg.of("recept"), key=lambda r: r.x)]:
        i = r.of
        v, p = volts_poles(cfg, i.eq)
        va = i.eq.kw * 1000.0
        a = E.amps(va, v, p)
        hard = i.key in HARD_WIRED
        br = E.breaker(a)
        size = 20 if br <= 20 else 30 if br <= 30 else 50
        note = OUTLET_NOTE[True] if hard else u"GFCI NEMA {0}".format(E.NEMA.get((v, size), u"receptacle"))
        c = E.Circuit(i.name, v, p, va, "hard" if hard else "plug", [r], note, cooking=i.eq.kw >= 1.0)
        c.item = i
        out.append(c)
    lights = [i for leg in st.legs for i in leg.of("pendant", "downlight")]
    if lights:
        out.append(E.Circuit(u"Station lights ({0})".format(len(lights)), 120, 1,
                             sum(i.eq.kw for i in lights) * 1000.0, "light", lights, u"with the sales floor lighting"))
    E.number(out)
    return out


def load(st, cs=None):
    cs = cs if cs is not None else circuits(st)
    conn = sum(c.va for c in cs)
    v, p = (208, 3) if st.cfg.service != "120/240" else (240, 2)
    return {"connected": conn, "amps": E.amps(conn, v, p), "volts": v, "poles": p, "spaces": sum(c.poles for c in cs),
            "circuits": len(cs)}


# ---------------------------------------------------------------------------------------------------------------------
# Numbers
# ---------------------------------------------------------------------------------------------------------------------
def light_fc(st):
    """Average footcandles on the counter and the floor in front (lumen method), or None with no lights."""
    lm = sum(C.LUMENS.get(i.key, 0.0) for i in st.items)
    if not lm:
        return None
    area = st.L * (st.cfg.counter_d + 36.0) / 144.0
    return lm * LIGHT_CU * LIGHT_LLF / area


def drain_dfu(st):
    return sum(i.eq.dfu for i in st.items if i.eq.drain and i.eq.mount == C.COUNTER)


def calcs(st):
    cs = circuits(st)
    ld = load(st, cs)
    ws = [i for leg in st.legs for i in leg.items if i.eq.cw and i.eq.mount == C.COUNTER]
    sinks = sum(len(leg.of("floor_sink")) for leg in st.legs)
    dfu = sum(drain_dfu(leg) for leg in st.legs)
    return {"length": st.L, "depth": st.cfg.counter_d, "load": ld, "circuits": cs,
            "return": st.ret.L if st.ret is not None else 0.0,
            "gph": sum(i.eq.gph for i in ws), "water_points": len(ws), "floor_sinks": sinks,
            "dfu": max(dfu, C.FS_DFU * sinks), "drain_lines": sum(len(leg.drains()) for leg in st.legs),
            "fc": light_fc(st),
            "finish_sf": sum(leg.wall[1] - leg.wall[0] for leg in st.legs) * st.cfg.wall_h / 144.0,
            "cabinets": len([c for leg in st.legs for c in leg.cabs if c.kind != "filler"])}


def report(st):
    c = calcs(st)
    ld = c["load"]
    out = [u"Counter  {0} long, {1} deep, top at {2}".format(C.fmt_ft_in(st.L), C.fmt_ft_in(st.cfg.counter_d),
                                                          C.fmt_ft_in(st.cfg.counter_h)),
           u"__RET__",
           u"Power  {0:.1f} kVA connected, {1} circuits, {2} panel spaces, {3:.0f} A at {4} V {5}-phase".format(
               ld["connected"] / 1000.0, ld["circuits"], ld["spaces"], ld["amps"], ld["volts"],
               3 if ld["poles"] == 3 else 1)]
    out = [t for t in out if t != u"__RET__"]
    if st.ret is not None:
        out.insert(1, u"Return  {0} of counter at the {1} end, {2}: {3} from the corner of the walls".format(
            C.fmt_ft_in(st.ret.L), st.cfg.ell_at, C.ELL_NAMES[st.cfg.ell], C.fmt_ft_in(return_length(st))))
    if c["water_points"]:
        out.append(u"Water  {0} machines on filtered cold water, about {1:.0f} gal/h at the peak".format(
            c["water_points"], c["gph"]))
    if c["floor_sinks"]:
        out.append(u"Drainage  {0} indirect lines to {1} floor sink(s), {2:g} DFU, {3} trapped outlet".format(
            c["drain_lines"], c["floor_sinks"], c["dfu"], C.fmt_pipe(C.FS_DRAIN)))
    if c["fc"] is not None:
        out.append(u"Light  about {0:.0f} fc on the counter".format(c["fc"]))
    out.append(u"Wall finish  {0:.0f} sq ft of {1}".format(c["finish_sf"], C.FINISH_NAMES[st.cfg.finish].split(u",")[0]))
    return u"\n".join(out)


# ---------------------------------------------------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------------------------------------------------
def tag(i):
    """What names one placed item across both runs: (run, kind, its number among its kind)."""
    return (i.leg, i.key, i.n)


def _on(c, items):
    """The check is about these placed items, and no others of their kind."""
    c.items = list(items)
    return c


def items_of(st, c):
    """The placed items a check is about, on the run it is about (c.items, or c.keys on run c.leg)."""
    its = getattr(c, "items", None)
    if its is not None:
        return list(its)
    keys = set(getattr(c, "keys", ()) or ())
    if not keys or st is None:
        return []
    leg = getattr(c, "leg", None)
    legs = st.legs if leg is None else st.legs[leg:leg + 1]
    return [i for g in legs for i in g.items if i.key in keys]


def r_length(st):
    cfg = st.cfg
    out = []
    if cfg.max_len:
        ok = st.L <= cfg.max_len + 0.01
        out.append(Check(ok, u"Layout", u"The counter is {0} long; the wall has {1}".format(
            C.fmt_ft_in(st.L), C.fmt_ft_in(cfg.max_len)) + (u"" if ok else u": {0} too long. Take a machine out or "
            u"shorten the condiment space".format(C.fmt_ft_in(st.L - cfg.max_len))), group=u"Layout"))
    deep = [i for i in st.counter if i.front > cfg.counter_d + 0.01]
    need = max([i.front for i in deep] or [0.0])
    out.append(_on(Check(not deep, u"Layout", u"Every machine stands on the {0} deep top".format(
        C.fmt_ft_in(cfg.counter_d)) if not deep else u"{0}: deeper than a {1} top, make it {2} deep".format(
            u", ".join(sorted(set(i.label for i in deep))), C.fmt_ft_in(cfg.counter_d),
            C.fmt_ft_in(L._up(need + 1.0, 6.0))), keys=[i.key for i in deep], group=u"Layout"), deep))
    clear = st.prep[1] - st.prep[0]
    out.append(Check(clear >= 24.0, u"Practice", u"{0} of clear counter to set a cup down, pour and lid it".format(
        C.fmt_ft_in(clear)) + (u"" if clear >= 24.0 else u": 24\" or more keeps two customers moving"), "warn",
        group=u"Layout"))
    out.append(Check(any(c.kind == "drawers" for c in st.cabs), u"Practice",
                     u"Drawers for cups, lids and condiments below where they are used", "warn", group=u"Layout"))
    return out


def reach_of(st, i):
    """(how far in from the counter's edge, how high above the floor) a customer's hand goes at this item."""
    depth = max(st.cfg.counter_d - i.front + i.eq.setback, 0.0)
    return depth, i.z + (i.eq.controls or 0.0)


def r_reach(st):
    cfg = st.cfg
    out = [Check(cfg.counter_h <= C.ADA_COUNTER_MAX + 0.01, u"ADA 308.3.2",
                 u"Counter top at {0}: a side reach over it is allowed up to 34\"".format(C.fmt_ft_in(cfg.counter_h)) +
                 (u"" if cfg.counter_h <= C.ADA_COUNTER_MAX + 0.01 else u". Lower it to 34\""), group=u"Accessibility")]
    high, far = [], []
    for i in st.counter:
        if not i.eq.self_serve or i.eq.controls is None:
            continue
        depth, h = reach_of(st, i)
        limit = C.ADA_REACH_HIGH if depth <= C.ADA_REACH_SHALLOW else C.ADA_REACH_OVER
        if depth > C.ADA_REACH_DEPTH + 0.01:
            far.append((i, depth))
        elif h > limit + 0.01:
            high.append((i, h, limit))
    out.append(_on(Check(not far, C.REFS["reach"], u"Everything a customer uses is within 24\" of the counter's edge"
                         if not far else u"Over 24\" in from the edge: " + u", ".join(
                             u"{0} ({1:.0f}\")".format(i.name, d) for i, d in far), keys=[i.key for i, _d in far],
                         group=u"Accessibility"), [i for i, _d in far]))
    out.append(Check(not high, C.REFS["reach"], u"Every dispensing point is within reach height (48\", 46\" over a deep "
                     u"counter)" if not high else u"Dispensing points above reach: " + u", ".join(
                         u"{0} at {1:.0f}\" (limit {2:.0f}\")".format(i.name, h, m) for i, h, m in high) +
                     u". Choose machines with low controls, or give each kind of drink one machine within reach",
                     "warn", keys=[i.key for i, _h, _m in high], group=u"Accessibility"))
    _on(out[-1], [i for i, _h, _m in high])
    return out


def r_aisle(st):
    a = st.cfg.aisle
    sev = "fail" if a < C.ADA_ROUTE - 0.01 else "warn"
    ok = a >= C.AISLE_QUEUE - 0.01
    text = u"{0} clear in front of the counter".format(C.fmt_ft_in(a))
    if a < C.ADA_ROUTE - 0.01:
        text += u": an accessible route is 36\" wide at least"
    elif a < C.AISLE_GOOD - 0.01:
        text += u": passable, but nobody gets by a customer at the machines. 48\" lets two pass, 60\" lets a queue form"
    elif not ok:
        text += u": two can pass. 60\" lets a queue form and a wheelchair turn"
    return [Check(ok, C.REFS["route"], text, sev, group=u"Accessibility"),
            Check(a >= C.ADA_CFS[1] - 0.01, C.REFS["cfs"], u"A 30\" x 48\" clear floor space in front of each group of "
                  u"machines, alongside the counter", group=u"Accessibility")]


def r_power(st):
    cs = circuits(st)
    ld = load(st, cs)
    out = [Check(True, C.REFS["circuit"], u"{0} circuits, {1:.1f} kVA connected, {2:.0f} A at {3} V: {4} panel "
                 u"spaces. Every machine on its own circuit, sized at 125 % of its load".format(
                     ld["circuits"], ld["connected"] / 1000.0, ld["amps"], ld["volts"], ld["spaces"]), "info",
                 group=u"Power"),
           Check(True, C.REFS["gfci"], u"Receptacles GFCI protected: a self-service beverage counter is a serving area "
                 u"with permanent provisions for beverages", "info", group=u"Power")]
    big = [c for c in cs if c.breaker > 50]
    if big:
        out.append(Check(False, C.REFS["circuit"], u"Over 50 A: " + u", ".join(c.label for c in big) +
                         u": check the nameplate", "warn", group=u"Power"))
    h = st.cfg.counter_h + C.OUTLET_H_OVER_COUNTER
    if st.cfg.backing == "half":
        ok = h + 4.0 <= st.cfg.half_h
        out.append(Check(ok, u"Practice", u"Receptacles at {0} fit on the {1} half wall".format(
            C.fmt_ft_in(h), C.fmt_ft_in(st.cfg.half_h)) + (u"; power and water come up inside it from below the slab"
                                                            if ok else u": raise the wall"), group=u"Power"))
    return out


def r_water(st):
    ws = [i for i in st.items if i.eq.cw and i.eq.mount == C.COUNTER]
    if not ws:
        return []
    carb = [i for i in ws if i.key in C.CARBONATED]
    out = [Check(bool(st.of("filter")), u"Practice", u"Filtered cold water to {0} machines from one filter in the "
                 u"utility bay, with a shutoff before it and one at each machine".format(len(ws)), group=u"Water"),
           Check(True, C.REFS["backflow"], u"Each coffee machine and each dispenser has its own backflow preventer "
                 u"(ASSE 1022 or 1024) or an air gap" + (u"; the carbonator a vented ASSE 1022, and no copper pipe "
                                                         u"after it" if carb else u""), "info", group=u"Water")]
    return out


def r_drain(st):
    ds = [i for i in st.items if i.eq.drain and i.eq.mount == C.COUNTER]
    if not ds:
        return []
    fs = st.fs
    out = [Check(fs is not None, C.REFS["indirect"], u"{0} machines drain indirectly, through an air gap, into a floor "
                 u"sink".format(len(ds)), group=u"Drainage")]
    if fs is None:
        return out
    if st.fs_at:
        x, y = st.fs_at
        end = "right" if L.anchor_of(st.cfg)[0] == "end" else "left"
        out.append(Check(True, u"Layout", u"The floor sink is where you put it: its centre {0} from the {1} end and "
                         u"{2} from the wall; the lines run to it".format(
                             C.fmt_ft_in(x if end == "left" else st.L - x), end, C.fmt_ft_in(y)), "info",
                         keys=["floor_sink"], group=u"Drainage"))
    if st.fs_straddle:
        face = st.cfg.counter_d - st.cfg.overhang
        out.append(Check(False, C.REFS["receptor"], u"The floor sink sits across the cabinet face, half under the toe "
                         u"kick: put its centre {0} from the wall or less to have it under the counter, or {1} or more "
                         u"to have it clear in front".format(C.fmt_ft_in(face - L.FS_HALF),
                                                             C.fmt_ft_in(st.cfg.counter_d + L.FS_HALF)),
                         keys=["floor_sink"], group=u"Drainage"))
    elif st.fs_mode == "front":
        out.append(Check(False, C.REFS["receptor"], u"The floor sink is in the floor in front of the counter: easy to "
                         u"reach, but customers walk on it and the lines cross under the cabinets. Under the counter "
                         u"in an open bay is the better place", "warn", keys=["floor_sink"], group=u"Drainage"))
    else:
        out.append(Check(True, C.REFS["receptor"], u"The floor sink is under the counter in an open bay: reached from "
                         u"the front, out of the customers' way", keys=["floor_sink"], group=u"Drainage"))
    nets = st.drains()
    sinks = st.of("floor_sink")
    out.append(Check(True, u"Practice", u"{0} lines over {1}: one 12\" floor sink takes {2}".format(
        len(nets), u"one floor sink" if len(sinks) == 1 else u"{0} floor sinks".format(len(sinks)), C.FS_LINES),
        "info", keys=["floor_sink"], group=u"Drainage"))
    low = [n for n in nets if n.air_gap < max(2.0 * n.dia, C.AIR_GAP_MIN) - 0.01 or n.low < n.air_gap - 0.01]
    out.append(Check(not low, u"IPC 802.3.1", u"Every line ends twice its diameter above the floor sink's rim, 1\" at "
                     u"least, falling 1/4\" per ft all the way" if not low else
                     u"Too long to keep falling to the floor sink: " + u", ".join(n.of.name for n in low) +
                     u". Move the floor sink nearer", keys=[n.of.key for n in low], group=u"Drainage"))
    _on(out[-1], [n.of for n in low])
    long_ = [n for n in nets if n.horizontal > C.INDIRECT_TRAP_H or n.developed > C.INDIRECT_TRAP_DEV]
    if long_:
        out.append(Check(False, u"IPC 802.3 (2021: 802.2)", u"{0} of {1} lines are over 30\" horizontal or 54\" in all: "
                         u"each gets a trap at the machine".format(len(long_), len(nets)), "info",
                         keys=[n.of.key for n in long_], group=u"Drainage"))
        _on(out[-1], [n.of for n in long_])
    out.append(Check(True, u"IPC 709.4, 1002.1", u"Each floor sink: {0} outlet, trapped and vented; {1:g} DFU in all".format(
        C.fmt_pipe(C.FS_DRAIN), max(drain_dfu(st), C.FS_DFU * len(sinks))), "info", keys=["floor_sink"], group=u"Drainage"))
    return out


def r_light(st):
    fc = light_fc(st)
    if fc is None:
        return [Check(False, C.REFS["light"], u"No lights with the station: the sales floor lighting has to give 20 fc "
                      u"on the counter", "warn", group=u"Light")]
    out = [Check(fc >= C.LIGHT_FC_MIN, C.REFS["light"], u"About {0:.0f} fc on the counter (20 fc at self-service; "
                 u"50 fc is the usual target)".format(fc), group=u"Light")]
    if C.LIGHT_FC_MIN <= fc < C.LIGHT_FC_GOOD:
        out.append(Check(False, u"Practice", u"Under 50 fc: add a fixture or count on the sales floor lighting", "warn",
                         group=u"Light"))
    if st.cfg.lights == "pendant":
        ok = st.cfg.light_h >= C.HEADROOM - 0.01 or True
        low = st.cfg.light_h < st.cfg.counter_h + 36.0
        out.append(Check(ok and not low, u"Practice", u"Pendants {0} above the floor, {1} above the counter".format(
            C.fmt_ft_in(st.cfg.light_h), C.fmt_ft_in(st.cfg.light_h - st.cfg.counter_h)) +
            (u": below the tall machines' lids" if low else u""), "warn", group=u"Light"))
    out.append(Check(True, u"FDA 6-202.11", u"Lamps over cups and lids shielded or shatter-resistant", "info",
                     group=u"Light"))
    return out


def r_finish(st):
    cfg = st.cfg
    out = [Check(True, C.REFS["finish"], u"{0} on the wall behind, floor to {1}: smooth, durable, nonabsorbent, easy "
                 u"to clean".format(C.FINISH_NAMES[cfg.finish].split(u",")[0], C.fmt_ft_in(cfg.wall_h)), "info",
                 group=u"Finishes"),
           Check(cfg.top_mat != "laminate", u"Practice", u"Top: {0}. {1}".format(
               C.TOP_NAMES[cfg.top_mat].split(u",")[0], C.TOP_NOTES[cfg.top_mat]), "warn", group=u"Finishes"),
           Check(True, u"FDA 6-201.13", u"Coved base at the toe kick, sealed to the floor; the floor under and in front "
                 u"nonabsorbent (no carpet, FDA 6-201.14)", "info", group=u"Finishes")]
    if cfg.backing == "half":
        out.append(Check(abs(cfg.half_h - C.HALF_WALL_H) < 12.01, u"Practice", u"Half wall {0} high: hides the machines' "
                         u"backs and carries the outlets, and staff still see over it".format(C.fmt_ft_in(cfg.half_h)),
                         "warn", group=u"Finishes"))
    return out


# ---------------------------------------------------------------------------------------------------------------------
# The corner of an L
# ---------------------------------------------------------------------------------------------------------------------
def return_length(st):
    """The return as built, from the corner of the walls along its own wall."""
    return st.ret.L + (st.D if st.cfg.ell == "in" else -st.D)


def corner_gap(leg, side):
    """(how far the nearest thing a customer uses stands from the corner at that end, that item)."""
    edge = leg.corner[0] if side == "left" else leg.L - leg.corner[1]
    its = [i for i in leg.counter]
    if not its:
        return None, None
    i = min(its, key=lambda i: (i.x0 - edge) if side == "left" else (edge - i.x1))
    return ((i.x0 - edge) if side == "left" else (edge - i.x1)), i


def in_corner(leg):
    """What stands in the corner of a run, where nothing should."""
    c0, c1 = leg.corner
    return [i for i in leg.counter if i.x0 < c0 - 0.01 or i.x1 > leg.L - c1 + 0.01]


def r_corner(st):
    cfg, r = st.cfg, st.ret
    if r is None:
        return []
    G = u"Corner"
    inside = cfg.ell == "in"
    out = []
    fits = r.L <= r.want + 0.01
    out.append(Check(fits, u"Layout", u"The return is {0} from the corner of the walls, {1} of it counter{2}".format(
        C.fmt_ft_in(return_length(st)), C.fmt_ft_in(r.L - sum(r.corner)),
        u" clear of the corner" if inside else u" beyond the corner square") if fits else
        u"What stands on the return takes {0} from the corner of the walls and the return is {1}: lengthen it, or move "
        u"a machine to the main run (click it, then the arrow toward the corner)".format(
            C.fmt_ft_in(return_length(st)), C.fmt_ft_in(cfg.ell_len)),
        keys=[] if fits else [i.key for i in r.counter], group=G))
    _on(out[-1], [] if fits else r.counter)
    if abs(return_length(st) - cfg.ell_len) > 0.01 and fits:
        out.append(Check(True, u"Layout", u"You asked for a {0} return: it comes to {1}, the cabinets go by 6\" and the "
                         u"least is {2} of counter".format(C.fmt_ft_in(cfg.ell_len), C.fmt_ft_in(return_length(st)),
                                                           C.fmt_ft_in(L.RET_MIN)), "info", group=G))
    bad = in_corner(st) + in_corner(r)
    out.append(Check(not bad, u"Layout", (
        u"Nothing stands in the corner, where no one reaches: a closed blind corner cabinet is below it" if inside else
        u"The corner square of the top is kept clear, open on two sides; the cabinet below it is closed") if not bad
        else u"In the corner: " + u", ".join(i.name for i in bad), keys=[i.key for i in bad], group=G))
    _on(out[-1], bad)
    if inside:
        near = []
        for leg, side in ((st, L.side_of(cfg)), (r, r.cfg.ret_of["side"])):
            d, i = corner_gap(leg, side)
            if i is not None and d < L.CORNER_KEEP - 0.01:
                near.append((i, d))
        out.append(Check(not near, u"Practice", u"On both runs the machines start {0:g}\" from the inside corner: two "
                         u"customers do not stand in each other's way, and doors and drawers clear the other run".format(
                             L.CORNER_KEEP) if not near else u"Closer than {0:g}\" to the inside corner: ".format(
                                 L.CORNER_KEEP) + u", ".join(u"{0} ({1:.0f}\")".format(i.name, d) for i, d in near),
                         "warn", keys=[i.key for i, _d in near], group=G))
        _on(out[-1], [i for i, _d in near])
        b = st.beside
        ok = b is not None and b.kind in ("doors", "utility")
        out.append(Check(True, u"Practice", u"The blind corner is reached through the {0} beside it".format(
            u"open bay" if b is not None and b.kind == "utility" else u"door cabinet") if ok else
            u"The blind corner is a dead corner, closed and left empty: the {0} beside it gives no way in".format(
                C.CAB_KINDS[b.kind].lower() if b is not None else u"wall"), "ok" if ok else "info", group=G))
        turn = cfg.aisle >= 60.0 - 0.01
        out.append(Check(turn, C.REFS["turn"], u"A wheelchair turns in the corner of the L: {0} clear in front of both "
                         u"runs".format(C.fmt_ft_in(cfg.aisle)) if turn else u"{0} clear in front: a wheelchair cannot "
                         u"turn round in the corner of the L. 60\" lets it".format(C.fmt_ft_in(cfg.aisle)), "warn",
                         group=u"Accessibility"))
    else:
        out.append(Check(cfg.aisle >= C.ADA_ROUTE - 0.01, C.REFS["route"], u"The way round the corner is {0} clear, the "
                         u"same on both sides of it".format(C.fmt_ft_in(cfg.aisle)), group=u"Accessibility"))
        out.append(Check(True, u"Practice", u"The top's outside corner is rounded or clipped: it stands in the way "
                         u"round the corner at hip height", "info", group=G))
    out.append(Check(True, C.REFS["seam"], (u"The two tops meet in one sealed seam at the corner, and the backsplash "
                                            u"goes round it") if inside else
                     u"The two tops meet in one sealed seam; the backsplash ends at the corner of the wall, and the "
                     u"corner square has none", "info", group=G))
    out.append(Check(True, u"Layout", u"The return has its own floor sink, filter and pipes: nothing crosses the "
                     u"corner" if r.fs is not None else u"No machine on the return drains: the one floor sink is on "
                     u"the main run", "info", group=G))
    rb = cfg.ret_backing
    if rb == "wall":
        out.append(Check(True, u"Layout", u"The return stands against the wall that is there{0}: the finish goes on "
                         u"its face".format(u", {0} high".format(C.fmt_ft_in(cfg.ret_host_h)) if cfg.ret_host_h
                                            else u""), group=G))
    elif rb in ("new", "half"):
        out.append(Check(False, u"Layout", u"No wall where the return stands: a new {0} is built behind it".format(
            u"{0} half wall".format(C.fmt_ft_in(cfg.half_h)) if rb == "half" else u"wall") + (
                u". A wall runs along it {0} away: to stand against that one, put the end of the line at the corner "
                u"of the walls".format(C.fmt_ft_in(cfg.ret_near)) if cfg.ret_near else u""),
            "warn" if cfg.ret_near else "info", group=G))
    else:
        out.append(Check(True, u"Layout", u"The wall behind the return is looked for in the model when the line is "
                         u"picked: the finish goes on one that is there, and a new wall is built where none is",
                         "info", group=G))
    return out


def _return_checks(r):
    """The rules that are about one run, on the return."""
    out = [c for c in r_length(r) if c.group == u"Layout" and c.ref == u"Layout"][-1:]      # machines on the top
    out += r_reach(r)[1:] + r_water(r)[:1] + r_drain(r)
    for c in out:
        c.leg = 1
        c.text = u"Return: " + c.text[:1].lower() + c.text[1:] if not c.text[:2].isupper() else u"Return: " + c.text
    return out


RULES = [r_length, r_reach, r_aisle, r_power, r_water, r_drain, r_light, r_finish]


def check(st):
    out = []
    for r in RULES:
        out += r(st)
    for c in out:
        c.leg = 0                          # the run a check's keys are on; the corner's checks name their items
    if st.ret is not None:
        out += r_corner(st) + _return_checks(st.ret)
    return out


def schedule(st):
    """[(name, size, utilities)] of what is placed, left to right."""
    rows = []
    for i in [i for leg in st.phys for i in sorted(leg.counter, key=lambda i: i.x)]:
        u = []
        if i.eq.powered:
            v, p = volts_poles(st.cfg, i.eq)
            u.append(u"{0:g} kW {1} V".format(i.eq.kw, v))
        if i.eq.cw:
            u.append(u"CW " + C.fmt_pipe(i.eq.cw))
        if i.eq.drain:
            u.append(u"drain " + C.fmt_pipe(i.eq.drain))
        rows.append((i.name, u"{0:g} x {1:g} x {2:g}".format(i.w, i.d, i.h), u", ".join(u)))
    for c in [c for leg in st.phys for c in leg.cabs]:
        rows.append((C.CAB_KINDS[c.kind], u"{0:g} wide".format(c.w), u""))
    return rows
