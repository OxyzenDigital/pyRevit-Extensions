# -*- coding: utf-8 -*-
"""Walk-in code checks: food storage, energy, refrigerant, roof equipment, electrical.

check(d, sel, elec, facts) -> [Finding]. Every finding has a status (fail / warn / pass / info), a code reference
and, where the tool can do it, a fix: (label, {setting: value}) applied to the design inputs or the layout.

Facts carries what only the model / layout knows (shelf heights, light count, roof position...). A fact left at
None is not known yet: its check reports "info" instead of guessing.

Pure Python (IronPython 2.7 / CPython 3).
"""

import datetime

from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import loadcalc as LC

FAIL, WARN, PASS, INFO = "fail", "warn", "pass", "info"
ORDER = {FAIL: 0, WARN: 1, INFO: 2, PASS: 3}


class Finding(object):
    def __init__(self, key, status, title, detail=u"", ref_key=None, fix=None, alt=None):
        self.key = key
        self.status = status
        self.title = title
        self.detail = detail
        self.ref = C.REFS.get(ref_key, ref_key or u"")
        self.fix = fix            # (label, {name: value}) or None
        self.alt = alt            # the other choice, the same way (leave it as it is)
        self.keys = ()            # plan items it is about (layout item keys): markers on the preview

    @property
    def severity(self):
        """For odishared.ui.severity: fail / warn / pass / info, as the status."""
        return self.status

    @property
    def text(self):
        return self.title

    def __repr__(self):
        return "<Finding {0} {1}>".format(self.status, self.key)


def _opt_float(v):
    return None if v is None else float(v)


class Facts(object):
    """Layout / model facts the checks use. None = unknown. Numbers are kept as floats (IronPython's str.format
    refuses "{0:.0f}" on an int)."""

    _NUMBERS = ("light_lm_per_w", "light_lumens", "lowest_shelf_in", "min_aisle_in", "charge_lb", "roof_above_grade_ft",
                "roof_edge_ft", "intake_ft", "service_receptacle_ft", "evap_clear_in")

    def __init__(self, **kw):
        self.box_lights = kw.get("box_lights")              # count of box light fixtures
        self.light_lumens = kw.get("light_lumens") or C.BOX_LIGHT_LUMENS      # of one fixture, from its family type
        self.light_lm_per_w = kw.get("light_lm_per_w", self.light_lumens / (kw.get("light_watts") or (
            C.BOX_LIGHT_W * self.light_lumens / C.BOX_LIGHT_LUMENS)))
        self.light_auto_off = kw.get("light_auto_off")      # occupancy sensor placed
        self.thermometer = kw.get("thermometer")
        self.lowest_shelf_in = kw.get("lowest_shelf_in")
        self.min_aisle_in = kw.get("min_aisle_in")
        self.floor_finish_ok = kw.get("floor_finish_ok")    # smooth, durable, non-absorbent
        self.coved_base = kw.get("coved_base")
        self.glass_panes = kw.get("glass_panes")
        self.entry_closer = kw.get("entry_closer", True)    # spring hinge / closer or strip curtain
        self.refrigerant = kw.get("refrigerant", C.DEFAULT_REFRIGERANT)
        self.charge_lb = kw.get("charge_lb")
        self.install_year = kw.get("install_year", datetime.date.today().year)
        self.roof_found = kw.get("roof_found")              # True: on a modelled roof; False: reference plane only
        self.roof_above_grade_ft = kw.get("roof_above_grade_ft")
        self.roof_edge_ft = kw.get("roof_edge_ft")          # unit to nearest roof edge
        self.roof_edge_guarded = kw.get("roof_edge_guarded", False)
        self.intake_ft = kw.get("intake_ft")                # unit to nearest outdoor-air intake
        self.service_receptacle_ft = kw.get("service_receptacle_ft")
        self.evap_clear_in = kw.get("evap_clear_in")        # behind the unit cooler
        for n in self._NUMBERS:
            setattr(self, n, _opt_float(getattr(self, n)))


def _f(fmt, *a):
    return fmt.format(*a)


def check(d, sel, elec, facts=None):
    facts = facts or Facts()
    bt = d.bt
    out = []
    add = out.append
    load = sel.load

    # -- refrigeration capacity / food temperature ---------------------------------------------------
    if sel.evap_ok and sel.cu_ok:
        add(Finding("capacity", PASS, _f(u"Holds {0:.0f} °F: system {1:,.0f} Btu/h ≥ load {2:,.0f} Btu/h",
                                         bt.design_f, sel.system_btuh, load.required_btuh),
                    _f(u"Food must stay ≤ {0:.0f} °F.", bt.max_f), "cold_holding"))
    else:
        short = []
        if not sel.evap_ok:
            short.append(_f(u"unit cooler(s) {0:,.0f}", sel.evap_btuh))
        if not sel.cu_ok:
            short.append(_f(u"condensing unit {0:,.0f}", sel.cu_btuh))
        fix = (u"Allow a second unit cooler", {"max_evaporators": d.max_evaporators + 1}) if not sel.evap_ok \
            else None
        add(Finding("capacity", FAIL, _f(u"Equipment short of the {0:,.0f} Btu/h load", load.required_btuh),
                    u", ".join(short) + u" Btu/h. " + u" ".join(sel.notes), "cold_holding", fix))
    if sel.evaporator is not None and sel.evap_wall is None:
        add(Finding("evap_fit", WARN, _f(u"{0} ×{1} is longer than the box walls", sel.evaporator.model,
                                         sel.evap_count),
                    u"Use a ceiling-hung / center-mount unit cooler or more, smaller units; confirm with the "
                    u"manufacturer.", "load_method",
                    (u"Allow another unit cooler", {"max_evaporators": d.max_evaporators + 1})))
    lo, hi = LC.SANITY_BTUH_PER_FT3[d.box_type]
    per = LC.btuh_per_ft3(sel, d)
    if not lo <= per <= hi:
        add(Finding("sanity", WARN, _f(u"Load {0:.1f} Btu/h per ft³ is outside the usual {1:.0f}–{2:.0f}",
                                       per, lo, hi), u"Check the inputs (exposures, product, usage).", "load_method"))
    if not bt.frozen and d.volume > 1300.0 and d.safety < 0.20:
        add(Finding("large_cooler", WARN, u"Large cooler: allow more margin",
                    u"For coolers over ~1,300 ft³ this method runs 10–15 % below the Heatcraft "
                    u"quick-select tables. Use a 20 % safety factor or confirm with the manufacturer's program.",
                    "load_method", (u"Use 20 % safety factor", {"safety": 0.20})))

    # -- insulation, doors, fans, lights (10 CFR 431.306) -------------------------------------------
    panel = C.panel_for(d.panel_in)
    if panel.r_label >= bt.min_r_walls:
        add(Finding("r_walls", PASS, _f(u"Walls / ceiling R-{0:.0f} ≥ R-{1:.0f}", panel.r_label, bt.min_r_walls),
                    panel.label, "wicf_insulation"))
    else:
        better = [p for p in C.PANELS if p.r_label >= bt.min_r_walls]
        fix = (_f(u"Use {0}", better[0].label), {"panel_in": better[0].thickness_in}) if better else None
        add(Finding("r_walls", FAIL, _f(u"Walls / ceiling R-{0:.0f} < R-{1:.0f}", panel.r_label, bt.min_r_walls),
                    panel.label, "wicf_insulation", fix))
    if bt.min_r_floor is not None:
        if d.floor_insulated and panel.r_label >= bt.min_r_floor:
            add(Finding("r_floor", PASS, _f(u"Floor R-{0:.0f} ≥ R-{1:.0f}", panel.r_label, bt.min_r_floor),
                        u"", "wicf_insulation"))
        else:
            add(Finding("r_floor", FAIL, _f(u"Freezer floor needs R-{0:.0f} insulation", bt.min_r_floor), u"",
                        "wicf_insulation", (u"Insulated floor", {"floor_insulated": True})))
    if d.display_doors:
        if facts.glass_panes is None:
            add(Finding("glass", INFO, _f(u"Display doors: {0}-pane glass with heat-reflective treatment required",
                                          bt.glass_panes), u"Confirm on the door submittal.", "wicf_doors"))
        elif facts.glass_panes >= bt.glass_panes:
            add(Finding("glass", PASS, _f(u"Display doors {0}-pane", facts.glass_panes), u"", "wicf_doors"))
        else:
            add(Finding("glass", FAIL, _f(u"Display doors need {0}-pane glass", bt.glass_panes), u"", "wicf_doors"))
        add(Finding("asw_controls", INFO, u"Anti-sweat heaters need a humidity / condensation controller", u"",
                    "wicf_doors"))
    if not facts.entry_closer:
        add(Finding("closer", FAIL, u"Entry door needs a closer, spring hinges or strip curtain", u"", "wicf_doors"))
    add(Finding("fans", PASS, u"Evaporator fan motors are ECM", u"", "wicf_fans"))
    if facts.light_lm_per_w >= 40.0 or facts.light_auto_off:
        add(Finding("light_eff", PASS, _f(u"Lights {0:.0f} lm/W{1}", facts.light_lm_per_w,
                                          u", occupancy shut-off" if facts.light_auto_off else u""), u"",
                    "wicf_lights"))
    else:
        add(Finding("light_eff", FAIL, u"Lights below 40 lm/W without automatic shut-off", u"", "wicf_lights"))

    # -- food storage (Food Code) ------------------------------------------------------------------
    n = facts.box_lights
    if n is None:
        n = E.estimate_box_lights(d)
    fc = E.footcandles(n, d.floor_area, facts.light_lumens)
    if fc >= C.MIN_FC_AT_30IN:
        add(Finding("lighting", PASS, _f(u"{0:.0f} fc at 30\" AFF ({1} fixture{2} of {3:,.0f} lm)", fc, n,
                                         u"s" if n != 1 else u"", facts.light_lumens),
                    u"Lumen method, shielded vapor-tight fixtures.", "lighting"))
    else:
        need = E.lights_needed(d.floor_area, lumens=facts.light_lumens)
        add(Finding("lighting", FAIL, _f(u"{0:.1f} fc at 30\" AFF < 10 fc", fc), _f(u"{0} fixture(s) needed.", need),
                    "lighting", (_f(u"Use {0} box lights", need), {"box_lights": need})))
    if facts.thermometer is None:
        add(Finding("thermometer", INFO, u"Place an ambient thermometer at the warmest spot (by the door)", u"",
                    "thermometer"))
    elif facts.thermometer:
        add(Finding("thermometer", PASS, u"Ambient thermometer placed", u"", "thermometer"))
    else:
        add(Finding("thermometer", FAIL, u"No ambient thermometer in the box", u"", "thermometer",
                    (u"Add a thermometer by the door", {"thermometer": True})))
    # -- people inside: not modelled, the notes go on the drawings and to the box manufacturer -------
    if d.entry_doors:
        add(Finding("safety_release", INFO, u"Entry door: inside safety release that opens a locked door",
                    u"Glow-in-the-dark push rod or handle; the padlock outside must not trap anyone.", "safety_release"))
    else:
        add(Finding("safety_release", INFO, u"No entry door: the 36\" access door must open from inside",
                    u"Push-out release on that display door; the shelving behind it rolls clear on casters.",
                    "safety_release"))
    add(Finding("pilot_switch", INFO, u"Light switch with a pilot light, outside beside the door",
                u"The pilot light shows that the lights are on and someone may be inside. Wet-location cover.",
                "safety_practice"))
    if d.box_type == "freezer":
        add(Finding("entrapment_alarm", INFO, u"Freezer: lighted alarm button inside, sounder outside",
                    u"Placed inside beside the door at 48 in, wired to the alarm, which stays on when the lights are off.",
                    "safety_practice"))
        add(Finding("relief_port", INFO, u"Freezer: heated pressure-relief port in a wall panel",
                    u"Placed high on the entry panel, on the alarm circuit. Lets the door open after it closes on warm air; "
                    u"keep it away from the unit cooler's air.",
                    "safety_practice"))
        add(Finding("heated_frame", INFO, u"Freezer: heated door frame and threshold",
                    u"Keeps the gasket from freezing shut. The heater load is in the electrical summary.",
                    "safety_practice"))
    add(Finding("temp_alarm", INFO, u"High-temperature alarm with a remote contact",
                _f(u"Alarms above {0:.0f} °F after a delay for defrost and door openings; to a phone or the "
                   u"building alarm. Placed outside above the light switch, on its own 120 V circuit with the port "
                   u"heater.", bt.max_f), "safety_practice"))
    add(Finding("egress_light", INFO, u"One ceiling light on the emergency circuit or with a battery",
                u"So the way to the door is lit when the power fails. A battery emergency light is placed inside over "
                u"the way out, on its own circuit for the emergency panel.", "egress_light"))
    if facts.lowest_shelf_in is not None:
        if facts.lowest_shelf_in >= C.MIN_SHELF_BOTTOM_IN:
            add(Finding("off_floor", PASS, _f(u"Lowest shelf {0:.0f}\" above floor", facts.lowest_shelf_in), u"",
                        "off_floor"))
        else:
            add(Finding("off_floor", FAIL, _f(u"Lowest shelf {0:.0f}\" < 6\" above floor", facts.lowest_shelf_in),
                        u"", "off_floor"))
    if facts.min_aisle_in is not None:
        if facts.min_aisle_in >= C.MIN_AISLE_IN - 0.01:     # sizes are kept to 0.001 ft
            add(Finding("aisle", PASS, _f(u"Aisle {0:.0f}\"", facts.min_aisle_in), u"", "aisle"))
        else:
            add(Finding("aisle", FAIL, _f(u"Aisle {0:.0f}\" < 36\"", facts.min_aisle_in), u"", "aisle"))
    if facts.floor_finish_ok is False or facts.coved_base is False:
        add(Finding("floors", FAIL, u"Floor must be smooth and non-absorbent with a coved base", u"", "floors"))
    elif facts.floor_finish_ok and facts.coved_base:
        add(Finding("floors", PASS, u"Quarry-tile floor with coved base", u"", "floors"))
    add(Finding("condensate", INFO, u"Unit-cooler condensate drains through an air gap to an indirect drain"
                + (u" (heated drain line)" if bt.frozen else u""), u"", "indirect_waste"))
    if facts.evap_clear_in is not None and facts.evap_clear_in < C.EVAP_BACK_CLEAR_IN:
        add(Finding("evap_clear", WARN, _f(u"Unit cooler {0:.0f}\" from the wall (< {1:.0f}\")", facts.evap_clear_in,
                                           C.EVAP_BACK_CLEAR_IN), u"", "load_method"))

    # -- refrigerant -------------------------------------------------------------------------------
    gwp, safety = C.REFRIGERANTS.get(facts.refrigerant, (None, None))
    if gwp is None:
        add(Finding("gwp", INFO, _f(u"Refrigerant {0}: GWP unknown", facts.refrigerant), u"", "refrigerant_gwp"))
    else:
        if facts.install_year >= C.GWP_2032_YEAR:
            big = facts.charge_lb is not None and facts.charge_lb >= 200.0
            limit = C.GWP_REMOTE_CU_2032_LARGE if big else C.GWP_REMOTE_CU_2032_SMALL
        else:
            limit = C.GWP_REMOTE_CU_INTERIM
        low = (u"Use R-454C", {"refrigerant": "R-454C"})
        if gwp > limit:
            add(Finding("gwp", FAIL, _f(u"{0} GWP {1:,.0f} > {2:,.0f} limit", facts.refrigerant, gwp, limit),
                        u"New remote condensing units.", "refrigerant_gwp", low))
        elif gwp > C.GWP_REMOTE_CU_2032_SMALL:
            add(Finding("gwp", WARN, _f(u"{0} GWP {1:,.0f}: allowed now, not after 2031", facts.refrigerant, gwp),
                        u"Interim 1,400 limit; 150 / 300 from 1 Jan 2032.", "refrigerant_gwp", low))
        else:
            add(Finding("gwp", PASS, _f(u"{0} GWP {1:,.0f}", facts.refrigerant, gwp), u"", "refrigerant_gwp"))
        if safety == "A2L":
            add(Finding("a2l", INFO, _f(u"{0} is A2L (mildly flammable): check charge vs. box volume, leak "
                                        u"detection", facts.refrigerant), u"", "a2l_charge"))

    # -- roof equipment ----------------------------------------------------------------------------
    if facts.roof_found is False:
        add(Finding("roof_ref", WARN, u"Condensing unit sits on the roof reference plane, not a modelled roof",
                    u"Move the reference plane to the roof once it is modelled.", None))
    if facts.roof_above_grade_ft is not None and facts.roof_above_grade_ft > 16.0:
        add(Finding("roof_access", INFO, _f(u"Roof {0:.0f} ft above grade: permanent access (stair or ladder) "
                                            u"required", facts.roof_above_grade_ft), u"", "roof_access"))
    if facts.roof_edge_ft is not None:
        if facts.roof_edge_ft < 10.0 and not facts.roof_edge_guarded:
            add(Finding("roof_edge", FAIL, _f(u"Unit {0:.1f} ft from the roof edge: guard needed (< 10 ft)",
                                              facts.roof_edge_ft), u"", "roof_guard",
                        (u"Move the unit 10 ft from the edge", {"roof_edge_ft": 10.0})))
        else:
            add(Finding("roof_edge", PASS, _f(u"Unit {0:.1f} ft from the roof edge", facts.roof_edge_ft), u"",
                        "roof_guard"))
    if facts.intake_ft is not None:
        status = PASS if facts.intake_ft >= 10.0 else FAIL
        add(Finding("intake", status, _f(u"{0:.1f} ft to the nearest outdoor-air intake", facts.intake_ft),
                    u"" if status == PASS else u"Keep 10 ft.", "intake_sep"))

    # -- electrical --------------------------------------------------------------------------------
    if elec is not None:
        cu_c = elec.circuit_for("condensing_unit")
        if cu_c is not None:
            it = cu_c.items[0]
            amp = dict(C.CU_75C)[cu_c.conductor]
            ok = amp >= it.mca and cu_c.breaker <= it.mocp
            add(Finding("cu_circuit", PASS if ok else FAIL,
                        _f(u"Condensing unit: {0} A breaker, {1} (MCA {2:.1f} A, MOCP {3} A)", cu_c.breaker,
                           C.fmt_awg(cu_c.conductor), it.mca, it.mocp), u"", "nec_mocp"))
            add(Finding("disconnect", INFO, u"Disconnect within sight of the condensing unit", u"",
                        "nec_disconnect"))
            if elec.circuit_for("roof_receptacle") is None:
                add(Finding("service_rcpt", FAIL, u"No roof service receptacle", u"", "nec_service_rcpt",
                            (u"Add the GFCI receptacle", {"roof_receptacle": True})))
            elif facts.service_receptacle_ft is None:
                add(Finding("service_rcpt", INFO, u"Provide a GFCI service receptacle within 25 ft of the condensing unit",
                            u"Its circuit is in the electrical loads.", "nec_service_rcpt"))
            elif facts.service_receptacle_ft > 25.0:
                add(Finding("service_rcpt", FAIL, _f(u"Service receptacle {0:.0f} ft from the unit (> 25 ft)",
                                                     facts.service_receptacle_ft), u"", "nec_service_rcpt"))
            else:
                add(Finding("service_rcpt", PASS, u"GFCI service receptacle within 25 ft", u"", "nec_service_rcpt"))

    out.sort(key=lambda f: ORDER[f.status])
    return out


def summary(findings):
    n = dict((s, 0) for s in ORDER)
    for f in findings:
        n[f.status] += 1
    return n
