# -*- coding: utf-8 -*-
"""Electrical loads of a walk-in: one row per item, circuits, breakers and conductors (NEC 2023).

  Condensing unit   dedicated HACR circuit: conductors >= MCA (440.33), breaker <= MOCP (440.22(A)), rounded
                    down to a standard size (240.6(A)); disconnect within sight (440.14); 240.4(D) does not apply
                    (240.4(G)).
  Evaporator(s)     fans + electric defrost heaters (freezer), one 208-230 V 1-phase circuit; continuous load,
                    breaker and conductors >= 125 % (210.19(A), 210.20(A)).
  120 V items       box lights, door lights, display-door heaters, receptacles, roof service receptacle (GFCI,
                    210.63 / 210.8(B)): grouped onto 20 A circuits loaded to <= 80 % (16 A) as continuous loads.

Pure Python (IronPython 2.7 / CPython 3).
"""

import math

from walkincooler import catalog as C

V120 = 120.0
V208 = 208.0
BRANCH_A = 20
BRANCH_LIMIT_A = 16.0        # 80 % of 20 A for continuous loads


class Item(object):
    """One electrical load."""

    def __init__(self, key, label, volts, phase, va, count=1, continuous=True, motor=False, group="120",
                 note=u"", source=C.TYP):
        self.key = key
        self.label = label
        self.volts = float(volts)
        self.phase = phase
        self.va = float(va)              # total for all `count`
        self.count = count
        self.continuous = continuous
        self.motor = motor
        self.group = group               # "120" = may share 120 V circuits; anything else = own circuit
        self.note = note
        self.source = source
        self.mca = None
        self.mocp = None

    @property
    def amps(self):
        if self.phase == 3:
            return self.va / (math.sqrt(3.0) * self.volts)
        return self.va / self.volts


class Circuit(object):
    def __init__(self, label, volts, poles, items, amps, breaker, conductor, note=u""):
        self.label = label
        self.volts = volts
        self.poles = poles
        self.items = items
        self.amps = amps
        self.breaker = breaker
        self.conductor = conductor
        self.note = note

    @property
    def va(self):
        return sum(i.va for i in self.items)

    def describe(self):
        return u"{0}: {1:.0f} VA, {2:.1f} A, {3} A {4}P, {5}".format(
            self.label, self.va, self.amps, self.breaker, self.poles, C.fmt_awg(self.conductor))


class ElectricalResult(object):
    def __init__(self):
        self.items = []
        self.circuits = []

    def total_va(self):
        return sum(i.va for i in self.items)

    def va_by_voltage(self):
        out = {}
        for i in self.items:
            k = u"{0:.0f} V {1}φ".format(i.volts, i.phase)
            out[k] = out.get(k, 0.0) + i.va
        return out

    def circuit_for(self, key):
        for c in self.circuits:
            for i in c.items:
                if i.key == key:
                    return c
        return None


def items_for(sel, d, voltage_key=C.DEFAULT_VOLTAGE, box_lights=None, door_lights=None, box_outlets=None,
              roof_receptacle=True):
    """Electrical items of a selected system (loadcalc.Selection) in BoxDesign d.

    box_lights / door_lights / box_outlets: counts from the layout (None: estimated from the box)."""
    items = []
    cu = sel.condensing_unit
    if cu is not None:
        v = C.VOLTAGES[voltage_key]
        rla, fan, mca, mocp = cu.electrical(voltage_key)
        va = (rla + fan) * v.volts * (math.sqrt(3.0) if v.phase == 3 else 1.0)
        it = Item("condensing_unit", u"Condensing unit {0}".format(cu.model), v.volts, v.phase, va, motor=True,
                  group="cu", note=u"RLA {0:.1f} A + fans {1:.1f} A".format(rla, fan), source=cu.source)
        it.mca, it.mocp = mca, mocp
        it.rla, it.fan_fla = rla, fan
        items.append(it)
    ev = sel.evaporator
    if ev is not None and sel.evap_count:
        n = sel.evap_count
        fans_va = ev.fans * ev.fan_w * n / 0.9          # ECM motors, PF ~0.9
        if ev.defrost_w:
            items.append(Item("evaporator", u"Unit cooler{0} {1} (fans + defrost)".format(
                u"s" if n > 1 else u"", ev.model), V208, 1, fans_va + ev.defrost_w * n, count=n, group="evap",
                note=u"{0} fan(s) {1:.0f} W, defrost {2:.0f} W each".format(ev.fans, ev.fan_w, ev.defrost_w),
                source=ev.source))
        else:
            items.append(Item("evaporator", u"Unit cooler{0} {1} (fans)".format(u"s" if n > 1 else u"", ev.model),
                              V120, 1, fans_va, count=n, group="evap",
                              note=u"{0} ECM fan(s) {1:.0f} W each, off-cycle defrost".format(ev.fans, ev.fan_w),
                              source=ev.source))
    if d.display_doors:
        w = C.DOOR_HEATER_W[d.box_type]
        items.append(Item("door_heaters", u"Display-door anti-sweat heaters", V120, 1, w * d.display_doors,
                          count=d.display_doors, note=u"{0:.0f} W per door, with controller".format(w)))
    ew = C.ENTRY_DOOR_HEATER_W[d.box_type] * d.entry_doors
    if ew:
        items.append(Item("entry_heater", u"Entry-door frame heater", V120, 1, ew, count=d.entry_doors))
    n_box = box_lights if box_lights is not None else estimate_box_lights(d)
    if n_box:
        items.append(Item("box_lights", u"Box lights (vapor-tight LED)", V120, 1, n_box * C.BOX_LIGHT_W,
                          count=n_box, note=u"{0:.0f} W each".format(C.BOX_LIGHT_W)))
    n_door = door_lights if door_lights is not None else (d.display_doors + 1 if d.display_doors else 0)
    if n_door:
        items.append(Item("door_lights", u"Door mullion lights", V120, 1, n_door * C.DOOR_LIGHT_W, count=n_door,
                          note=u"{0:.0f} W each".format(C.DOOR_LIGHT_W)))
    n_out = box_outlets if box_outlets is not None else 0
    if n_out:
        items.append(Item("box_outlets", u"Box-top receptacles", V120, 1, n_out * C.RECEPTACLE_VA, count=n_out,
                          continuous=False, group="120rcpt", note=u"180 VA each (220.14(I))"))
    if roof_receptacle and cu is not None:
        items.append(Item("roof_receptacle", u"Roof service receptacle (GFCI, WR)", V120, 1, C.RECEPTACLE_VA,
                          continuous=False, group="roof", note=u"within 25 ft of the condensing unit"))
    return items


def estimate_box_lights(d):
    """Fixtures needed for the Food Code minimum (lumen method), at least one per 8 ft of the long side."""
    need = lights_needed(d.floor_area)
    by_spacing = int(math.ceil(max(d.width_ft, d.depth_ft) / 8.0))
    return max(1, need, by_spacing)


def lights_needed(floor_area_ft2, fc=C.MIN_FC_AT_30IN, lumens=C.BOX_LIGHT_LUMENS):
    return int(math.ceil(fc * floor_area_ft2 / (lumens * C.LIGHT_CU * C.LIGHT_LLF)))


def footcandles(n, floor_area_ft2, lumens=C.BOX_LIGHT_LUMENS):
    if floor_area_ft2 <= 0:
        return 0.0
    return n * lumens * C.LIGHT_CU * C.LIGHT_LLF / floor_area_ft2


def _poles(it):
    if it.phase == 3:
        return 3
    return 1 if it.volts <= 120.0 else 2


def _own_circuit(label, it):
    poles = _poles(it)
    if it.motor and it.mca is not None:
        breaker = int(it.mocp)
        conductor = C.conductor_for(it.mca)          # HACR: 240.4(G), no 240.4(D) limit
        return Circuit(label, it.volts, poles, [it], it.amps, breaker, conductor,
                       note=u"MCA {0:.1f} A, MOCP {1} A; disconnect within sight".format(it.mca, it.mocp))
    design_a = it.amps * (1.25 if it.continuous else 1.0)
    breaker = C.std_ocpd_up(max(15.0, design_a))
    if breaker < 20 and it.volts <= 120.0:
        breaker = 20
    conductor = C.conductor_for(design_a, max_ocpd=breaker)
    return Circuit(label, it.volts, poles, [it], it.amps, breaker, conductor)


def circuits_for(items):
    """Dedicated circuits for the condensing unit, evaporators and the roof receptacle; the 120 V lighting / heater
    items packed onto 20 A circuits (<= 16 A continuous); receptacles on their own 20 A circuit."""
    circuits = []
    shared = []
    rcpts = []
    for it in items:
        if it.group == "cu":
            circuits.append(_own_circuit(u"Condensing unit", it))
        elif it.group == "evap":
            circuits.append(_own_circuit(u"Unit cooler(s)", it))
        elif it.group == "roof":
            c = _own_circuit(u"Roof GFCI receptacle", it)
            c.note = u"GFCI, weather-resistant, in-use cover"
            circuits.append(c)
        elif it.group == "120rcpt":
            rcpts.append(it)
        else:
            shared.append(it)
    # first-fit decreasing on 120 V continuous items
    bins = []
    for it in sorted(shared, key=lambda i: -i.amps):
        a = it.amps * (1.25 if it.continuous else 1.0)
        for b in bins:
            if b[0] + a <= BRANCH_A + 1e-9:
                b[0] += a
                b[1].append(it)
                break
        else:
            bins.append([a, [it]])
    for k, (a, its) in enumerate(bins):
        amps = sum(i.amps for i in its)
        circuits.append(Circuit(u"Lighting / heaters {0}".format(k + 1), V120, 1, its, amps, BRANCH_A,
                                C.conductor_for(a, max_ocpd=BRANCH_A)))
    if rcpts:
        amps = sum(i.amps for i in rcpts)
        n = max(1, int(math.ceil(amps / BRANCH_LIMIT_A)))
        for k in range(n):
            part = rcpts if n == 1 else rcpts[k::n]
            circuits.append(Circuit(u"Box receptacles {0}".format(k + 1) if n > 1 else u"Box receptacles", V120, 1,
                                    part, sum(i.amps for i in part), BRANCH_A,
                                    C.conductor_for(BRANCH_A, max_ocpd=BRANCH_A)))
    return circuits


def electrical(sel, d, voltage_key=C.DEFAULT_VOLTAGE, **counts):
    r = ElectricalResult()
    r.items = items_for(sel, d, voltage_key, **counts)
    r.circuits = circuits_for(r.items)
    return r
