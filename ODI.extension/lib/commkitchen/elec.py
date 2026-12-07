# -*- coding: utf-8 -*-
"""Branch circuits of the kitchen: what is on each, volts, poles, load and breaker. Pure Python.

Every powered item has its own circuit: cord-and-plug items through their GFCI receptacle, the rest wired direct
through a disconnect (NEC 422.31). Lights and hood controls, the outlets over the tables, the water heater and the
roof units have theirs. Loads are the catalog's typical nameplates - replace them with the equipment schedule's.

NEC used: 210.8(B) GFCI, 210.19 / 210.20 (125 % of continuous load), 220.14(I) (180 VA per outlet), 220.56
(kitchen equipment demand), 240.6 (standard breakers).
"""

import math

from commkitchen import catalog as C
from commkitchen import layout as L

BREAKERS = (20, 25, 30, 35, 40, 45, 50, 60, 70, 80, 90, 100, 110, 125, 150, 175, 200, 225, 250)
KW_120 = 1.92                # 16 A continuous on a 20 A, 120 V circuit
KW_1PH = 10.0
OUTLET_VA = 180.0
HOOD_VA = 400.0              # hood lights and fan controls
WH_VA = 150.0                # tankless heater: ignition, fan, freeze protection
DEMAND = ((2, 1.0), (3, 0.9), (4, 0.8), (5, 0.7), (10 ** 6, 0.65))       # NEC Table 220.56
NEMA = {(120, 20): u"5-20R", (208, 20): u"6-20R", (208, 30): u"6-30R", (208, 50): u"6-50R", (240, 20): u"6-20R",
        (240, 30): u"6-30R", (240, 50): u"6-50R"}
MOTOR_HP = (0.25, 0.33, 0.5, 0.75, 1.0, 1.5, 2.0, 3.0, 5.0, 7.5, 10.0)


def three_phase(cfg):
    return cfg.service != "120/240"


def volts_poles(cfg, kw):
    """(volts, poles) an item of `kw` is fed at."""
    if kw <= KW_120:
        return 120, 1
    hv = 208 if three_phase(cfg) else 240
    if kw > KW_1PH and three_phase(cfg):
        return hv, 3
    return hv, 2


def amps(va, volts, poles):
    return va / (volts * (math.sqrt(3.0) if poles == 3 else 1.0))


def breaker(a, continuous=True):
    need = a * (1.25 if continuous else 1.0)
    for b in BREAKERS:
        if b >= need - 1e-6:
            return b
    return int(math.ceil(need / 50.0) * 50)


def rating(cfg, kw):
    v, p = volts_poles(cfg, kw)
    b = breaker(amps(kw * 1000.0, v, p))
    if p == 1:
        return u"120 V 20 A"
    return u"{0} V {1}-ph {2} A".format(v, 3 if p == 3 else 1, b)


class Circuit(object):
    def __init__(self, label, volts, poles, va, kind, members, note=u"", cooking=False, motor=False):
        self.label, self.volts, self.poles, self.va = label, int(volts), int(poles), float(va)
        self.kind = kind                  # plug | hard | light | outlet | hood | roof
        self.members = members            # the Insts the circuit connects in the model
        self.note, self.cooking = note, cooking
        self.amps = amps(va, volts, poles)
        self.breaker = breaker(self.amps)
        self.slots = []                   # panel spaces (1, 3, 5 ...)

    @property
    def number(self):
        return u",".join(str(s) for s in self.slots)

    @property
    def volt_text(self):
        return u"{0} V {1}".format(self.volts, {1: u"1-pole", 2: u"2-pole", 3: u"3-pole"}[self.poles])

    def row(self):
        return (self.number, self.label, self.volt_text, u"{0:,.0f} VA".format(self.va),
                u"{0:.1f} A".format(self.amps), u"{0} A".format(self.breaker), self.note)


def _motor_va(cfg, hp):
    """NEC 430.248 / .250 order of size: 1.15 kVA per hp, small motors more."""
    return max(hp * 1150.0, 500.0)


def circuits(sc):
    """[Circuit] for a planned (or re-planned) scene, numbered as they would fill a panel."""
    from commkitchen import rules as R
    cfg = sc.cfg
    out = []
    used = set()
    power = [i for i in sc.insts if i.key in ("recept", "disconnect")]
    for it in sc.insts:
        if it.eq.mount not in (C.FLOOR, C.WALL) or not it.eq.kw:
            continue
        dev = outlet_of(sc, it, power, used)
        if dev is not None:
            used.add(id(dev))
        v, p = volts_poles(cfg, it.eq.kw)
        va = it.eq.kw * 1000.0
        hard = (dev is not None and dev.key == "disconnect") or (dev is None and L.hard_wired(cfg, it.key))
        br = breaker(amps(va, v, p))
        if hard:
            note, members = u"wired direct, disconnect in sight (NEC 422.31)", [it]
        else:
            size = 20 if br <= 20 else 30 if br <= 30 else 50
            note = u"GFCI {0}".format(u"NEMA " + NEMA[(v, size)] if (v, size) in NEMA else u"receptacle")
            members = [dev] if dev is not None else [it]
        if it.eq.hood == "required" or _under_hood(sc, it):
            note += u"; shunt trip (under the hood)"
        c = Circuit(it.eq.Label if (it.label or u"").startswith(u"ODI - CK") else it.name, v, p, va, "hard" if hard else "plug", members, note, cooking=True)
        if not hard and c.breaker > 30 and c.breaker < 50:
            c.breaker = 50
        c.item = it
        out.append(c)
    outlets = [i for i in power if i.key == "recept" and id(i) not in used]
    for k in range(0, len(outlets), 8):
        grp = outlets[k:k + 8]
        out.append(Circuit(u"Outlets over tables ({0})".format(len(grp)), 120, 1, OUTLET_VA * len(grp), "outlet", grp,
                           u"GFCI (NEC 210.8(B)), 180 VA each"))
    lights = sc.of("light")
    per = max(1, int(16 * 120 / C.TROFFER_W))
    for k in range(0, len(lights), per):
        grp = lights[k:k + per]
        out.append(Circuit(u"Kitchen lights ({0})".format(len(grp)), 120, 1, C.TROFFER_W * len(grp), "light", grp,
                           u"switch at the door"))
    if sc.hood is not None:
        out.append(Circuit(u"Hood lights and controls", 120, 1, HOOD_VA, "hood", [sc.hood],
                           u"hood switch; suppression microswitch"))
    for it in sc.of("water_heater"):
        out.append(Circuit(it.eq.Label.split(u",")[0], 120, 1, WH_VA, "hard", [it], u"GFCI within 6 ft of the mop sink"))
    for it in sc.of("exh_fan", "mua_unit", "rtu"):
        va, what = roof_va(sc, it, R)
        if three_phase(cfg) and va > 1500.0:
            v, p = 208, 3
        else:
            v, p = volts_poles(cfg, va / 1000.0)
            if p == 3:
                p = 2
        out.append(Circuit(it.eq.Label.split(u",")[0], v, p, va, "roof", [it],
                           what + u"; disconnect and GFCI outlet at the unit (NEC 210.63, 430.102)"))
    number(out)
    return out


def _under_hood(sc, it):
    return sc.hood is not None and L.overlaps(it.body, sc.hood.body, 1.0)


def roof_va(sc, it, R):
    if it.key == "rtu":
        tons = R.cooling_calc(sc.cfg, sc, sc.W, sc.D)["unit_tons"]
        return tons * 1250.0, u"{0:g} ton".format(tons)
    h = R.hood_calc(sc.cfg, sc) or {}
    if it.key == "exh_fan":
        f = R.fan_calc(sc.cfg, sc) or {"cfm": 2000.0, "sp": 1.0}     # a fan with its hood gone
        cfm, sp = f["cfm"], f["sp"]
    else:
        cfm, sp = h.get("mua_cfm", 2000.0), 1.0
    bhp = cfm * sp / (6356.0 * 0.5)
    hp = next((m for m in MOTOR_HP if m >= bhp * 1.15), MOTOR_HP[-1])
    return _motor_va(sc.cfg, hp), u"{0:g} hp".format(hp)


def outlet_of(sc, it, power=None, used=()):
    """The receptacle / disconnect that feeds `it`: the one made for it, else the nearest free one on its wall within
    6 ft of its power connection (a 6 ft cord, UL 73 / NEC 400)."""
    power = power if power is not None else sc.of("recept", "disconnect")
    for d in power:
        if getattr(d, "of", None) is it and (d.role or "") != "counter":
            return d
    near = [d for d in power if id(d) not in used and getattr(d, "of", None) is None and (d.role or "") != "counter" and
            d.wall == it.wall and L.rect_dist(d.body, it.body) <= 36.0]
    if not near:
        return None
    return min(near, key=lambda d: (it.key not in d.serves, abs(d.along - it.along)))


def number(cs):
    """Fill a two-column panel: odd spaces left, even right; a multi-pole breaker takes adjacent spaces."""
    nxt = [1, 2]
    for c in cs:
        k = 0 if nxt[0] <= nxt[1] else 1
        c.slots = [nxt[k] + 2 * i for i in range(c.poles)]
        nxt[k] += 2 * c.poles
    return cs


def panel_load(cfg, cs):
    """Connected and demand load (NEC 220.56 on the kitchen equipment), feeder amps."""
    cook = [c for c in cs if c.cooking]
    conn = sum(c.va for c in cs)
    f = next(x for n, x in DEMAND if len(cook) <= n)
    kit = max(sum(c.va for c in cook) * f, sum(sorted([c.va for c in cook])[-2:]))
    dem = kit + sum(c.va for c in cs if not c.cooking)
    v, p = (208, 3) if three_phase(cfg) else (240, 2)
    a = amps(dem, v, p)
    main = next((b for b in (100, 125, 150, 200, 225, 400, 600) if b >= a * 1.25), 800)
    return {"connected": conn, "demand": dem, "factor": f, "amps": a, "volts": v, "poles": p, "main": main,
            "spaces": sum(c.poles for c in cs)}
