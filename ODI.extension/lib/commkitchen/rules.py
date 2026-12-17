# -*- coding: utf-8 -*-
"""Kitchen rules and calculations, run on a sprites.Scene.

The same rules judge a planned layout and a kitchen read back from the Revit model (Kitchen Check), so a
room you rearranged by hand is checked exactly like a new one. Each rule returns Check objects; RULES is
the rule set in the order the window lists them. calcs() gives the numbers (exhaust, makeup air, duct,
hot water, grease interceptor, gas / electric load).

Code values that are set locally (hand sink distance, splash guard trigger, aisle) come from the Config.
References are to the 2021 I-codes, NFPA 96 / 17A / 10 / 72 and the FDA Food Code 2022; confirm the
edition your AHJ adopted.
"""

import math

from commkitchen import catalog as C
from commkitchen import drainage as DR
from commkitchen import layout as L
from commkitchen import sprites as S

TOL = 0.01


class Check(object):
    def __init__(self, ok, ref, text, severity="fail", keys=(), group=u"General"):
        self.ok = bool(ok)
        self.ref = ref
        self.text = text
        self.severity = "ok" if ok and severity != "info" else severity
        self.keys = tuple(keys)
        self.group = group

    @property
    def Symbol(self):
        if self.severity == "info":
            return u"i"
        return u"✓" if self.ok else (u"!" if self.severity == "warn" else u"✗")

    @property
    def Display(self):
        return u"{0}  {1}  ({2})".format(self.Symbol, self.text, self.ref)

    def __repr__(self):
        return "<Check {0} {1}>".format(self.severity, self.text)


def ft(x):
    return C.fmt_ft_in(x)


def _name(i):
    return i.name


# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------
def duty_of(insts):
    """Heaviest IMC duty class of the appliances under the hood."""
    best = None
    for i in insts:
        d = i.eq.duty
        if d and (best is None or C.DUTY_ORDER.index(d) > C.DUTY_ORDER.index(best)):
            best = d
    return best or "light"


def hood_calc_len(cfg, hood_len, duty="medium"):
    """Exhaust by IMC 507.13 (cfm per foot of wall canopy for the heaviest duty under it), in units of 3,000 cfm at
    most (C.exhaust_units): each unit a collar, a round grease duct at 2,000 fpm or less (C.grease_duct) and an upblast
    fan. duct_round / v_round are one unit's."""
    cfm = C.EXHAUST_CFM_PER_FT[duty] * hood_len / 12.0
    n = C.exhaust_units(cfm)
    unit = cfm / n
    dia = C.grease_duct(unit)
    area = unit / C.DUCT_V_TARGET
    side = 2.0 * math.ceil(math.sqrt(area) * 12.0 / 2.0)
    v_round = unit / (math.pi * (dia / 24.0) ** 2)
    v_sq = unit / ((side / 12.0) ** 2)
    mua = cfm * cfg.mua_fraction
    spacing = C.collar_spacing(hood_len, n)
    return {"duty": duty, "cfm_per_ft": C.EXHAUST_CFM_PER_FT[duty], "exhaust_cfm": cfm, "units": n, "unit_cfm": unit,
            "spacing": spacing, "hood_family": C.hood_family(n, dia, spacing), "fan_family": C.fan_family(dia),
            "duct_round": dia, "duct_square": side, "v_round": v_round, "v_square": v_sq, "mua_cfm": mua,
            "transfer_cfm": cfm - mua, "diffusers": int(math.ceil(mua / C.MUA_DIFFUSER_CFM - 1e-9))}


def under_hood(sc):
    h = sc.hood
    if h is None:
        return []
    return [i for i in sc.insts if i.solid and L.overlaps(i.body, h.body) and i.eq.hood != "no"]


def hood_calc(cfg, sc):
    h = sc.hood
    if h is None:
        return None
    return hood_calc_len(cfg, h.w, duty_of(under_hood(sc)))


# Use temperatures (hot share of a mixed flow) and diversity for the tankless peak
USE_F = {"hand_sink": 105.0, "three_comp": 120.0, "prep_sink": 110.0, "dump_sink": 110.0, "mop_sink": 110.0}
DIVERSITY = {"three_comp": 1.0, "hand_sink": 1.0, "prep_sink": 0.5, "dump_sink": 0.5, "mop_sink": 0.5}


def hw_calc(cfg, sc):
    """Peak hot water (gpm at the heater setpoint): each fixture's flow x its hot share at its use temperature
    x diversity, against one tankless unit's output at the full rise."""
    rows = []
    peak = 0.0
    dt = max(cfg.setpoint_f - cfg.inlet_f, 1.0)
    for i in sc.insts:
        g = i.eq.hw_gpm
        if not g:
            continue
        share = min(max((USE_F.get(i.key, 110.0) - cfg.inlet_f) / dt, 0.0), 1.0)
        f = DIVERSITY.get(i.key, 0.5)
        rows.append((i.name, g, share, f))
        peak += g * share * f
    unit = cfg.tankless_btu * C.TANKLESS_EFF / (500.0 * dt)
    n = int(math.ceil(peak / unit - 1e-9)) if peak else 0
    fill = 0.0
    for i in sc.of("three_comp"):
        b = getattr(i.eq, "bowl", 18.0)
        fill += 2.0 * b * b * getattr(i.eq, "bowl_depth", 12.0) * 0.75 / 231.0     # wash + rinse, hot
    return {"rows": rows, "peak_gpm": peak, "dt": dt, "unit_gpm": unit, "units": n,
            "fill_gal": fill, "fill_min": (fill / unit) if unit and fill else 0.0}


def _fixture_dfu(key, eq=None):
    """(dfu, note) of one fixture outlet set (a 3-comp sink counts every bowl outlet). eq: the catalog item or a
    placed one (its family's ODI DFU first)."""
    eq = eq or C.EQUIP.get(key)
    if eq is None:
        return C.DFU.get(key, 0.0), C.DFU_NOTE.get(key, u"")
    return DR.fixture_dfu(eq), C.DFU_NOTE.get(key, u"")


def gi_calc(cfg, sc_or_insts, W=None, D=None):
    """Gravity grease interceptor: DFU of everything that drains to it (IPC 709.1 / 709.2 / 709.4), then the
    capacity for that DFU (UPC Table 1014.3.6), not less than the set minimum. Every floor sink carries the outlets
    that drain to it (a long 3-compartment sink over two sinks: each its share)."""
    insts = getattr(sc_or_insts, "insts", sc_or_insts)
    W = getattr(sc_or_insts, "W", W) or 0.0
    D = getattr(sc_or_insts, "D", D) or 0.0
    loads = DR.outlet_loads(insts, W, D)
    rows, sinks = [], []
    for f in [i for i in insts if i.key == "floor_sink"]:
        v, got = DR.receptor_dfu(f, loads)
        own = DR.eq_dfu(C.EQUIP["floor_sink"])
        served = [u"{0} {1}{2:g}".format(C.EQUIP[k].short if k in C.EQUIP else k,
                                         u"{0} outlets ".format(n) if n > 1 else u"", d) for k, n, d in got]
        tot = sum(r[2] for r in got)
        what = u"Floor sink ({0})".format(f.role or u"receptor")
        if served:
            note = u"receives {0} = {1:g}; receptor {2:g} min (IPC 709.4)".format(u" + ".join(served), tot, own)
        elif "water_heater" in f.serves:
            note = u"relief receptor, {0:g} (IPC 709.4)".format(own)
        else:
            note = u"floor drain (IPC 709.1)"
        rows.append((what, v, note))
        lines = sum(r[1] for r in got)
        sinks.append({"name": what, "dfu": v, "lines": lines, "outlet": DR.size_for(DR.BRANCH_DFU, v),
                      "ok": lines <= DR.FS_LINES and v <= DR.fs_dfu_max() + 1e-9})
    for m in [i for i in insts if i.key == "mop_sink"]:
        v, n = _fixture_dfu("mop_sink", m)
        rows.append((u"Mop sink", v, n + u"; water heater relief / condensate discharge here (not counted)"))
    dfu = sum(r[1] for r in rows)
    min_gal = int(getattr(cfg, "gi_min_gal", C.GI_MIN_GAL) or 0)
    table = C.ggi_size(dfu, 0) if rows else 0
    gal = C.ggi_size(dfu, min_gal) if rows else 0
    if getattr(cfg, "gi_gal", None):
        gal = int(cfg.gi_gal)
    return {"rows": rows, "dfu": dfu, "table_gal": table, "gal": gal, "min_gal": min_gal,
            "dims": C.ggi_dims(gal) if gal else None, "sinks": sinks,
            "cwv": DR.size_for(DR.CWV_DFU, dfu), "branch": DR.size_for(DR.BRANCH_DFU, dfu),
            "vent": DR.vent_size(DR.size_for(DR.BRANCH_DFU, dfu))}


def san_calc(sc_or_insts):
    """DFU on the sanitary (non-grease) line: hand sinks; the drain and vent sizes they need."""
    insts = getattr(sc_or_insts, "insts", sc_or_insts)
    rows = [(i.name, _fixture_dfu(i.key, i)[0]) for i in insts if i.key == "hand_sink"]
    dfu = sum(r[1] for r in rows)
    br = DR.size_for(DR.BRANCH_DFU, dfu)
    return {"rows": rows, "dfu": dfu, "branch": br, "drain": DR.size_for(DR.DRAIN_DFU, dfu),
            "vent": DR.vent_size(br)}


def light_calc(cfg, W, D):
    """Lumen method: troffers for FOOD_FC average maintained (FDA 6-303.11 50 fc where food is prepared)."""
    area = L.area(cfg, W, D) / 144.0
    per = C.TROFFER_LM * C.LIGHT_CU * C.LIGHT_LLF
    n = int(math.ceil(C.FOOD_FC * area / per - 1e-9)) if area else 0
    return {"n": max(n, 1), "fc": max(n, 1) * per / area if area else 0.0, "area": area, "per": per}


def fan_calc(cfg, sc, duct_len_in=None):
    """Exhaust fan: hood cfm at the external static of hood + grease duct + curb / discharge."""
    h = hood_calc(cfg, sc)
    if h is None:
        return None
    cfm = h["unit_cfm"]                             # one fan, its collar and its duct
    roof = roof_h(cfg)
    L_in = duct_len_in if duct_len_in is not None else max(roof - (C.HOOD_BOTTOM + C.HOOD_HEIGHT + 6.0), 12.0)
    d = h["duct_round"]
    v = cfm / (math.pi * (d / 24.0) ** 2) if cfm else 0.0
    # ASHRAE friction (round, galvanised / welded black steel), in. w.c. per 100 ft
    f100 = 0.109136 * cfm ** 1.9 / d ** 5.02 if cfm else 0.0
    duct_sp = f100 * (L_in / 12.0) / 100.0
    vp = (v / 4005.0) ** 2
    sp = C.HOOD_SP + duct_sp + 0.5 * vp + 0.1         # hood, duct, entry / curb, discharge allowance
    return {"cfm": cfm, "duct": d, "fpm": v, "duct_sp": duct_sp, "sp": sp, "len_in": L_in, "vp": vp, "units": h["units"]}


def roof_h(cfg):
    r = getattr(cfg, "roof_h", None)
    return float(r) if r else float(cfg.ceiling_h) + C.ROOF_ABOVE_CEILING


def cooling_calc(cfg, sc_or_insts, W, D, n_lights=None):
    """Kitchen cooling load (ASHRAE Fundamentals ch. 18, simplified): appliances (hooded: radiant share; unhooded:
    sensible factors), lights, people, roof / wall allowance. Returns Btu/h, tons, supply cfm and terminals."""
    insts = getattr(sc_or_insts, "insts", sc_or_insts)
    rows = []
    S_ = 0.0
    hooded = set(i.key for i in insts if i.eq.hood == "required")
    for i in insts:
        e = i.eq
        if i.key in hooded or e.mount == C.HOOD:
            f = C.HOODED_RADIANT.get(i.key, C.HOODED_RADIANT_DEFAULT)
            q = (e.gas + e.kw * 3412.0) * f
            if q:
                rows.append((i.name, q, u"hooded, {0:.1%} of input".format(f)))
                S_ += q
        elif i.key in C.UNHOODED_SENS and e.kw:
            q = e.kw * 3412.0 * C.UNHOODED_SENS[i.key]
            rows.append((i.name, q, u"unhooded {0:g} kW x {1:g}".format(e.kw, C.UNHOODED_SENS[i.key])))
            S_ += q
    nl = n_lights if n_lights is not None else len([i for i in insts if i.key == "light"])
    ql = nl * C.TROFFER_W * 3.412
    rows.append((u"Lights", ql, u"{0} x {1:g} W".format(nl, C.TROFFER_W)))
    staff = int(getattr(cfg, "staff", 2) or 0)
    qp = staff * C.PEOPLE_GAIN[0]
    lat = staff * C.PEOPLE_GAIN[1]
    rows.append((u"People", qp, u"{0} x {1:g} S + {2:g} L".format(staff, C.PEOPLE_GAIN[0], C.PEOPLE_GAIN[1])))
    area = L.area(cfg, W, D) / 144.0
    qe = area * C.ENVELOPE_BTU_SF
    rows.append((u"Roof / walls", qe, u"{0:.0f} sf x {1:g}".format(area, C.ENVELOPE_BTU_SF)))
    S_ += ql + qp + qe
    tot = (S_ + lat) * 1.10                    # 10 % safety
    tons = tot / 12000.0
    unit = next((t for t in C.RTU_TONS if t >= tons - 1e-6), C.RTU_TONS[-1])
    cfm = S_ * 1.10 / (1.08 * C.COOL_DT)
    cfm = max(50.0 * math.ceil(cfm / 50.0), 200.0)
    return {"rows": rows, "sensible": S_, "latent": lat, "total": tot, "tons": tons, "unit_tons": unit,
            "cfm": cfm, "supplies": max(1, int(math.ceil(cfm / C.SUP_DIFF_CFM - 1e-9))),
            "returns": max(1, int(math.ceil(cfm / C.RET_GRILLE_CFM - 1e-9)))}


def load_calc(sc):
    gas = sum(i.eq.gas for i in sc.insts)
    kw = sum(i.eq.kw for i in sc.insts)
    return {"gas_btu": gas, "kw": kw}


def calcs(cfg, sc):
    return {"hood": hood_calc(cfg, sc), "hw": hw_calc(cfg, sc), "gi": gi_calc(cfg, sc), "load": load_calc(sc),
            "san": san_calc(sc), "fan": fan_calc(cfg, sc), "cool": cooling_calc(cfg, sc, sc.W, sc.D),
            "light": light_calc(cfg, sc.W, sc.D)}


# ---------------------------------------------------------------------------
# Rules
# ---------------------------------------------------------------------------
def clear_depth(sc, it):
    """How deep the aisle in front of `it` is (at least WORK_WIDTH, or the item width, of it free)."""
    others = [o.body for o in sc.solids() if o is not it]
    need = L.need_width(it)
    room = (sc.D if S.horiz(it.wall) else sc.W) - it.y0 - it.d
    if type(it.wall) is S.Wall:
        b = S.base(it.wall)
        room = (sc.D - it.wall.at if b == "back" else sc.W - it.wall.at if b == "left" else it.wall.at) - it.y0 - it.d
    out = L.notch(sc.cfg, sc.W, sc.D)
    if out is not None:
        others.append(out)
    lo, hi = 0.0, max(room, 0.0)

    def ok(t):
        z = S.wall_rect(it.wall, it.lo, it.hi, it.y0 + it.d, it.y0 + it.d + t, sc.W, sc.D)
        return L.free_width(z, it.wall, others) >= need - TOL
    if ok(hi):
        return hi
    for _ in range(14):
        mid = (lo + hi) / 2.0
        if ok(mid):
            lo = mid
        else:
            hi = mid
    return lo


def r_fit(sc):
    out = []
    for key, why in sc.failures:
        out.append(Check(False, "fit", why, keys=(key,), group=u"Layout"))
    bad = [i for i in sc.solids() if not L.inside(i.body, sc.W, sc.D, 0.5)]
    out.append(Check(not bad, "fit", u"Every item is inside the room" if not bad else
                     u"Outside the room: " + u", ".join(_name(i) for i in bad), keys=[i.key for i in bad],
                     group=u"Layout"))
    clash = []
    sol = sc.solids()
    for a in range(len(sol)):
        for b in range(a + 1, len(sol)):
            if sol[a].source == sol[b].source == "block":
                continue                               # a column in the jog it makes
            if L.overlaps(sol[a].body, sol[b].body, 0.5):
                clash.append((sol[a], sol[b]))
    for a, b in clash:
        out.append(Check(False, "fit", u"{0} overlaps {1}".format(_name(a), _name(b)), keys=(a.key, b.key),
                         group=u"Layout"))
    return out


def r_aisles(sc):
    out = []
    want = sc.cfg.aisle
    worst = None
    for it in sc.solids():
        if not it.eq.work:
            continue
        t = clear_depth(sc, it)
        if worst is None or t < worst[0]:
            worst = (t, it)
        if t < C.AISLE_MIN - TOL:
            out.append(Check(False, "aisle", u"{0}: only {1} clear in front (36\" min)".format(_name(it), ft(t)),
                             keys=(it.key,), group=u"Layout"))
        elif t < want - TOL:
            out.append(Check(False, "aisle", u"{0}: {1} clear in front ({2} wanted)".format(_name(it), ft(t), ft(want)),
                             "warn", keys=(it.key,), group=u"Layout"))
    if worst is not None and not out:
        out.append(Check(True, "aisle", u"Work aisles {0}+ clear in front of every item (narrowest {1})".format(
            ft(want), ft(worst[0])), group=u"Layout"))
    if L.notch(sc.cfg, sc.W, sc.D) is not None:
        for wall, inner, w, n in zip(("back", L.outer_side(sc.cfg)), ("front", L.inner_side(sc.cfg)), L.wings(sc.cfg),
                                     (u"hood", u"side")):
            if sc.cfg.stands(inner):
                continue                              # measured between the equipment above
            need = max([i.y0 + i.d for i in sc.solids() if i.wall == wall] or [0.0]) + C.AISLE_MIN
            if w < need - 0.5:
                out.append(Check(False, "aisle", u"The {0} wing is {1} deep: its 36\" aisle reaches {2} past the open edge into "
                                 u"the store".format(n, ft(w), ft(need - w)), "warn", group=u"Layout"))
    ds = sc.doors()
    if ds:
        zs = [z for d in ds for z in d.zones(sc.W, sc.D, C.AISLE_MIN)]
        bad = [i for i in sc.solids() if any(L.overlaps(i.body, z) for _n, z in zs)]
        out.append(Check(not bad, "IBC 1005 / 1010", u"Door approach clear" if not bad else
                         u"Door approach blocked by " + u", ".join(_name(i) for i in bad),
                         keys=[i.key for i in bad], group=u"Layout"))
    return out


def r_hood(sc):
    out = []
    h = sc.hood
    need = [i for i in sc.insts if i.eq.hood == "required"]
    if h is None:
        if need:
            out.append(Check(False, "IMC 507.2", u"Grease-producing appliances need a Type I hood: " +
                             u", ".join(_name(i) for i in need), keys=[i.key for i in need], group=u"Hood & exhaust"))
        return out
    hb = h.body
    for i in need:
        b = i.body
        open_lo = hb[0] > TOL
        open_hi = hb[2] < sc.W - TOL
        msgs = []
        if not L.overlaps(b, hb):
            msgs.append(u"not under the hood")
        else:
            if (b[0] - hb[0]) < (C.HOOD_OVERHANG - TOL if open_lo else -TOL):
                msgs.append(u"{0} side overhang".format(ft(max(b[0] - hb[0], 0.0))))
            if (hb[2] - b[2]) < (C.HOOD_OVERHANG - TOL if open_hi else -TOL):
                msgs.append(u"{0} side overhang".format(ft(max(hb[2] - b[2], 0.0))))
            if (hb[3] - b[3]) < C.HOOD_OVERHANG - TOL:
                msgs.append(u"{0} front overhang".format(ft(max(hb[3] - b[3], 0.0))))
        if msgs:
            out.append(Check(False, "IMC 507.12", u"{0}: {1} (6\" min on open sides)".format(_name(i), u", ".join(msgs)),
                             keys=(i.key, "hood"), group=u"Hood & exhaust"))
    if need and not out:
        out.append(Check(True, "IMC 507.12", u"Hood covers the cook line with 6\"+ overhang ({0} hood, {1} of "
                         u"appliances)".format(ft(h.w), ft(sum(i.w for i in need))),
                         group=u"Hood & exhaust"))
    bad = [i for i in sc.solids() if i.eq.hood == "no" and L.overlaps(i.body, hb, 1.0)]
    for i in bad:
        out.append(Check(False, "IMC 507", u"{0} stands under the hood".format(_name(i)), "warn" if not i.eq.cold
                         else "fail", keys=(i.key,), group=u"Hood & exhaust"))
    top = h.z1
    ch = sc.cfg.ceiling_h
    out.append(Check(ch >= top - TOL, "IMC 507.9", u"Ceiling {0}, hood top {1}; keep 18\" to combustibles "
                     u"(0\" to noncombustible / listed enclosure)".format(ft(ch), ft(top)),
                     "info" if ch >= top - TOL else "fail", group=u"Hood & exhaust"))
    cold = [i for i in sc.solids() if i.eq.cold and any(L.rect_dist(i.body, a.body) < 24.0 - TOL for a in need)]
    for i in cold:
        out.append(Check(False, "practice", u"{0} within 24\" of the cook line (heat load on refrigeration)".format(
            _name(i)), "warn", keys=(i.key,), group=u"Hood & exhaust"))
    return out


def r_flame(sc):
    out = []
    fryers = [i for i in sc.insts if i.eq.fryer]
    flames = [i for i in sc.insts if i.eq.open_flame]
    baffles = [i for i in sc.insts if i.key == "baffle"]
    for f in fryers:
        for o in flames:
            d = L.rect_dist(f.body, o.body)
            if d >= C.FRYER_FLAME_GAP - TOL:
                continue
            lo_, hi_ = min(f.hi, o.hi), max(f.lo, o.lo)
            has = any(b.wall == f.wall and lo_ - 1.0 <= b.along <= hi_ + 1.0 for b in baffles)
            out.append(Check(has, "NFPA 96 12.1.2.3", u"{0} {1} from {2}: {3}".format(
                _name(f), ft(d), _name(o), u"steel baffle 8\" high fitted" if has else u"needs 16\" or a steel baffle"),
                keys=(f.key, o.key), group=u"Hood & exhaust"))
    return out


def r_exhaust(sc):
    out = []
    h = sc.hood
    if h is None:
        return out
    c = hood_calc(sc.cfg, sc)
    units = u"" if c["units"] < 2 else u"; {0} exhaust units of {1:,.0f} cfm (3,000 cfm each at most), collars " \
        u"{2} apart".format(c["units"], c["unit_cfm"], ft(c["spacing"]))
    out.append(Check(True, "IMC 507.13", u"Exhaust {0:,.0f} cfm: {1} duty, {2:.0f} cfm/ft x {3}{4}".format(
        c["exhaust_cfm"], c["duty"], c["cfm_per_ft"], ft(h.w), units), "info", group=u"Hood & exhaust"))
    v = c["v_round"]
    out.append(Check(C.DUCT_V_MIN <= v <= C.DUCT_V_MAX, "IMC 506.3.4",
                     u"Grease duct{3} {0:.0f}\" round ({1:.0f}\"x{1:.0f}\"), {2:,.0f} fpm (500 fpm min, 2,000 design); "
                     u"16 ga steel, liquid-tight welded, to an upblast fan 40\" above the roof, 10 ft from intakes and "
                     u"lot lines (IMC 506.3.13)".format(c["duct_round"], c["duct_square"], v,
                                                        u" (each)" if c["units"] > 1 else u""),
                     "info" if C.DUCT_V_MIN <= v <= C.DUCT_V_MAX else "fail", group=u"Hood & exhaust"))
    out.append(Check(True, "IMC 508.1", u"Makeup air {0:,.0f} cfm ({1:.0f}%), {2:,.0f} cfm transferred from the "
                     u"store; MUA interlocked with the exhaust fan".format(
                         c["mua_cfm"], sc.cfg.mua_fraction * 100.0, c["transfer_cfm"]), "info", group=u"Hood & exhaust"))
    muas = sc.of("mua")
    if sc.cfg.mua and getattr(sc.cfg, "mua_mode", "ceiling") == "hood":
        out.append(Check(True, "IMC 508.1", u"Makeup air through the hood's front-face supply plenum (listed hood)",
                         "info", group=u"Hood & exhaust"))
    elif sc.cfg.mua or muas:
        near = [m for m in muas if L.rect_dist(m.body, h.body) < C.MUA_MIN_FROM_HOOD - TOL]
        out.append(Check(len(muas) >= c["diffusers"] and not near, "IMC 508.1",
                         u"{0} makeup air diffuser(s) for {1} needed, {2}".format(
                             len(muas), c["diffusers"],
                             u"6 ft+ from the hood" if not near else u"{0} too close to the hood".format(len(near))),
                         "warn", keys=[m.key for m in near], group=u"Hood & exhaust"))
    return out


def _manhattan(p, q):
    return abs(p[0] - q[0]) + abs(p[1] - q[1])


def r_handsinks(sc):
    out = []
    hs = sc.of("hand_sink")
    G = u"Hand sinks"
    if not hs:
        return out                    # reported (with a suggested spot) under Required items
    lim = sc.cfg.handsink_dist
    far = []
    wk = L.room_walk(sc.cfg, sc.W, sc.D, sc.solids())        # walked round the equipment, not through it
    for st in [i for i in sc.solids() if i.eq.station]:
        p = st.front_point(sc.W, sc.D)
        best = min(wk.dist(p, h.front_point(sc.W, sc.D)) for h in hs)
        if best > lim + TOL:
            far.append((st, best))
    for st, d in far:
        out.append(Check(False, "FDA 5-204.11", u"{0}: nearest hand sink {1} walk away, round the equipment ({2} max, local)".format(
            _name(st), ft(d), ft(lim)), keys=(st.key,), group=G))
    if not far:
        out.append(Check(True, "FDA 5-204.11", u"Every food station within a {0} walk of a hand sink, round the equipment ({1} hand sinks)".format(
            ft(lim), len(hs)), group=G))
    for h in hs:
        need = getattr(h, "guard_need", None)
        if need is None:
            need = L.splash_needs(h, sc.insts, sc.cfg.splash_trigger)
        miss = [s for s in need if s not in h.guards]
        if need:
            out.append(Check(not miss, "FDA 5-203.11 / local",
                             u"{0}: within {1} of food / warewashing - splash guard {2}".format(
                                 _name(h), ft(sc.cfg.splash_trigger),
                                 u"fitted ({0:g}\" high)".format(C.SPLASH_HEIGHT) if not miss else u"needed"),
                             keys=(h.key,), group=G))
    out.append(Check(True, "FDA 5-202.12 / 6-301", u"Hand sinks: 100 F min tempered water (ASSE 1070, 110 F max), "
                     u"soap, paper towels, handwashing sign, waste can; used for handwashing only", "info", group=G))
    return out


def r_splash(sc):
    """Cleaning sinks 12" from cooking, prep and refrigeration, or a splash guard on that side."""
    out, G = [], u"Cleaning"
    sinks = [i for i in sc.insts if i.key in C.CLEAN_KEYS]
    gap = getattr(sc.cfg, "splash_gap", C.SINK_GAP)
    for s in sinks:
        near = [o for o in sc.solids() if L.dry(o.eq) and L.rect_dist(s.body, o.body) < gap - TOL]
        if near:
            ok = not [x for x in L.wash_needs(s, sc.insts, gap) if x not in s.guards]
            out.append(Check(ok, "FDA 3-305.11", u"{0}: {1} from {2}, splash guard {3}".format(
                _name(s), ft(min([L.rect_dist(s.body, o.body) for o in near])), u", ".join([_name(o) for o in near]),
                u"fitted" if ok else u"needed (or {0:g}\")".format(gap)), "ok" if ok else "warn", keys=(s.key, near[0].key),
                group=G))
    if sinks and not out:
        out.append(Check(True, "FDA 3-305.11", u"Cleaning sinks {0:g}\" or more from cooking, prep and refrigeration".format(gap),
                         group=G))
    tc = sc.of("three_comp")
    if tc and getattr(sc.cfg, "dry_shelf", True):
        up = sc.of("dry_shelf")
        out.append(Check(bool(up), "FDA 4-901.11", u"Utensils dry on the wall shelf above the 3-compartment sink" if up else
                         u"No drying shelf above the 3-compartment sink", "ok" if up else "warn", keys=("three_comp",), group=G))
    return out


def r_plumbing(sc):
    out = []
    G = u"Plumbing"
    tc = sc.of("three_comp")
    if not tc:
        out.append(Check(False, "FDA 4-301.12", u"No 3-compartment sink (or dish machine) for warewashing", group=G))
    for t in tc:
        b = getattr(t.eq, "bowl", None)
        txt = u"3-compartment sink: {0}\"x{0}\" bowls, two {1:g}\" drainboards".format(b, t.eq.drainboard) if b and \
            t.source == "plan" else u"3-compartment sink present - verify bowls fit the largest utensil, drainboards both ends"
        out.append(Check(True, "FDA 4-301.12 / 4-301.13", txt, "info" if t.source != "plan" else "ok",
                         keys=(t.key,), group=G))
    if not sc.of("mop_sink"):
        out.append(Check(False, "FDA 5-203.13", u"No mop / service sink", group=G))
    else:
        out.append(Check(True, "FDA 5-203.13", u"Mop basin with vacuum breaker on the hose connection", group=G))
    fs = sc.of("floor_sink")
    for it in [i for i in sc.insts if i.eq.indirect]:
        dp = S.wall_point(it.wall, it.along, it.y0 + it.d, sc.W, sc.D)
        ok = any(L.pt_rect_dist(dp, f.body) <= C.INDIRECT_MAX + TOL for f in fs)
        out.append(Check(ok, "IPC 802", u"{0}: indirect waste {1}".format(
            _name(it), u"to a floor sink, air gap 2x pipe dia (1\" min)" if ok else u"has no floor sink within 4 ft"),
            keys=(it.key,), group=G))
    gen = [f for f in fs if f.role == "floor drain"] if sc.cfg is not None else []
    if not fs:
        out.append(Check(False, "local health / IPC 1002.4", u"No floor sinks / floor drains", "warn", group=G))
    elif not gen and all(f.source == "plan" for f in fs) and sc.cfg.floor_drain:
        out.append(Check(False, "local health", u"No floor drain for cleaning", "warn", group=G))
    else:
        out.append(Check(True, "IPC 1002.4", u"{0} pan-type floor sink(s) 12\"x12\", trap primers".format(len(fs)),
                         group=G))
    wh = sc.of("water_heater")
    c = hw_calc(sc.cfg, sc)
    if not wh:
        out.append(Check(False, "FDA 5-103.12", u"No water heater in the kitchen (hot water must be supplied)",
                         "warn", group=G))
    else:
        w = wh[0]
        n = c["units"]
        out.append(Check(n <= len(wh), "FDA 5-103.12", u"Hot water peak {0:.1f} gpm (mixed use temps, diversity) vs {1:.1f} gpm "
                         u"per tankless unit at {2:.0f} F rise: {3} unit(s) needed{4}".format(
                             c["peak_gpm"], c["unit_gpm"], c["dt"], n,
                             u"; 3-comp fill {0:.0f} gal in {1:.0f} min".format(c["fill_gal"], c["fill_min"])
                             if c["fill_gal"] else u""), "warn", keys=("water_heater",), group=G))
        az = w.zones.get("access")
        blk = [i for i in sc.solids() if az is not None and L.overlaps(az, i.body) and i.z1 > L.access_low(w)]
        out.append(Check(not blk, "IFGC 306 / maker", u"Water heater 30\"x30\" service space {0}".format(
            u"clear" if not blk else u"blocked by " + u", ".join(_name(i) for i in blk)), "warn",
            keys=("water_heater",), group=G))
        wp = S.wall_point(w.wall, w.along, 0.0, sc.W, sc.D)
        rec = [i for i in sc.insts if i.key in ("floor_sink", "mop_sink")]
        ok = any(L.pt_rect_dist(wp, r.body) <= C.WH_DRAIN_MAX + TOL for r in rec)
        out.append(Check(ok, "IPC 504.6", u"T&P relief to {0}".format(
            u"an indirect receptor within 6 ft" if ok else u"a receptor - none within 6 ft"), "warn",
            keys=("water_heater",), group=G))
    g = gi_calc(sc.cfg, sc)
    if g["rows"]:
        gi = sc.of("grease_int")
        has = bool(gi)
        txt = u"Gravity grease interceptor {0:,} gal outside (precast concrete): {1:g} DFU -> {2:,} gal by UPC Table " \
              u"1014.3.6, {3:,} gal minimum{4}".format(g["gal"], g["dfu"], g["table_gal"], g["min_gal"],
                                                      u"" if has else u" - NOT PLACED")
        ok = has and g["gal"] >= g["table_gal"]
        out.append(Check(ok, "IPC 1003.3 / 709", txt, "fail" if not has else "warn", keys=("grease_int",), group=G))
    return out


def r_fire(sc):
    out = []
    G = u"Fire protection"
    h = sc.hood
    if h is None:
        return out
    sup = sc.of("ansul")
    if not sup:
        planned = h.source == "plan"
        out.append(Check(False, "NFPA 96 10.1 / NFPA 17A", u"No hood suppression system" if planned else
                         u"No suppression cabinet found - verify the wet-chemical system on the hood",
                         "fail" if planned else "warn", group=G))
    else:
        out.append(Check(True, "NFPA 96 10.1 / 10.4 / UL 300", u"Wet-chemical suppression over every appliance; "
                         u"actuation shuts off gas (mechanical reset valve) and power under the hood (shunt trip)",
                         group=G))
    z = supp_calc(sc)
    if z:
        out.append(Check(True, "UL 300 / NFPA 17A", u"Suppression size: {0} flow points (plenum, duct, appliances) -> {1} "
                         u"({2:g} gal); the listed manufacturer's design governs".format(z["flow"], z["text"], z["gal"]),
                         "info", keys=("ansul",), group=G))
    ps = sc.of("pull_station")
    if not ps:
        out.append(Check(False, "IFC 904.13.1.1", u"No manual pull station", group=G))
    for p in ps:
        d = L.rect_dist(p.body, h.body)
        ok = C.PULL_MIN - TOL <= d <= C.PULL_MAX + TOL
        where = u" (outside the kitchen door)" if p.source == "exterior" else u""
        if not ok and p.source == "exterior":
            out.append(Check(False, "IFC 904.13.1.1", u"Pull station: locate it in the egress path beyond the kitchen "
                             u"door, 10-20 ft from the hood (shown at the door, {0} away)".format(ft(d)), "warn",
                             keys=("pull_station",), group=G))
        else:
            far = not ok and sc.door is not None and sc.door.opening     # open kitchen: its place is in the store
            out.append(Check(ok, "IFC 904.13.1.1", u"Pull station {0} from the hood{1}: 10-20 ft, in the path of "
                             u"egress{2}".format(ft(d), where, u" - move it to the store wall on the way out" if far
                                                 else u""), "warn" if far else "fail", keys=("pull_station",), group=G))
    ks = sc.of("k_ext")
    need = [i for i in sc.insts if i.eq.hood == "required"]
    if not ks:
        out.append(Check(False, "NFPA 10 6.6.2", u"No Class K extinguisher", group=G))
    elif need:
        d = max(min(_manhattan(k.centre(), a.centre()) for k in ks) for a in need)
        out.append(Check(d <= C.K_EXT_MAX + TOL, "NFPA 10 6.6.2 / IFC 906.4",
                         u"Class K extinguisher {0} from the farthest appliance (30 ft max travel)".format(ft(d)),
                         keys=("k_ext",), group=G))
    if not sc.of("horn_strobe"):
        out.append(Check(False, "NFPA 72 / IFC 907", u"No horn/strobe in the kitchen", "warn", group=G))
    if not sc.of("heat_det"):
        out.append(Check(False, "NFPA 72 17.6", u"No heat detector (use heat, not smoke, in cooking areas)", "warn",
                         group=G))
    out.append(Check(True, "IFC 904.3.5 / NFPA 72", u"Suppression actuation reports to the fire alarm panel; "
                     u"hood fan keeps running on actuation (NFPA 96 8.2.3)", "info", group=G))
    return out


def r_loads(sc):
    ld = load_calc(sc)
    out = []
    if ld["gas_btu"]:
        out.append(Check(True, "IFGC 402", u"Connected gas load {0:,.0f} Btu/h (makeup air heat not included) - size the gas service; every appliance has its "
                         u"own regulator and shutoff (IFGC 410, 409.5)".format(
            ld["gas_btu"]), "info", group=u"Utilities"))
    if ld["kw"]:
        out.append(Check(True, "NEC 220", u"Connected kitchen equipment {0:.1f} kW; GFCI receptacles in the kitchen "
                         u"(NEC 210.8(B))".format(ld["kw"]), "info", group=u"Utilities"))
    return out


def r_power(sc):
    """Circuits: every powered item on its own, the panel's load (the missing outlets are under Required items)."""
    from commkitchen import elec as E
    G = u"Electrical"
    if sc.cfg is None or not sc.insts:
        return []
    try:
        cs = E.circuits(sc)
    except Exception as ex:
        return [Check(False, "NEC", u"Circuits not planned: {0}".format(ex), "warn", group=G)]
    if not cs:
        return []
    sc.circuits = cs
    p = E.panel_load(sc.cfg, cs)
    out = [Check(True, "NEC 210.8(B) / 422.31", u"{0} circuits: {1} plugged through GFCI, {2} wired direct with a "
                 u"disconnect, {3} for lights, outlets, hood and roof units".format(
                     len(cs), len([c for c in cs if c.kind == "plug"]), len([c for c in cs if c.kind == "hard" and c.cooking]),
                     len([c for c in cs if not c.cooking])), "info", group=G),
           Check(True, "NEC 220.56", u"Kitchen panel: {0:.1f} kVA connected, {1:.1f} kVA demand ({2:.0f}% on the kitchen "
                 u"equipment) = {3:.0f} A at {4}; {5} A main, {6} spaces".format(
                     p["connected"] / 1000.0, p["demand"] / 1000.0, p["factor"] * 100.0, p["amps"],
                     sc.cfg.service, p["main"], p["spaces"]), "info", group=G)]
    hot = [c for c in cs if c.cooking and "shunt" in c.note]
    if hot:
        out.append(Check(True, "NFPA 96 10.4.2", u"Shunt trip on suppression: " + u", ".join(sorted(set(
            c.label for c in hot))), "info", group=G))
    return out


def supp_calc(sc):
    """Wet-chemical system size: flow numbers of the nozzles over the plenum, duct and appliances; 3 gal tank = 11,
    1.5 gal = 5 (typical UL 300 pre-engineered system - the listed design governs)."""
    h = sc.hood
    if h is None:
        return None
    n = int(math.ceil(h.w / 120.0 - 1e-9)) + 2                    # plenum: one per 10 ft; duct collar: 2
    for i in sc.insts:
        if i.eq.hood == "required" and L.overlaps(i.body, h.body, 1.0):
            n += 2 if (i.eq.fryer or i.w >= 30.0) else 1
    big, rest = n // 11, n % 11
    small = 0
    if rest > 5:
        big += 1
    elif rest:
        small = 1
    gal = big * 3.0 + small * 1.5
    txt = u" + ".join([x for x in (u"{0} x 3 gal".format(big) if big else u"", u"1 x 1.5 gal" if small else u"") if x])
    return {"flow": n, "gal": gal, "tanks": big + small, "text": txt}


def _planned(sc):
    if getattr(sc, "replan", False):
        return bool(sc.insts)
    return bool(sc.insts) and all(i.source in ("plan", "exterior") for i in sc.insts)


def r_mep(sc):
    """Checks on the planned piping and ductwork (a kitchen laid out here; a model read from Revit is not
    re-routed)."""
    out = []
    if not _planned(sc) or sc.cfg is None:
        return out
    from commkitchen import mep as M
    try:
        mp = M.get(sc)
    except Exception as ex:                       # the planner must never stop the checks
        out.append(Check(False, "MEP", u"Piping / duct plan failed: {0}".format(ex), "warn", group=u"MEP"))
        return out
    d = mp.data
    GX, GP, GG, GW, GC = u"Exhaust & makeup air", u"Drainage & venting", u"Gas", u"Water", u"Cooling & lighting"
    # exhaust: fan at the hood cfm, duct velocity, static, separation from intakes
    if sc.hood is not None and sc.of("exh_fan"):
        f = fan_calc(sc.cfg, sc, d.get("exhaust_len"))
        okv = C.DUCT_V_MIN <= f["fpm"] <= C.DUCT_V_MAX
        out.append(Check(okv, "IMC 506.3.4 / NFPA 96 8.2", (u"{0} upblast exhaust fans on the roof, each: ".format(
                         f["units"]) if f["units"] > 1 else u"Upblast exhaust fan on the roof: ") + u"{0:,.0f} cfm at {1:.2f}\" w.c. "
                         u"(hood {2:g} + {3:.0f}\" of {4:.0f}\" welded grease duct {5:.3f} + curb / discharge); duct "
                         u"{6:,.0f} fpm (500 min)".format(f["cfm"], f["sp"], C.HOOD_SP, f["len_in"], f["duct"],
                                                          f["duct_sp"], f["fpm"]),
                         "fail" if f["fpm"] < C.DUCT_V_MIN else "warn", keys=("exh_fan",), group=GX))
        fans = sc.of("exh_fan")
        for k, what in (("mua_unit", u"makeup air unit"), ("rtu", u"rooftop cooling unit")):
            for u_ in sc.of(k):
                dist = min(L.rect_dist(fan.body, u_.body) for fan in fans)
                out.append(Check(dist >= C.INTAKE_SEP - TOL, "IMC 506.3.13.3 / NFPA 96 7.8.2",
                                 u"Exhaust fan {0} from the {1} intake (10 ft min)".format(ft(dist), what),
                                 keys=("exh_fan", k), group=GX))
        if "vtr" in d:
            far = d["vtr"][2] >= C.INTAKE_SEP - TOL
            out.append(Check(True, "IPC 903.5", u"Vent through roof {0} from the air intakes{1}".format(
                ft(d["vtr"][2]), u"" if far else u": carried up {0}, 3 ft above them".format(ft(d["vtr"][3]))), group=GP))
    if sc.of("mua_unit"):
        h = hood_calc(sc.cfg, sc)
        if h:
            out.append(Check(True, "IMC 508.1.1", u"Makeup air unit {0:,.0f} cfm, ducted to the {1}; interlocked to "
                             u"start with the exhaust fan, tempered supply".format(
                                 h["mua_cfm"], u"hood front plenum" if sc.cfg.mua_mode == "hood" else
                                 u"ceiling diffusers"), "info", keys=("mua_unit",), group=GX))
    # drainage
    for name, arm in d.get("hand_trap_arms", []):
        out.append(Check(arm <= 60.0 + TOL, "IPC 909.1", u"{0}: trap arm {1:.0f}\" to the vent (1-1/2\": 5 ft max)".format(
            name, arm), keys=("hand_sink",), group=GP))
    drops = [t[1:] for t in d.get("drops", []) if t[0] == "grease"]
    if drops:
        worst = max(drops, key=lambda t: t[1])
        out.append(Check(worst[1] <= 96.0 + TOL, "IPC 912.2.1", u"Combination waste and vent: trap-to-horizontal "
                         u"drops {0:.0f}\" max ({1}), 8 ft limit; branches 1/4\" per ft, into the drain at 45 degrees".format(
                             worst[1], worst[0]), group=GP))
    for key, dia, _y, zw, sl, n in d.get("spines", []):
        out.append(Check(True, "IPC 704.1 / 708", u"{0}: {1:g}\" below the slab at 1/4\" per ft, {2} branch(es), "
                         u"invert {3:.0f}\" at the wall; cleanouts at the upper end and outside".format(
                             mp.net(key).label if mp.net(key) else key, dia, n, -zw), "info", group=GP))
    sz = d.get("dfu_sizes")
    if sz:
        ok = sz["grease_main"] >= sz["grease_req"] and sz["cwv_vent"] >= sz["cwv_vent_req"]
        out.append(Check(ok, "IPC 709 / 915.2.2 / 906.2", u"Grease waste {0:g} DFU: combination waste and vent "
                         u"{1:g}\" needed, {2:g}\" used (4\" min. for the interceptor line); its dry vent {3:g}\" needed "
                         u"(half the drain, 1-1/4\" min.), {4:g}\" used, rising 6\" over the flood rim before it turns "
                         u"(915.2.3)".format(sz["grease_dfu"], sz["grease_req"], sz["grease_main"], sz["cwv_vent_req"],
                                              sz["cwv_vent"]), "fail", keys=("grease_int",), group=GP))
        if sz["san_dfu"]:
            ok = sz["san_main"] >= sz["san_req"] and sz["hand_vent"] >= sz["hand_vent_req"]
            out.append(Check(ok, "IPC 710.1 / 906.2", u"Sanitary {0:g} DFU: drain {1:g}\" needed, {2:g}\" used "
                             u"(3\" min. under the slab); hand sink vents {3:g}\" needed, {4:g}\" used".format(
                                 sz["san_dfu"], sz["san_req"], sz["san_main"], sz["hand_vent_req"], sz["hand_vent"]),
                             "fail", keys=("hand_sink",), group=GP))
        out.append(Check(True, "IPC 903.2", u"Vent through the roof 3\" min. where the design temperature is below "
                         u"0 F (frost closure); the vents tie in above the flood rims (905.4), taken off above the "
                         u"drain's centreline (905.2)", "info", group=GP))
        out.append(Check(True, "IPC 706.3 / Table 706.3", u"Fittings: branches join the horizontal drains at 45 "
                         u"degrees in the direction of flow (wye), or square through a combination wye and 1/8 bend; "
                         u"sanitary tees only where a level arm meets a vertical pipe; long sweeps from vertical to "
                         u"horizontal under 3\"", "info", group=GP))
    acc = [i for i, it in enumerate(sc.insts) if it.key in ("grease_int", "insp_chamber")]
    for key, c in sorted(M.cleanouts(mp, access=acc).items()):
        ok = c["far"] <= 1200.0 + TOL and c["bend"] <= 480.0 + TOL
        out.append(Check(ok, "IPC 708.1.1 / 708.1.4", u"{0}: {1} cleanout(s){2}; {3} of horizontal drain from one "
                         u"at most (100 ft max), {4} from a change of direction over 45 degrees (40 ft max)".format(
                             c["label"], c["n"], u" + interceptor access" if key == "grease" and acc else u"",
                             ft(min(c["far"], 99999.0)), ft(c["bend"])), "warn", group=GP))
    if "ggi_depth" in d:
        out.append(Check(True, "IPC 1003.3", u"Grease interceptor buried {0:.0f}\" deeper than set: inlet at the "
                         u"building drain invert, outlet to the building sewer".format(d["ggi_depth"]), "info",
                         keys=("grease_int",), group=GP))
    if sc.of("water_heater"):
        out.append(Check(True, "IPC 504.6 / IMC 307", u"Water heater T&P relief and condensate piped to the mop "
                         u"sink (indirect, air gap)", "info", keys=("water_heater",), group=GP))
    # gas
    g = d.get("gas")
    if g:
        out.append(Check(True, "IFGC 402.4 Table 402.4(2)", u"Gas {0:,.0f} Btu/h = {1:.0f} cfh, longest run {2:.0f} ft: "
                         u"main {3:g}\", cook line {4:g}\", water heater {5:g}\" (black steel, 0.5 psi, 0.5\" w.c. drop)".format(
                             g["btu"], g["cfh"], g["longest_ft"], g["main"], g["cook"], g["heater"]),
                         "info", group=GG))
        out.append(Check(True, "IFGC 408.4 / 409.5", u"Sediment trap, appliance regulator and shutoff at each connection; "
                         u"manifold behind the cook line; main {0}".format(
                             u"below the slab in a vented sleeve (IFGC 404.8, 404.11)" if M.gas_floor(sc.cfg) else
                             u"above the ceiling"), "info", group=GG))
        if sc.hood is not None:
            out.append(Check(True, "NFPA 96 10.4.1 / IFGC 411", u"Gas to the hood appliances through the "
                             u"suppression system's mechanical shutoff valve (manual reset)", "info", group=GG))
    w = d.get("water")
    if w:
        out.append(Check(True, "IPC 604 / Appendix E", u"Cold {0:g} WSFU {1:.1f} gpm: {2:g}\" main; hot {3:g} WSFU "
                         u"{4:.1f} gpm: {5:g}\" main (copper type L, 8 fps cold / 5 fps hot)".format(
                             w["cw_wsfu"], w["cw_gpm"], w["cw_main"], w["hw_wsfu"], w["hw_gpm"], w["hw_main"]),
                         "info", group=GW))
        out.append(Check(True, "IPC 608", u"Backflow: RPZ at the service; vacuum breakers on the mop sink hose and "
                         u"pre-rinse; air gaps on the ice machine and indirect wastes", "info", group=GW))
    # cooling and lighting
    if sc.of("rtu"):
        c = cooling_calc(sc.cfg, sc, sc.W, sc.D)
        ns, nr = len(sc.of("sup_diff")), len(sc.of("ret_grille"))
        out.append(Check(ns >= c["supplies"] and nr >= c["returns"], "IMC 403 / ASHRAE",
                         u"Cooling {0:,.0f} Btu/h -> {1:g} ton rooftop unit, {2:,.0f} cfm: {3} supply / {4} return "
                         u"terminals on their own duct network (needs {5} / {6})".format(
                             c["total"], c["unit_tons"], c["cfm"], ns, nr, c["supplies"], c["returns"]),
                         "warn", keys=("rtu",), group=GC))
    lc = light_calc(sc.cfg, sc.W, sc.D)
    nl = len(sc.of("light"))
    if nl:
        per = C.TROFFER_LM * C.LIGHT_CU * C.LIGHT_LLF
        fc = nl * per / lc["area"] if lc["area"] else 0.0
        out.append(Check(fc >= C.FOOD_FC - 0.5, "FDA 6-303.11", u"{0} sealed 2x4 LED troffers: {1:.0f} fc average "
                         u"(50 fc where food is prepared), shielded lenses (6-202.11); washable 2x4 ceiling".format(
                             nl, fc), "warn", keys=("light",), group=GC))
    g = L.ceiling_grid(sc.cfg, sc.W, sc.D, sc.hood, sc.insts)
    if g is not None:
        off = [i for i in sc.insts if i.key in L.GRID_KEYS and not g.on(i.body)]
        bu, bv = g.border()
        out.append(Check(not off, "Ceiling", u"2x4 lay-in grid, 4 ft side {0}, border tiles {1} and {2}: {3}".format(
            u"along the hood wall" if g.long_u else u"across the hood wall", C.fmt_ft_in(bu), C.fmt_ft_in(bv),
            u"troffers, diffusers and grilles in its tiles" if not off else u"{0} not in a tile ({1})".format(
                len(off), u", ".join(sorted(set([C.EQUIP[i.key].short for i in off]))))),
                         "warn", keys=tuple(sorted(set([i.key for i in off]))) or ("light",), group=GC))
    pr = M.problems(mp, clash=True)
    out.append(Check(not pr, "MEP", u"Piping and ducts: {0}".format(
        u"no clashes or short pieces" if not pr else u"{0} item(s) to check - {1}".format(len(pr), pr[0])),
        "warn", group=u"MEP"))
    return out


def r_required(sc):
    """Items the room needs and does not have - by code, by what is in it, by its design - each with a spot
    that follows the layout rules; companions left behind when their parent moved."""
    from commkitchen import assembly as A
    G = u"Required items"
    out = []
    try:
        ns = A.suggest(sc, A.needs(sc))
    except Exception as ex:
        sc.needs = []
        return [Check(False, "Assembly", u"Required items not checked: {0}".format(ex), severity="warn", group=G)]
    sc.needs = ns
    for n in ns:
        if n.key == "hood":
            continue                  # r_hood reports it
        count = u" x{0}".format(n.count) if n.count > 1 else u""
        out.append(Check(False, n.ref, u"Missing {0}{1}: {2}. Suggested spot: {3}".format(
            n.label, count, n.why, A.where(n.spot, sc.W, sc.D)), severity="fail" if n.required else "warn",
            keys=[n.key], group=G))
    for key, name, parent, dist in getattr(sc, "strays", []):
        out.append(Check(False, "Assembly", u"{0} is {1} from where it sat beside its {2} - 'Bring companions "
                                            u"back' moves it".format(name, C.fmt_ft_in(dist), parent),
                         severity="warn", keys=[key], group=G))
    if not out:
        out.append(Check(True, "FDA / IPC / NFPA", u"Every required item and companion is in the room", group=G))
    return out


def r_built(sc):
    """Checks on the piping and ductwork read from the model (Kitchen Check)."""
    b = getattr(sc, "built", None)
    if b is None:
        return []
    from commkitchen import mepcheck as MC
    try:
        return MC.check(sc, b)
    except Exception as ex:
        return [Check(False, "MEP", u"Built piping not checked: {0}".format(ex), "warn", group=u"Built MEP")]


RULES = [r_required, r_fit, r_aisles, r_hood, r_flame, r_exhaust, r_handsinks, r_splash, r_plumbing, r_fire, r_loads, r_power, r_mep,
         r_built]


def run(sc, skip=()):
    out = []
    for r in RULES:
        if r not in skip:
            out.extend(r(sc))
    return out


def broken(sc):
    """How many checks fail, the pipes and ducts (slow to lay out) aside."""
    return len([c for c in run(sc, (r_mep,)) if c.severity == "fail"])


def summary(checks):
    f = sum(1 for c in checks if c.severity == "fail")
    w = sum(1 for c in checks if c.severity == "warn")
    return f, w
