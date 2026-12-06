# -*- coding: utf-8 -*-
"""CPython verification suite for the walk-in cooler engine (lib/walkincooler).

Run:  python dev_tools/verify_walkincooler.py
"""

import ast
import os
import re
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from walkincooler import catalog as C  # noqa: E402
from walkincooler import electrical as E  # noqa: E402
from walkincooler import loadcalc as LC  # noqa: E402
from walkincooler import rules as R  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
        print("FAIL  " + msg)
    else:
        print("ok    " + msg)


def near(a, b, tol):
    return abs(a - b) <= tol


# Heatcraft "Quick Calculations" card (2009), typical load, 8 ft high, Btuh.
# Conditions: 95 F walls, 115 F ceiling, 55 F floor, 4" urethane R-25, 95 F 50 % RH air at 2x average air changes,
# product = room volume in lb (cooler in at 40 F, cp 0.90; freezer in at 0 F, cp 0.45), 1 W/ft2 lights,
# 1 person per 25,000 ft3, motors 1 HP per 12,500 ft3, 10 % safety, 16 h (35 F) / 18 h (-10 F) run time.
HC_COOLER_35 = [(6, 6, 4986), (8, 8, 6939), (8, 10, 7934), (8, 12, 8887), (10, 10, 9072), (10, 12, 10164),
                (12, 12, 11391)]
HC_COOLER_35_LARGE = [(10, 20, 14890), (20, 20, 23713)]
HC_FREEZER_M10 = [(8, 10, 8066), (8, 12, 8982), (10, 10, 9152), (10, 12, 10187), (12, 12, 11338), (10, 20, 14682),
                  (12, 20, 16246), (20, 20, 22611)]


def heatcraft_box(w, l, box_type):
    return LC.BoxDesign(w, l, 8, box_type, walls=dict(front=95.0, back=95.0, left=95.0, right=95.0),
                        ceiling=115.0, floor=55.0, inflow_f=95.0, inflow_rh=0.5, usage="typical",
                        motor_hp=w * l * 8 / 12500.0)


def test_tables():
    check(C.interp(C.AIR_CHANGES["above"], 1000) == 17.5, "air changes 1000 ft3 above 32 F")
    check(near(C.interp(C.AIR_CHANGES["above"], 700), 21.5, 1e-9), "air changes interpolate 700 ft3")
    check(C.interp(C.AIR_CHANGES["below"], 50) == 33.5, "air changes clamp small")
    check(near(C.interp(C.PEOPLE_BTU_DAY, 35.0), 21480.0, 1e-6), "people 35 F")
    check(C.motor_btuh_per_hp(0.1) == 4250.0 and C.motor_btuh_per_hp(2.0) == 3700.0, "motor heat table")
    check(C.std_ocpd_down(25.4) == 25 and C.std_ocpd_down(14.0) == 15 and C.std_ocpd_up(14.6) == 15,
          "standard OCPD rounding")
    check(C.conductor_for(23.4) == "12" and C.conductor_for(14.6) == "14", "conductor by ampacity")
    check(C.conductor_for(14.6, max_ocpd=20) == "12", "240.4(D): #14 not on 20 A")
    check(C.fmt_awg("12") == u"#12 AWG" and C.fmt_awg("1/0") == u"1/0 AWG" and C.fmt_awg("250") == u"250 kcmil",
          "AWG formatting")


def test_psychrometrics():
    w = LC.humidity_ratio(95.0, 0.5)
    check(near(w, 0.0178, 0.0004), "W at 95 F 50 %% = %.4f (ASHRAE ~0.0178)" % w)
    h = LC.enthalpy(95.0, w)
    check(near(h, 42.2, 0.6), "h at 95 F 50 %% = %.2f Btu/lb (ASHRAE ~42.2)" % h)
    check(near(LC.humidity_ratio(32.0, 1.0), 0.00379, 0.0001), "W saturated at 32 F")
    a = LC.air_heat_per_ft3(95.0, 0.5, 25.0)
    b = LC.air_heat_per_ft3(85.0, 0.5, 25.0)
    check(2.3 < a < 2.8 and b < a, "air heat per ft3 to a 25 F coil: %.2f (95 F), %.2f (85 F)" % (a, b))


def test_hand_calc():
    d = heatcraft_box(8, 10, "cooler")
    r = LC.box_load(d)
    walls = r.group_total("transmission")
    # 4 walls 288 ft2 x 0.04 x 60 x 24 + ceiling 80 x 0.04 x 80 x 24 + floor 80 x 0.04 x 20 x 24
    check(near(walls, 288 * 0.04 * 60 * 24 + 80 * 0.04 * 80 * 24 + 80 * 0.04 * 20 * 24, 0.5),
          "transmission 8x10 by hand (%.0f)" % walls)
    prod = r.group_total("product")
    check(near(prod, 640 * 0.90 * 5, 0.5), "product 8x10 by hand")
    lights = [l for l in r.lines if l.label == "Lights"][0].btu_day
    check(near(lights, 80 * 3.412 * 24, 0.5), "lights 1 W/ft2 24 h")
    check(near(r.total_day, r.subtotal * 1.10, 1e-6) and near(r.box_btuh, r.total_day / 16.0, 1e-6),
          "safety 10 % and 16 h run time")
    d2 = heatcraft_box(8, 10, "cooler")
    d2.display_doors = 4
    r2 = LC.box_load(d2)
    check(near(r2.doors_btuh, 4 * 960.0, 1e-9) and r2.group_total("transmission") < walls,
          "display doors: per-door load added, door area out of the wall")


def test_heatcraft_tables():
    for w, l, want in HC_COOLER_35:
        got = LC.box_load(heatcraft_box(w, l, "cooler")).box_btuh
        check(abs(got / want - 1.0) <= 0.08, "cooler %dx%dx8: %.0f vs Heatcraft %d (%+.1f %%)" % (
            w, l, got, want, 100 * (got / want - 1)))
    for w, l, want in HC_FREEZER_M10:
        got = LC.box_load(heatcraft_box(w, l, "freezer")).box_btuh
        check(abs(got / want - 1.0) <= 0.08, "freezer %dx%dx8: %.0f vs Heatcraft %d (%+.1f %%)" % (
            w, l, got, want, 100 * (got / want - 1)))
    for w, l, want in HC_COOLER_35_LARGE:
        d = heatcraft_box(w, l, "cooler")
        got = LC.box_load(d).box_btuh
        d.safety = 0.20
        got20 = LC.box_load(d).box_btuh
        print("info  large cooler %dx%dx8: %.0f vs Heatcraft %d (%+.1f %%); with 20 %% safety %.0f (%+.1f %%)" % (
            w, l, got, want, 100 * (got / want - 1), got20, 100 * (got20 / want - 1)))
        check(got20 >= want * 0.93, "large cooler %dx%d with the 20 %% fix within 7 %% of Heatcraft" % (w, l))


def test_selection():
    for bt in ("cooler", "freezer"):
        for w, l in ((6, 8), (8, 10), (10, 12), (12, 20)):
            d = LC.BoxDesign(w, l, 8, bt, display_doors=4 if bt == "cooler" else 0)
            s = LC.design(d)
            check(s.evap_ok and s.cu_ok, "%s %dx%d: %s x%d (%.0f) + %s (%.0f) >= %.0f Btu/h" % (
                bt, w, l, s.evaporator.model, s.evap_count, s.evap_btuh, s.condensing_unit.model, s.cu_btuh,
                s.load.required_btuh))
            check(s.condensing_unit.low_temp == (bt == "freezer") and s.evaporator.low_temp == (bt == "freezer"),
                  "%s %dx%d: temperature class of equipment" % (bt, w, l))
            check(abs(s.load.motor_hp - s.evaporator.fan_hp * s.evap_count) < 1e-9,
                  "%s %dx%d: evaporator fans fed back into the motor load" % (bt, w, l))
    cu = [u for u in C.CONDENSING_UNITS if not u.low_temp][0]
    check(cu.capacity(25.0, 95.0) == cu.btuh_rated and cu.capacity(25.0, 115.0) < cu.btuh_rated,
          "condensing unit derates with roof ambient")
    d = LC.BoxDesign(8, 30, 8, "cooler")
    e, n = LC.select_evaporators(5000.0, d)
    check(e.throw_ft * (1 if n == 1 else 2) >= 30.0, "evaporator throw reaches a 30 ft box")


def test_electrical():
    cu = [u for u in C.CONDENSING_UNITS if not u.low_temp and u.hp == 3.0][0]
    rla, fan, mca, mocp = cu.electrical("208-230/3")
    check(near(rla, 10.8, 1e-9) and near(mca, 1.25 * 10.8 + 1.1, 0.05) and mocp == 25,
          "3 HP 208/3: RLA %.1f, MCA %.1f, MOCP %d" % (rla, mca, mocp))
    d = LC.BoxDesign(28, 10, 8, "cooler", display_doors=11)
    s = LC.design(d)
    el = E.electrical(s, d, box_lights=4, door_lights=12, box_outlets=2)
    keys = [i.key for i in el.items]
    for k in ("condensing_unit", "evaporator", "door_heaters", "box_lights", "door_lights", "box_outlets",
              "roof_receptacle"):
        check(k in keys, "electrical item " + k)
    cu_c = el.circuit_for("condensing_unit")
    it = cu_c.items[0]
    check(cu_c.breaker <= it.mocp and dict(C.CU_75C)[cu_c.conductor] >= it.mca, "CU circuit: " + cu_c.describe())
    for c in el.circuits:
        check(dict(C.CU_75C)[c.conductor] >= c.amps and (c.conductor not in C.SMALL_CONDUCTOR_MAX_OCPD or
                                                          C.SMALL_CONDUCTOR_MAX_OCPD[c.conductor] >= c.breaker or
                                                          c.items[0].motor),
              "conductor fits breaker (240.4(D)): " + c.describe())
        if c.label.startswith("Lighting"):
            check(c.amps <= E.BRANCH_LIMIT_A + 1e-9 and c.breaker == 20, "120 V circuit <= 16 A: " + c.describe())
    check(E.lights_needed(80.0) == 1 and E.lights_needed(400.0) == 3, "lumen method fixture count")
    check(near(E.footcandles(1, 80.0), 4000 * 0.6 * 0.8 / 80.0, 1e-9), "footcandles")
    df = LC.BoxDesign(10, 12, 8, "freezer")
    ef = E.electrical(LC.design(df), df)
    ev = [i for i in ef.items if i.key == "evaporator"][0]
    check(ev.volts == 208.0 and "defrost" in ev.label, "freezer unit cooler on 208 V with defrost heaters")
    check(ef.circuit_for("entry_heater") is not None, "freezer entry-door heater circuited")


def _keys(findings, status):
    return set(f.key for f in findings if f.status == status)


def test_rules():
    d = LC.BoxDesign(28, 10, 8, "cooler", display_doors=11)
    s = LC.design(d)
    el = E.electrical(s, d)
    f = R.check(d, s, el, R.Facts(box_lights=4, thermometer=True, lowest_shelf_in=8, min_aisle_in=40,
                                  floor_finish_ok=True, coved_base=True, glass_panes=2, roof_found=True,
                                  roof_edge_ft=20, intake_ft=15, install_year=2026))
    check(not _keys(f, R.FAIL), "typical cooler: no failures (%s)" % sorted(_keys(f, R.FAIL)))
    check({"capacity", "r_walls", "lighting", "gwp", "off_floor", "aisle"} <= _keys(f, R.PASS), "typical passes")
    check(f[0].status in (R.WARN, R.INFO, R.PASS), "findings sorted, failures first")

    f = R.check(d, s, el, R.Facts(box_lights=0, thermometer=False, lowest_shelf_in=4, min_aisle_in=30,
                                  refrigerant="R-404A", roof_found=False, roof_edge_ft=6, intake_ft=5,
                                  install_year=2026))
    fails = _keys(f, R.FAIL)
    for k in ("lighting", "thermometer", "off_floor", "aisle", "gwp", "roof_edge", "intake"):
        check(k in fails, "fails: " + k)
    check("roof_ref" in _keys(f, R.WARN), "roof reference plane warned")
    fixes = dict((x.key, x.fix) for x in f if x.fix)
    check(fixes.get("gwp") == (u"Use R-454C", {"refrigerant": "R-454C"}), "GWP fix")
    check(fixes["lighting"][1]["box_lights"] == E.lights_needed(d.floor_area), "lighting fix count")

    f = R.check(d, s, el, R.Facts(refrigerant="R-448A", install_year=2026))
    check("gwp" in _keys(f, R.WARN), "R-448A allowed in 2026 with a warning")
    f = R.check(d, s, el, R.Facts(refrigerant="R-448A", install_year=2032))
    check("gwp" in _keys(f, R.FAIL), "R-448A fails from 2032")
    check("a2l" in _keys(R.check(d, s, el, R.Facts(refrigerant="R-454C")), R.INFO), "A2L note for R-454C")

    df = LC.BoxDesign(10, 12, 8, "freezer", floor_insulated=False)
    sf = LC.design(df)
    ff = R.check(df, sf, E.electrical(sf, df), R.Facts())
    check("r_floor" in _keys(ff, R.FAIL), "uninsulated freezer floor fails")
    check("r_walls" in _keys(ff, R.PASS), "4\" panel R-32 meets the freezer minimum")

    big = LC.BoxDesign(20, 20, 8, "cooler")
    sb = LC.design(big)
    fb = R.check(big, sb, None, R.Facts())
    check("large_cooler" in _keys(fb, R.WARN), "large cooler margin warning")

    tiny = LC.BoxDesign(40, 40, 8, "cooler")
    st = LC.design(tiny)
    ft = R.check(tiny, st, None, R.Facts())
    check("capacity" in _keys(ft, R.FAIL) or st.cu_ok, "capacity shortfall reported when equipment runs out")


def test_sources():
    for mod in ("__init__.py", "catalog.py", "loadcalc.py", "electrical.py", "rules.py"):
        path = os.path.join(LIB_DIR, "walkincooler", mod)
        src = open(path, encoding="utf-8").read()
        ast.parse(src)
        # IronPython 2.7: no f-strings, no keyword-only args, no print-as-statement checks needed
        check(not re.search(r"(?<![A-Za-z0-9_])f[\"']", src), mod + ": no f-strings (IronPython 2.7)")
        check("nonlocal" not in src and ":=" not in src, mod + ": no py3-only syntax")
        check(src.startswith("# -*- coding: utf-8 -*-"), mod + ": coding header")


if __name__ == "__main__":
    test_tables()
    test_psychrometrics()
    test_hand_calc()
    test_heatcraft_tables()
    test_selection()
    test_electrical()
    test_rules()
    test_sources()
    print("")
    print("{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
