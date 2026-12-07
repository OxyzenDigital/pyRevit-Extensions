# -*- coding: utf-8 -*-
"""CPython verification suite for the walk-in cooler engine (lib/walkincooler).

Run:  python dev_tools/verify_walkincooler.py
"""

import ast
import io
import os
import re
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from walkincooler import calcsheet as CS  # noqa: E402
from walkincooler import catalog as C  # noqa: E402
from walkincooler import electrical as E  # noqa: E402
from walkincooler import loadcalc as LC  # noqa: E402
from walkincooler import rules as R  # noqa: E402
from walkincooler import layout as LY  # noqa: E402
from walkincooler import viewmodel as VM  # noqa: E402
from walkincooler import asbuilt as AB  # noqa: E402
from walkincooler import refrigerant as RF  # noqa: E402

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
            check(s.evap_wall is not None and s.evap_count == 1,
                  "%s %dx%d: one unit cooler on the %s wall" % (bt, w, l, s.evap_wall))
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
    e, n, wall = LC.select_evaporators(5000.0, d)
    reach = d.width_ft if wall == "side" else d.depth_ft
    along = d.depth_ft if wall == "side" else d.width_ft
    check(e.throw_ft >= reach and LC.fits_on_wall(e, n, along),
          "8x30 box: %s x%d on the %s wall fits and its air reaches across" % (e.model, n, wall))
    d = LC.BoxDesign(30.2, 8, 8, "cooler", display_doors=11)
    s = LC.design(d)
    check(s.evap_wall == "back" and LC.fits_on_wall(s.evaporator, s.evap_count, d.width_ft),
          "long shallow 11-door box: unit cooler on the back wall (%s, %.0f\")" % (s.evaporator.model,
                                                                                  s.evaporator.w_in))
    d = LC.BoxDesign(10, 12, 8, "cooler")
    s = LC.design(d)
    check(s.evap_wall == "side" and LC.fits_on_wall(s.evaporator, s.evap_count, d.depth_ft),
          "10x12 box: unit cooler on a side wall (%s)" % s.evaporator.model)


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

    cramped = LC.BoxDesign(4, 4, 8, "cooler", display_doors=6)
    sc = LC.design(cramped)
    fc = R.check(cramped, sc, None, R.Facts())
    check(sc.evap_wall is None and "evap_fit" in _keys(fc, R.WARN) and sc.evap_ok,
          "unit cooler too long for a tiny box: warned, still sized for the load")

    tiny = LC.BoxDesign(40, 40, 8, "cooler")
    st = LC.design(tiny)
    ft = R.check(tiny, st, None, R.Facts())
    check("capacity" in _keys(ft, R.FAIL) or st.cu_ok, "capacity shortfall reported when equipment runs out")


def test_layout():
    vm = VM.CoolerAppViewModel()
    vm.DoorCount = "11"
    p = LY.plan_from(vm)
    check(p.ok and p.door_n == 11, "plan from the default view model, 11 doors")
    want_w = 11 * 2.5 + vm.FrameExtraFt + vm.SelectedHingeSide.left_ft + vm.SelectedHingeSide.right_ft
    check(near(p.clear_w, want_w, 1e-9) and near(p.ext_w, want_w + 2 * vm.SelectedPanelThickness.thickness_ft, 1e-9),
          "clear / exterior width as builder.compute_cooler_dims")
    check(len([i for i in p.items if i.kind == "door"]) == 11, "11 display doors drawn")
    check(len([i for i in p.items if i.key == "door_shelving"]) == 11, "one Camshelving unit per door")
    check(p.aisle_in is not None and p.aisle_in > 36.0, "aisle between the rows: %.0f\"" % p.aisle_in)
    check(p.hit(p.ext_w / 2.0, 0.1) == "doors", "click on the door bank selects the doors")
    d = LY.box_design(vm, p)
    check(near(d.width_ft, p.clear_w, 1e-9) and d.display_doors == 11 and d.entry_doors == 1,
          "box design from the plan")
    s = LC.design(d)
    p2 = LY.plan_from(vm, s)
    ev = [i for i in p2.items if i.kind == "evap"]
    t = p2.panel_t
    inside = lambda r: t - 1e-9 <= r.u0 and r.u1 <= p2.ext_w - t + 1e-9 and t - 1e-9 <= r.v0 and r.v1 <= p2.ext_d - t + 1e-9
    check(ev and all(inside(i.rect) for i in ev), "proposed unit cooler inside the box (%s wall)" % p2.evap_wall)
    check(all(inside(i.rect) for i in p2.items if i.kind == "throw"), "air throw stays inside the box")
    c = LY.counts(vm, p2)
    check(c["door_lights"] == 12 and c["box_lights"] == len(p2.lights) and c["box_outlets"] == 2,
          "electrical counts from the layout %r" % c)
    f = R.check(d, s, E.electrical(s, d, **c), LY.facts(vm, p2))
    check(not [x for x in f if x.status == R.FAIL], "default 11-door cooler: no failures")
    vm.select_key("Refrigerant", "R-404A")
    vm.select_key("BoxType", "freezer")
    st = vm.settings()
    vm2 = VM.CoolerAppViewModel()
    vm2.apply_settings(st)
    check(vm2.SelectedRefrigerant.key == "R-404A" and vm2.SelectedBoxType.key == "freezer",
          "design settings round trip")
    vm.ClearDepthFt = ""
    check(not LY.plan_from(vm).ok, "no plan without a depth")


def test_sources():
    for mod in ("__init__.py", "catalog.py", "loadcalc.py", "electrical.py", "rules.py", "layout.py", "viewmodel.py",
                "builder.py", "app.py", "planview.py", "refrigerant.py", "asbuilt.py", "reader.py", "camshelving_family.py", "doorlight_family.py",
                "equipment_family.py", "calcsheet.py", "calcview.py"):
        path = os.path.join(LIB_DIR, "walkincooler", mod)
        src = io.open(path, encoding="utf-8").read()
        ast.parse(src)
        # IronPython 2.7: no f-strings, no keyword-only args, no print-as-statement checks needed
        check(not re.search(r"(?<![A-Za-z0-9_])f[\"']", src), mod + ": no f-strings (IronPython 2.7)")
        check("nonlocal" not in src and ":=" not in src, mod + ": no py3-only syntax")
        check(src.startswith("# -*- coding: utf-8 -*-"), mod + ": coding header")
    xaml = os.path.join(LIB_DIR, "walkincooler", "app.xaml")
    import xml.etree.ElementTree as ET
    root = ET.parse(xaml).getroot()
    names = set(el.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name") for el in root.iter())
    app_src = io.open(os.path.join(LIB_DIR, "walkincooler", "app.py"), encoding="utf-8").read()
    for n in sorted(set(re.findall(r"self\.((?:txt|btn|pnl|sp|exp|cv|sv)[A-Z]\w*)", app_src))):
        check(n in names, "app.xaml has " + n)
    btn = os.path.join(REPO_ROOT, "ODI.extension", "ODI.tab", "01_MODELING.panel", "Coolers.pulldown",
                       "Cooler Doors.pushbutton", "script.py")
    bsrc = io.open(btn, encoding="utf-8").read()
    ast.parse(bsrc)
    check("app.launch(" in bsrc, "button opens the window")


def test_door_light():
    vm = VM.CoolerAppViewModel()
    opt = vm.SelectedDoorLightingFamily
    check(getattr(opt, "builtin", False), "door lights default to the built-in ODI linear light")
    check(vm.DoorLightingFamilyOptions[0] is opt, "built-in door light listed first")
    check("(no family)" not in vm.EstimatedLightCountDisplay.split("|")[1], "built-in door light counts as a family")
    dl = io.open(os.path.join(LIB_DIR, "walkincooler", "doorlight_family.py"), encoding="utf-8").read()
    m = re.search(r'FAMILY_NAME = "([^"]+)"', dl)
    check(m is not None and m.group(1) == VM.BUILTIN_DOOR_LIGHT_FAMILY, "door light family name matches the option")
    # length_for_door, re-implemented from the module's constants (the module itself needs the Revit API)
    lengths = tuple(int(x) for x in re.search(r"LENGTHS_IN = \(([^)]*)\)", dl).group(1).split(","))
    clear = float(re.search(r"HEAD_CLEARANCE_IN = ([0-9.]+)", dl).group(1))
    for door_h, want in ((80, 72), (75, 66), (67, 60)):
        got = max(l for l in lengths if l <= door_h - clear)
        check(got == want, '%d" door: %d" strip' % (door_h, got))
    b_src = io.open(os.path.join(LIB_DIR, "walkincooler", "builder.py"), encoding="utf-8").read()
    for role in ("DOOR_LIGHT", "INSUL_CEILING", "CEIL_LIGHT", "OCC_SENSOR", "DOOR_OUTLET"):
        check(re.search(r'_tag_element\([^)]*"%s", sigs\[' % role, b_src) is not None,
              role + " is tagged with its build signature")
    check('_tag_element(door_wall, cooler_id, "DOOR_CW", sigs["all"])' in b_src,
          "display-door wall carries the whole-cooler signature")


def test_roof_level():
    main = [("LEVEL 01", 0.0), ("LEVEL 01-Plenum at 11.094", 9.0), ("LEVEL 02", 9.5), ("ROOF", 14.0)]
    check(LY.roof_level(main, 8.4) == ("ROOF", 14.0), "roof plane aligns with the roof level, not the plenum or level 2")
    check(LY.roof_level(main + [("ROOF PARAPET", 17.0), ("HIGH ROOF", 20.0)], 8.4) == ("ROOF", 14.0),
          "lowest roof level above the box; parapet ignored")
    check(LY.roof_level([("L1", 0.0), ("L2", 12.0), ("L3", 24.0)], 8.4) == ("L3", 24.0), "no roof level: the top level")
    check(LY.roof_level([("L1", 0.0), ("Ceiling", 10.0)], 8.4) is None, "no level above: left for the user to align")
    check(LY.roof_level([("L1", 0.0), ("ROOF", 8.0)], 8.4) is None, "a roof level below the box top is not used")


def test_equipment():
    vm = VM.CoolerAppViewModel()
    check(vm.AddEquipment and vm.RoofElevationFt == "", "equipment modelled by default, roof found automatically")
    vm.AddEquipment = False
    vm.RoofElevationFt = "14"
    vm2 = VM.CoolerAppViewModel()
    vm2.apply_settings(vm.settings())
    check(vm2.AddEquipment is False and vm2.RoofElevationFt == "14", "equipment settings round trip")
    b_src = io.open(os.path.join(LIB_DIR, "walkincooler", "builder.py"), encoding="utf-8").read()
    for role, sig in (("EVAP", "evap"), ("COND_UNIT", "cu")):
        check('_tag_element(%s, cooler_id, "%s", sigs["%s"])' % ("uc" if role == "EVAP" else "cu_inst", role, sig)
              in b_src, role + " tagged with its build signature")
    check("created_model_ids.Add(cu_inst.Id)" not in b_src,
          "condensing unit stays outside the group (its roof plane is the user's to move)")
    # every unit cooler fits where the layout puts it, and its connector values are sane
    for e in C.EVAPORATORS:
        va = e.fans * e.fan_w / 0.9 + e.defrost_w
        volts = 208.0 if e.defrost_w else 120.0
        check(0 < va / volts < 16.0, "%s: %.0f VA at %.0f V fits one branch circuit" % (e.model, va, volts))
    plan_vm = VM.CoolerAppViewModel()
    plan_vm.DoorCount = "6"
    plan_vm.ClearDepthFt = "10"
    sel = LC.design(LY.box_design(plan_vm, LY.plan_from(plan_vm)))
    plan = LY.plan_from(plan_vm, sel)
    evs = [it for it in plan.items if it.kind == "evap"]
    t = plan.panel_t
    check(evs and all(t - 1e-6 <= it.rect.u0 and it.rect.u1 <= plan.ext_w - t + 1e-6 and
                      t - 1e-6 <= it.rect.v0 and it.rect.v1 <= plan.ext_d - t + 1e-6 for it in evs),
          "unit coolers placed inside the box (%s wall)" % plan.evap_wall)


def _net_ok(n):
    """Every pipe long enough for its fittings, square to the others, and one connected tree."""
    for i, j, size in n.edges:
        d = [b - a for a, b in zip(n.pts[i], n.pts[j])]
        long_enough = sum(x * x for x in d) ** 0.5 >= 3.5 / 12
        if n.system == "condensate" and d[2] and max(abs(d[0]), abs(d[1])) > 1e-6:
            d = [0.0 if abs(x) < 0.025 * max(abs(y) for y in d) else x for x in d]      # sloped, or leaning with it
        if not long_enough or size <= 0 or len([x for x in d if abs(x) > 1e-6]) != 1:
            return False
    used = set(k for e in n.edges for k in e[:2])
    seen, todo = set(), [n.edges[0][0]]
    while todo:
        k = todo.pop()
        if k not in seen:
            seen.add(k)
            todo += [e[1] if e[0] == k else e[0] for e in n.edges if k in e[:2]]
    return seen == used and len(n.edges) == len(used) - 1


def test_lines():
    check(RF.line_od("suction", 12000) == 0.875 and RF.line_od("liquid", 12000) == 0.375, "line sizes, 12,000 Btu/h")
    check(RF.line_od("suction", 12000, True) > RF.line_od("suction", 12000), "freezer suction line is larger")
    check(RF.line_od("suction", 12000, run_ft=90) == 1.125, "one size up over 75 ft")
    bad, outside, sizes = [], [], []
    for wall in AB.WALLS:
        for n in (1, 2, 3):
            for du in (-6.0, -2.0, 0.0, 0.3, 1.0, 5.0):
                for dv in (-4.0, -0.4, 0.0, 0.4):
                    w, d = 30.0, 12.0
                    units = []
                    for k in range(n):
                        if wall == "Back":
                            c = w * (k + 1.0) / (n + 1.0)
                            r = LY.Rect(c - 1.5, d - 2.8, c + 1.5, d - 1.4)
                        else:
                            c = d * (k + 1.0) / (n + 1.0)
                            u = w - 2.8 if wall == "Right" else 1.4
                            r = LY.Rect(u, c - 1.0, u + 1.4, c + 1.0)
                        units.append((r, 6.8, 8.0, 10000.0))
                    base = {"Back": (15.0, 9.5), "Right": (27.5, 6.0), "Left": (2.5, 6.0)}[wall]
                    cu = LY.Rect(base[0] + du - 1.25, base[1] + dv - 0.9, base[0] + du + 1.25, base[1] + dv + 0.9)
                    nets, notes = RF.plan_lines(units, wall, w, d, 8.4, cu, 12.0)
                    key = (wall, n, du, dv)
                    if notes or len(nets) != 3 or not all(_net_ok(x) for x in nets):
                        bad.append(key)
                    inside = cu.u0 > 1 and cu.u1 < w - 1 and cu.v0 > 1 and cu.v1 < d - 1
                    if inside and any(not (0 <= p[0] <= w and 0 <= p[1] <= d) for x in nets[:2] for p in x.pts):
                        outside.append(key)
                    if n > 1:
                        s = [e[2] for e in nets[0].edges]
                        sizes.append(max(s) > min(s))
    check(not bad, "line sets route as connected trees for every wall and unit position (%s)" % bad[:4])
    check(not outside, "lines stay over the box when the condensing unit does (%s)" % outside[:4])
    check(all(sizes), "shared suction line is larger than its branches")
    nets, notes = RF.plan_lines([(LY.Rect(5, 8, 8, 9), 6.8, 8.0, 9000.0)], "Back", 16, 11, 8.4,
                                LY.Rect(5, 5, 8, 7), 8.6)
    check(len(notes) == 2 and [n.system for n in nets] == ["condensate"], "roof too low: says so, keeps the drain")
    check(near(min(p[2] for p in nets[0].pts), 0.5, 1e-9), "drain ends 6 in above the floor")


def test_drain():
    """One drain for all unit coolers: sloped all the way, on the back wall, trapped, at the chosen end."""
    w, d, t, bad = 24.0, 12.0, 4.0 / 12, []
    for wall in AB.WALLS:
        for n in (1, 2, 3):
            for key in ("in_left", "in_right", "out_left", "out_right"):
                units = []
                for k in range(n):
                    c = (w if wall == "Back" else d) * (k + 1.0) / (n + 1.0)
                    units.append({"Back": (c, d - t - 1.0), "Right": (w - t - 1.0, c), "Left": (t + 1.0, c)}[wall] + (6.9,))
                drop = RF.drop_for(key, False, None)
                net = RF.condensate(units, wall, w, d, t, drop)
                net.merge()
                deg = [len([e for e in net.edges if i in e[:2]]) for i in range(len(net.pts))]
                ends = [p for p, g in zip(net.pts, deg) if g == 1]
                foot = min(ends, key=lambda p: p[2])
                flat = [e for e in net.edges if net.pts[e[0]][2] == net.pts[e[1]][2]]
                up = [e for e in net.edges if net.pts[e[1]][2] > net.pts[e[0]][2] + 1e-9]      # pipes run with the flow
                square = True
                for i, g in enumerate(deg):
                    if g == 3:
                        ds = [[b - a for a, b in zip(net.pts[i], net.pts[e[1] if e[0] == i else e[0]])]
                              for e in net.edges if i in e[:2]]
                        ds = [[x / sum(y * y for y in v) ** 0.5 for x in v] for v in ds]
                        dots = sorted(sum(x * y for x, y in zip(ds[p], ds[q])) for p, q in ((0, 1), (0, 2), (1, 2)))
                        square &= dots[0] < -0.999999 and abs(dots[1]) < 1e-4 and abs(dots[2]) < 1e-4
                ok = (square and _net_ok(net) and len(ends) == n + 1 and deg.count(3) == n - 1 and near(foot[2], 0.5, 1e-9)
                      and all(u in net.pts for u in units)
                      and len(flat) == 2 and len(up) == 1                                     # only in the trap
                      and (foot[0] < w / 2) == (drop.side == "Left") and (foot[1] < d) == drop.inside)
                if not ok:
                    bad.append((wall, n, key))
    check(not bad, "drain: one sloped, trapped line to the chosen end for every wall and unit count (%s)" % bad[:4])
    a, f = RF.drop_for("auto", False, "Right"), RF.drop_for("auto", True, "Left")
    check((a.side, a.inside, f.side, f.inside) == ("Left", True, "Right", False),
          "automatic drop: away from the entry door, outside a freezer")
    nets, notes = RF.plan_lines([(LY.Rect(5, 9.5, 8, 10.4), 6.8, 8.0, 9000.0)], "Back", 16, 11, 8.4, None, None)
    check(not nets and "too close" in notes[0], "unit cooler against the wall: says the drain was not drawn")


def _placed(vm):
    """What reader.py would find of the planned cooler, as built."""
    sel = LC.design(LY.box_design(vm, LY.plan_from(vm)))
    p = LY.plan_from(vm, sel)
    found, k = [], 0
    roles = {"entry": "SIDE_DOOR", "light": "CEIL_LIGHT", "evap": "EVAP"}
    face = {"Back": (0.0, -1.0), "Right": (-1.0, 0.0), "Left": (1.0, 0.0)}[p.evap_wall]
    for it in p.items:
        role = roles.get(it.kind) or {"door_shelving": "DOOR_SHELF", "back_shelving": "SHELVING"}.get(it.key)
        if role:
            k += 1
            f = AB.Found(role, k, it.rect, 0.0, 6.0, facing=face, circuit=role in ("EVAP", "CEIL_LIGHT") or None)
            if role == "EVAP":
                f.z0, f.z1 = 6.8, 8.0
                f.type_name = C.unit_cooler_type_name(sel.evaporator)
            found.append(f)
    cu = sel.condensing_unit
    r = p.item("evaporator").rect
    cu_f = AB.Found("COND_UNIT", k + 1, LY.Rect(r.u0, r.v0, r.u0 + cu.w_in / 12.0, r.v0 + cu.d_in / 12.0), 12.0, 14.0,
                    circuit=True, rating=None)
    cu_f.type_name = C.condensing_unit_type_name(cu, C.DEFAULT_VOLTAGE)
    return sel, p, found + [cu_f]


def test_asbuilt():
    vm = VM.CoolerAppViewModel()
    vm.DoorCount, vm.ClearDepthFt = "5", "10"
    sel, plan, found = _placed(vm)
    site = AB.Site(roof_plane_z=12.0, roof_z=12.0, roof_edge_ft=20.0, receptacle_ft=10.0)
    b = AB.evaluate(vm, found, site)
    keys = dict((f.key, f.status) for f in b.findings)
    check(b.sel.evaporator is sel.evaporator and b.sel.condensing_unit is sel.condensing_unit,
          "installed equipment recognized from its type names")
    check(keys.get("capacity") == R.PASS and near(b.plan.aisle_in, plan.aisle_in, 0.01), "as built as designed: holds")
    check([z.key for z in b.zones] == ["aisle", "evap", "cu"] and all(z.status == "Clear" for z in b.zones),
          "three clearance zones")
    check(len(b.nets) == 3 and b.plan.pipes, "suction, liquid and condensate planned")
    check(keys.get("drain_drop") == R.INFO, "drain drop reported")
    vm.select_key("DrainDrop", "out_left")
    vm9 = VM.CoolerAppViewModel()
    vm9.apply_settings(vm.settings())
    check(vm9.SelectedDrainDrop.key == "out_left", "drain drop kept in the settings")
    vm.select_key("DrainDrop", "auto")
    hit = AB.Found("SHELVING", 99, LY.Rect(0.4, 5.0, b.plan.ext_w - 0.4, b.plan.ext_d - 0.4), 0.0, 6.0)
    check(any("through shelving" in f.title for f in AB.evaluate(vm, found + [hit], site).findings)
          and not any("through shelving" in f.title for f in b.findings), "drain through shelving is reported")
    import copy
    shelf = next(f for f in found if f.role == "DOOR_SHELF")
    old, shelf.rect = shelf.rect, LY.Rect(shelf.rect.u0, shelf.rect.v0 + 3.8, shelf.rect.u1, shelf.rect.v1 + 3.8)
    b2 = AB.evaluate(vm, found, site)
    check(b2.plan.aisle_in < 36 and any(f.status == R.FAIL and "Aisle" in f.title for f in b2.findings),
          "a shelf moved into the aisle fails the aisle check")
    shelf.rect = old
    no_cu = [f for f in found if f.role != "COND_UNIT"]
    b3 = AB.evaluate(vm, no_cu, AB.Site())
    check(any(f.key == "capacity" and f.status == R.FAIL for f in b3.findings) and [n.system for n in b3.nets] == ["condensate"],
          "condensing unit deleted: capacity fails, only the drain is drawn")
    odd = copy.copy(next(f for f in found if f.role == "EVAP"))
    odd.type_name, odd.circuit = "Maker X 123", False
    b4 = AB.evaluate(vm, [f for f in found if f.role != "EVAP"] + [odd], site, blocked=lambda z: ["Wall"] if z.key == "cu" else [])
    titles = " ".join(f.title for f in b4.findings)
    check("not in the catalog" in titles and "not on a circuit" in titles and "Wall in it" in titles,
          "unknown type, missing circuit and blocked zone are reported")
    b5 = AB.evaluate(vm, found, AB.Site(roof_plane_z=12.0, roof_z=14.0))
    k5 = dict((f.key, f.status) for f in b5.findings)
    check(k5.get("roof_moved") == R.WARN and k5.get("service_rcpt") == R.WARN, "roof moved, no roof receptacle: warned")
    check(all(AB.catalog_condensing_unit(C.condensing_unit_type_name(cu, v)) == (cu, v)
              for cu in C.CONDENSING_UNITS for v in C.VOLTAGE_ORDER), "every condensing unit type is read back")
    s = vm.settings()
    check(s["AddLines"] and s["AddClearances"], "pipe and clearance settings are stored")


def calc_example(doors="11", depth="10", box="cooler"):
    vm = VM.CoolerAppViewModel()
    vm.DoorCount, vm.ClearDepthFt = doors, depth
    vm.select_key("BoxType", box)
    d = LY.box_design(vm, LY.plan_from(vm))
    sel = LC.design(d)
    plan = LY.plan_from(vm, sel)
    el = E.electrical(sel, d, vm.SelectedVoltage.key, **LY.counts(vm, plan))
    fs = R.check(d, sel, el, LY.facts(vm, plan))
    return d, sel, el, fs, CS.tables(d, sel, el, fs, vm.SelectedRefrigerant.key)


def test_calcsheet():
    import csv
    for doors, depth, box in (("11", "10", "cooler"), ("3", "8", "freezer")):
        d, sel, el, fs, tabs = calc_example(doors, depth, box)
        head = CS.heading(u'Job "A", 1', u"Basis", u"2026-12-06")
        rows = list(csv.reader(io.StringIO(CS.to_csv(tabs, head), newline="")))
        check(rows[1] == [u'Job "A", 1'], box + " csv: quotes and commas survive")

        def num(title, item, col):
            i = rows.index([title])
            return float(next(r for r in rows[i + 2:] if r and r[0] == item)[col])
        load = sel.load
        for title, item, col, want in (
                ("REFRIGERATION LOAD", "All loads", 2, load.subtotal), ("REFRIGERATION LOAD", "Total per day", 2, load.total_day),
                ("REQUIRED CAPACITY", "Required", 2, load.required_btuh), ("EQUIPMENT", "Unit cooler", 4, sel.evap_btuh),
                ("EQUIPMENT", "Condensing unit", 4, sel.cu_btuh), ("ELECTRICAL CIRCUITS", "Connected load", 4, el.total_va())):
            check(abs(num(title, item, col) - want) < 0.01, u"{0} csv: {1} = {2:,.0f}".format(box, item, want))
        i, j = rows.index(["REFRIGERATION LOAD"]), rows.index(["REQUIRED CAPACITY"])
        body = [r for r in rows[i + 2:j] if r and r[1] != "Subtotal"]
        body = body[:[r[0] for r in body].index("All loads")]
        check(len(body) == len(load.lines) and abs(sum(float(r[2]) for r in body) - load.subtotal) < 0.2,
              box + " csv: the load lines add up to the total")
        cir = next(t for t in tabs if t.title == "ELECTRICAL CIRCUITS")
        check(len(cir.rows) == len(el.circuits) + 1 and len(tabs[-1].rows) == len(fs), box + ": every circuit and check listed")
        check(all(abs(sum(c.width_in for c in t.cols) - CS.HALF_W) < 1e-6 and all(len(r) == len(t.cols) for r in t.rows)
                  for t in tabs), box + ": columns fill the half sheet")
        texts, lines, h = CS.layout(tabs, head)
        check(all(0 <= t.x <= 2 * CS.HALF_W + CS.GAP and 0 <= t.y < h for t in texts) and h < 22.0,
              u"{0}: layout fits a 24 x 36 sheet ({1:.1f} in high)".format(box, h))
    check(" ".join(CS.wrap(u"one two three " * 20, 1.5)) == (u"one two three " * 20).strip() and
          all(len(s) <= 1.5 / (CS.CHAR_W * CS.TEXT_IN) for s in CS.wrap(u"x" * 99 + u" abc", 1.5)), "wrap keeps all text")


if __name__ == "__main__":
    test_tables()
    test_psychrometrics()
    test_hand_calc()
    test_heatcraft_tables()
    test_selection()
    test_electrical()
    test_rules()
    test_layout()
    test_sources()
    test_door_light()
    test_roof_level()
    test_equipment()
    test_lines()
    test_drain()
    test_asbuilt()
    test_calcsheet()
    print("")
    print("{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
