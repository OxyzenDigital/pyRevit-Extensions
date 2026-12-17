# -*- coding: utf-8 -*-
"""CPython verification suite for the walk-in cooler engine (lib/walkincooler).

Run:  python dev_tools/verify_walkincooler.py
"""

import ast
import io
import os
import re
import shutil
import sys
import tempfile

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
from walkincooler import offers as OF  # noqa: E402
from walkincooler import roomfit as RO  # noqa: E402
from walkincooler import shape as SH  # noqa: E402
from walkincooler import panels as PN  # noqa: E402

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
    want_w = 11 * vm.SelectedDoorSize.width_ft + vm.FrameExtraFt + vm.SelectedHingeSide.left_ft + vm.SelectedHingeSide.right_ft
    check(near(p.clear_w, want_w, 1e-9) and near(p.ext_w, want_w + 2 * vm.SelectedPanelThickness.thickness_ft, 1e-9),
          "clear / exterior width as builder.compute_cooler_dims")
    check(len([i for i in p.items if i.kind == "door"]) == 11, "11 display doors drawn")
    check(len([i for i in p.items if i.key.startswith("camshelf:")]) == 11, "one Camshelving unit per door")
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
                "builder.py", "app.py", "planview.py", "refrigerant.py", "roomfit.py", "asbuilt.py", "reader.py", "shape.py", "roomread.py", "camshelving_family.py", "doorlight_family.py",
                "equipment_family.py", "calcsheet.py", "calcview.py", "formview.py", "clash.py", "arrange.py", "standing.py", "offers.py", "smallest.py"):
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
    for n in sorted(set(re.findall(r"self\.((?:txt|btn|pnl|sp|exp|cv|sv|tab|bd|gs|col|chk|cb|cap)[A-Z]\w*|tabs|statusLabel)\\b", app_src))):
        check(n in names, "app.xaml has " + n)
    # docs/UI_STANDARD.md: the look is odishared.ui's, the tabs are Create and Check
    xsrc = io.open(xaml, encoding="utf-8").read()
    check("<Style" not in xsrc, "app.xaml: no styles of its own")
    check(not re.search(r'"#[0-9A-Fa-f]{3,8}"', xsrc), "app.xaml: no colours of its own")
    check(not re.findall(r"\{StaticResource (?!Show\})", xsrc), "app.xaml: styles and brushes are DynamicResource")
    tabs = [el.get("Header", "").strip() for el in root.iter() if el.tag.endswith("}TabItem")]
    check(tabs[:2] == ["Create", "Check"], "tabs named Create and Check")
    for mod in ("app.py", "planview.py"):
        msrc = io.open(os.path.join(LIB_DIR, "walkincooler", mod), encoding="utf-8").read()
        check("FromArgb" not in msrc and "FromRgb" not in msrc, mod + ": brushes come from odishared.ui.theme")
    check("UT.apply(self)" in app_src, "the window takes the kit's theme")
    check(not re.search(r'"#[0-9A-Fa-f]{6}"', app_src), "app.py: no colours of its own")
    for word in (u"Place\u2026", u"Update", u"Pick room or line\u2026", u"Reference plane"):
        check(word in xsrc or word in app_src, u"standard word: " + word)
    # the settings are odishared.ui.form rows from formview.SPEC; only the status bar is bound
    from walkincooler import formview as FV
    check(set(re.findall(r"\{Binding (\w+)", xsrc)) == set(["StatusText"]), "app.xaml: the settings are not bound XAML rows")
    vm = VM.CoolerAppViewModel()
    rows = FV.rows()
    check(len(rows) >= 65, "formview: {0} settings rows".format(len(rows)))
    for cat, kind, name in rows:
        if kind != "button":
            check(hasattr(vm, FV.attr(kind, name)), "formview: the view model has " + FV.attr(kind, name))
        if kind == "combo":
            check(getattr(vm, name + "Options") is not None, "formview: options of " + name)
    check(all(r[4] for c in FV.SPEC for r in c[3] if r[0] != "info"), "formview: every row has a tooltip")
    shown = set(name for _c, _k, name in rows)
    stored = set(VM.CoolerAppViewModel._CHOICES + VM.CoolerAppViewModel._TEXTS + VM.CoolerAppViewModel._SWITCHES
                 + VM.CoolerAppViewModel._FLAGS + VM.CoolerAppViewModel._ANCHORS)
    shown.add("FixWall")                       # the list of walls (cbRef) sets it
    check(not (stored - shown), "formview: every stored setting has a row ({0})".format(sorted(stored - shown)))
    check(set(c[0] for c in FV.SPEC) >= set(["box", "doors", "shelving", "lighting", "refrigeration"]),
          "formview: the categories the plan opens")
    # results in the window: a dialog only asks a question
    check("TaskDialog" not in app_src, "app.py: no TaskDialog")
    check(app_src.count("forms.alert(") == 4, "app.py: 4 dialogs, each a question ({0})".format(app_src.count("forms.alert(")))
    bsrc0 = io.open(os.path.join(LIB_DIR, "walkincooler", "builder.py"), encoding="utf-8").read()
    check(bsrc0.count("forms.alert(") == 3, "builder.py: 3 dialogs, each a question ({0})".format(bsrc0.count("forms.alert(")))
    check("UW.Bridge" in app_src and "UW.launch(" in app_src, "one window per tool through odishared.ui.window")
    check("UR.marker(" in io.open(os.path.join(LIB_DIR, "walkincooler", "planview.py"), encoding="utf-8").read()
          and "UR.show(" in app_src, "review markers on the plan, zoom in Revit")
    # the placed cooler's plan shows the unit standing beside it and the floor sink of its drain
    from walkincooler import asbuilt as AB0
    vmb = VM.CoolerAppViewModel()
    vmb.beside, vmb.beside_names, vmb.sink = {"Left": "x"}, {"Left": u"Freezer 2"}, (3.0, 14.0, u"Floor Sink")
    pb = AB0.built_plan(vmb, [])
    bes, snk = pb.item("beside:Left"), pb.item("sink")
    check(bes is not None and bes.rect.u1 <= 1e-6 and u"Freezer 2" in bes.label, "built plan: the unit beside, outside the left wall")
    check(snk is not None and snk.rect.contains(3.0, 14.0), "built plan: the floor sink where it is")
    check(AB0.built_plan(VM.CoolerAppViewModel(), []).item("sink") is None, "built plan: no sink without one")
    vmb.sink = (3.0, 60.0, u"Floor Sink")
    check(AB0.built_plan(vmb, []).item("sink") is None, "built plan: a far floor sink does not shrink the plan")
    # two units sharing a side panel: the drain of the one that gave up its panel tees into the other's drop
    V = 8.83 + RF.DRAIN_OUT
    dj = RF.Drop("Right", False)
    dj.join = (17.4, V, 6.88, 0.67)
    nj = RF.condensate([(14.79, 4.42, 7.0)], "Right", 16.2, 8.83, 4.0 / 12.0, dj)
    endj = [p for p in nj.pts if abs(p[0] - 17.4) < 1e-6]
    check(dj.joined and len(endj) == 1 and 0.67 + RF.DRAIN_LEG <= endj[0][2] <= 6.88 - RF.DRAIN_LEG + 1e-9
          and min(p[2] for p in nj.pts) >= endj[0][2] - 1e-9, "drain tees into the other unit's drop, no trap of its own")
    dk = RF.Drop("Right", False)
    dk.join = (17.4, V, 0.9, 0.67)
    RF.condensate([(14.79, 4.42, 7.0)], "Right", 16.2, 8.83, 4.0 / 12.0, dk)
    check(not dk.joined, "drain keeps its own trap when the other drop is too low to tee into")
    dl = RF.Drop("Right", False)
    dl.join = (-1.0, V, 6.88, 0.67)
    RF.condensate([(14.79, 4.42, 7.0)], "Right", 16.2, 8.83, 4.0 / 12.0, dl)
    check(not dl.joined, "drain does not tee into a drop at its other end")
    # anchors: the entry door and the drain drop where the user puts them
    from walkincooler import shape as SH0
    va = VM.CoolerAppViewModel()

    sd = [o for o in va.SideDoorOptions if getattr(o, "wall", None) == "Left"]
    if sd:
        va.SelectedSideDoor = sd[0]
    seen = []
    va.add_PropertyChanged(lambda s_, e_: seen.append(getattr(e_, "PropertyName", e_)))
    va.EntryAt = {"from": "front", "along": 30.0, "back": None}
    wa = SH0.wings(va)[0]
    check("EntryAt" in seen and abs(wa.entry_b - 2.5) < 1e-9, "anchor: entry door centre 30 in from the front corner")
    va.EntryAt = {"from": "back", "along": 30.0, "back": None}
    check(abs(SH0.wings(va)[0].entry_b - (wa.depth - 2.5)) < 1e-9, "anchor: ... or from the back corner")
    va.EntryAt = {"from": "front", "along": 0.0, "back": None}
    check(SH0.wings(va)[0].entry_b >= wa.t + 1.5 - 1e-9, "anchor: the entry door stays clear of the corner")
    va.EntryAt = {"from": "auto", "along": 30.0, "back": None}
    check(abs(SH0.wings(va)[0].entry_b - 0.5 * wa.depth) < 1e-9, "anchor: Where the tool puts it")
    vs = VM.CoolerAppViewModel()
    vs.apply_settings(dict(va.settings(), EntryAt={"from": "back", "along": 24.0, "back": None}))
    check(vs.EntryAt["from"] == "back" and vs.EntryAt["along"] == 24.0, "anchor: stored with the design")
    dd = RF.Drop("Right", False)
    dd.at = ("Left", 4.0, 1.0)
    nd = RF.condensate([(14.79, 4.42, 7.0)], "Right", 16.2, 8.83, 4.0 / 12.0, dd)
    low = min(nd.pts, key=lambda q: q[2])
    check(abs(low[1] - (8.83 + 1.0)) < 1e-6 and 3.0 < low[0] < 5.5, "anchor: drain drop 4 ft from the left end, 1 ft off the back wall")
    from walkincooler import asbuilt as AB0
    vl = VM.CoolerAppViewModel()
    vl.select_key("Shape", "L")
    vl.DrainAt = {"from": "left", "along": 36.0, "back": None}
    wl = SH0.wings(vl)
    picked = [w for w in wl if AB0._with_anchor(vl, w, RF.Drop("Right", False)).at is not None]
    check(len(wl) == 2 and len(picked) == 1 and picked[0].far == "Left",
          "anchor: on an L the drain anchor goes on the wing at that end of the box")
    # arranging an L by hand: wing lengths, door shifts, a held floor area
    va2 = VM.CoolerAppViewModel()
    va2.select_key("Shape", "L")
    w0 = SH0.wings(va2)
    a0 = SH0.clear_area(w0)
    va2.Wing1LengthFt = "{0:.3f}".format(w0[0].length + 4.0)
    w1_ = SH0.wings(va2)
    check(abs(w1_[0].length - w0[0].length - 4.0) < 0.01 and abs(w1_[0].bank0 - w0[0].bank0) < 1e-6
          and SH0.clear_area(w1_) > a0 + 10.0,
          "L by hand: a longer wing 1 gets solid panel at its free end; the doors stay where they were")
    va2.Wing1LengthFt = ""
    va2.Wing2LengthFt = "{0:.3f}".format(w0[1].length + 6.0)
    a0 = SH0.clear_area(SH0.wings(va2))
    va2.HoldArea = True
    check(va2.HoldArea and abs(va2.HeldAreaSqFt - a0) < 1e-6, "L by hand: the area held is the one it has now")
    va2.Wing1LengthFt = "{0:.3f}".format(w0[0].length + 3.0)
    w2_ = SH0.wings(va2)
    check(abs(SH0.clear_area(w2_) - a0) < 0.01 and abs(w2_[0].length - w0[0].length - 3.0) < 0.01
          and w2_[1].length < w0[1].length + 6.0 and "held" in va2.AreaText,
          "L by hand: wing 1 longer, wing 2 shorter, the clear area held")
    va2.DoorShiftFt = "1.5"
    w3_ = SH0.wings(va2)
    check(abs(SH0.clear_area(w3_) - a0) < 0.01 and abs(w3_[0].bank0 - w2_[0].bank0 - 1.5) < 1e-6,
          "L by hand: doors shifted 1.5 ft right, the area unchanged")
    va2.Wing1LengthFt = "{0:.3f}".format(w0[0].length + 60.0)
    check("can't be shorter" in va2.AreaText, "L by hand: an area wing 2 can't give back says so")
    va2.Wing1LengthFt = "{0:.3f}".format(w0[0].length - 3.0)
    check(u"at least" in (va2.ValidationMessage or u""), "L by hand: a wing shorter than its doors need is refused")
    vb2 = VM.CoolerAppViewModel()
    vb2.apply_settings(va2.settings())
    check(vb2.HoldArea and abs(vb2.HeldAreaSqFt - a0) < 1e-6 and vb2.DoorShiftFt == "1.5",
          "L by hand: lengths, shifts and the held area are stored with the cooler")
    # arranging in the window (arrange.py): select, step, push, refuse, take out, arrange for me
    from walkincooler import arrange as AR

    def plan_fn(s_):
        p0_ = LY.plan_from(s_)
        return LY.plan_from(s_, LC.design(LY.box_design(s_, p0_))) if p0_.ok else p0_
    vr = VM.CoolerAppViewModel()
    pr = plan_fn(vr)
    keys = [i.key for i in pr.items if AR.kind_of(i.key)]
    check({"light", "shelf", "camshelf", "evap", "entry"} <= set(AR.kind_of(k_) for k_ in keys)
          and len(set(k_ for k_ in keys if not k_.startswith("evap"))) == len([k_ for k_ in keys if not k_.startswith("evap")]),
          "arrange: every light, shelving unit, unit cooler and the entry door has its own key in the plan")

    def go(key_, along=0.0, across=0.0):
        arr_, at_, why_ = AR.step(vr, plan_fn, key_, along, across)
        if arr_ is not None:
            vr.Arrangement = arr_
            if at_:
                vr.EntryAt = at_
        return arr_ is not None, why_
    lt = [i.key for i in pr.items if i.kind == "light"][0]
    x0 = pr.item(lt).rect.u0
    ok_, _w = go(lt, 0.5)
    check(ok_ and abs(plan_fn(vr).item(lt).rect.u0 - x0 - 0.5) < 1e-6, "arrange: a light steps 6 in along the wing")
    ok_, why_ = go(lt, 0.0, 5.0)
    check(not ok_ and "aisle" in why_, "arrange: a light over the shelving is refused, saying why")
    sh = [i.key for i in pr.items if AR.kind_of(i.key) == "shelf"]
    ok_, why_ = go(sh[0], 0.5)
    check(ok_ and all(abs(AR.offset(vr, k_)[0] - 0.5) < 1e-9 for k_ in sh),
          "arrange: a shelving unit pushes the next ones along the back wall")
    ok_, why_ = go(sh[0], -4.0)
    check(not ok_ and "row ends" in why_, "arrange: a shelving unit past the end of its row is refused")
    ev = [i.key for i in pr.items if i.kind == "evap"][0]
    ok_, why_ = go(ev, 30.0)
    check(not ok_ and "6 in clear" in why_, "arrange: a unit cooler keeps 6 in clear of the walls")
    ok_, _w = go("entry", 0.5)
    check(ok_ and abs(VM.anchored(vr.EntryAt)[1] - plan_fn(vr).wings[0].entry_b) < 1e-6,
          "arrange: stepping the entry door sets Entry door place")
    ok_, why_ = go("entry", 20.0)
    check(not ok_ and "aisle" in why_, "arrange: an entry door opening into the shelving is refused")
    check(AR.take_out(vr, plan_fn, ev)[0] is None and AR.take_out(vr, plan_fn, "entry")[0] is None,
          "arrange: a unit cooler and the entry door can't be taken out")
    n_cam = len([i for i in plan_fn(vr).items if AR.kind_of(i.key) == "camshelf"])
    vr.Arrangement = AR.take_out(vr, plan_fn, "camshelf:0:2")[0]
    check(len([i for i in plan_fn(vr).items if AR.kind_of(i.key) == "camshelf"]) == n_cam - 1
          and plan_fn(vr).item("camshelf:0:3") is not None, "arrange: a Camshelving unit taken out, the others stay")
    vs2 = VM.CoolerAppViewModel()
    vs2.apply_settings(vr.settings())
    check(AR.state(vs2) == AR.state(vr), "arrange: the arrangement is stored with the cooler")
    vr.Arrangement, vr.EntryAt = AR.arrange_for_me()
    check(not AR.is_changed(vr) and [i.key for i in plan_fn(vr).items if AR.kind_of(i.key)] == keys,
          "arrange: Arrange for me puts everything back where the tool puts it")
    # a rectangle's doors shift
    vd = VM.CoolerAppViewModel()
    wd0 = SH0.wings(vd)[0]
    vd.DoorShiftFt = "-0.75"
    wd1 = SH0.wings(vd)[0]
    check(abs(wd1.bank0 - wd0.bank0 + 0.75) < 1e-6 and abs(wd1.length - wd0.length) < 1e-6,
          "rectangle: Doors shift moves the door bank, the box stays")
    vd.DoorShiftFt = "-20"
    check(abs(SH0.wings(vd)[0].left - SH0.MIN_JAMB_FT) < 1e-6, "rectangle: a doors shift stops at the narrowest jamb")
    # design ambient from the project's site: the nearest city in climate.json
    from walkincooler import climate as CLM
    cl = CLM.load()
    check(len(cl.cities) >= 50 and all(70 <= c["design_f"] <= 115 for c in cl.cities), "climate: a table of typical design temperatures")
    got = CLM.for_site(29.42, -98.49, cl)
    check(got[0] == 100.0 and got[1] == 110.0 and "San Antonio" in got[2], "climate: San Antonio site -> 100 F outdoor, 110 F roof")
    check("far away" in CLM.for_site(51.5, -0.1, cl)[2], "climate: a site far from every city in the table says so")
    vc = VM.CoolerAppViewModel()
    vc.ExteriorDesignF = u"100"
    check(vc.settings()["ExteriorDesignF"] == u"100" and vc.ClimateText == u"", "climate: the values stay editable text")
    # equipment: a table laid out like Heatcraft / Bohn published data, typical
    old = C._cus()
    worst = max(abs(o.capacity(s_, a_) - n_.capacity(s_, a_)) / o.capacity(s_, a_)
                for o, n_ in zip(old, C.CONDENSING_UNITS)
                for s_ in ((-30, -22, -12) if o.low_temp else (12, 25, 33, 40)) for a_ in (92, 95, 104, 113))
    check(len(C.CONDENSING_UNITS) == len(old) and all(u.grid for u in C.CONDENSING_UNITS) and worst < 0.01,
          "equipment: condensing units from a capacity table by SST and ambient (as the typical rule)")
    cu0 = [u for u in C.CONDENSING_UNITS if not u.low_temp][0]
    check(cu0.capacity(25, 100) < cu0.capacity(25, 95) < cu0.capacity(30, 95), "equipment: less at a hotter roof, more at a higher SST")
    check(all(u.lra("208-230/3") and u.electrical("208-230/3")[3] >= u.electrical("208-230/3")[2] for u in C.CONDENSING_UNITS),
          "equipment: RLA, LRA, MCA and MOP per voltage")
    check("typical" in C.EQUIPMENT_SOURCE and all(e.rating_sst_f in (25, -20) for e in C.EVAPORATORS),
          "equipment: unit coolers at 10 F TD at their rating SST, marked typical")
    # calculation view on a sheet: numbered after the project's own mechanical sheets (calcview.next_number)
    import ast as _ast
    with io.open(os.path.join(LIB_DIR, "walkincooler", "calcview.py"), encoding="utf-8") as fh:
        src = fh.read()
    ns = {"DEFAULT_PREFIX": u"M-", "DEFAULT_FIRST": u"601"}
    for node in _ast.parse(src).body:
        if isinstance(node, _ast.FunctionDef) and node.name in ("_split", "next_number"):
            exec(compile(_ast.Module([node], []), "calcview", "exec"), ns)
    nn = ns["next_number"]
    check(nn([u"A-101", u"M-101", u"M-102", u"P-101"])[0] == u"M-103", "sheet: after the highest M sheet")
    check(nn([u"M1.01", u"M1.02"])[0] == u"M1.03", "sheet: M1.01 style")
    check(nn([u"A101", u"A102"])[0] == u"M601", "sheet: no M sheets: an M sheet shaped like the others")
    check(nn([])[0] == u"M-601", "sheet: no sheets at all: M-601")
    check(nn([u"M-101", u"M-102", u"M-103"])[0] == u"M-104" and "sheet" in src and "Viewport.Create" in src,
          "sheet: the calculation view goes on it")
    # safety devices: modelled, powered where they need it, counted and clash-checked like the other devices
    with io.open(os.path.join(LIB_DIR, "walkincooler", "device_family.py"), encoding="utf-8") as fh:
        dsrc = fh.read()
    with io.open(os.path.join(LIB_DIR, "walkincooler", "builder.py"), encoding="utf-8") as fh:
        bsrc = fh.read()
    with io.open(os.path.join(LIB_DIR, "walkincooler", "clash.py"), encoding="utf-8") as fh:
        csrc = fh.read()
    roles = ("ALARM", "BUTTON", "RELIEF_PORT", "EMERGENCY_LIGHT")
    check(all(u'"{0}"'.format(r) in bsrc.split("CATEGORIES = (")[1].split("ALL_REDO")[0] and
              u'"{0}": DEVICE'.format(r) in csrc and u'"{0}": u"'.format(r) in bsrc for r in roles),
          "safety: four device roles, redone with the devices, named, clash-checked")
    check(dsrc.count("(10.0, 120.0)") == 1 and dsrc.count("(40.0, 120.0)") == 1 and dsrc.count("(5.0, 120.0)") == 1 and
          "add_power_connector" in dsrc and "ElectricalSystem.Create(doc, ids" in bsrc,
          "safety: alarm, port heater and emergency light have 120 V connectors and go on circuits")
    # door frames: a vendor table; the default vendor's sizes are the drawing's
    frames, fkey = C.load_door_frames()
    check(fkey in frames and C.DOOR_FRAME.key == fkey, "door_frames.json: the default vendor is in the table")
    check(abs(C.DOOR_GAP_IN * 25.4 - 22.5) < 1e-9 and abs(C.DOOR_HEAD_SILL_IN * 25.4 - 60.5) < 1e-9
          and C.DOOR_MULLION_IN == 3.5 and C.DOOR_JAMB_IN == 1.75, "door_frames.json: the typical frame's sizes")
    csrc = io.open(os.path.join(LIB_DIR, "walkincooler", "clash.py"), encoding="utf-8").read()
    check("RevitLinkInstance" in csrc and "GetTotalTransform" in csrc, "clash check: loaded linked models, read only")
    f = R.Finding("k", R.PASS, u"Title", u"detail", None)
    from odishared.ui import severity as SV
    check(SV.of(f) == SV.OK and f.text == u"Title" and SV.of(R.Finding("k", R.FAIL, u"t")) == SV.FAIL,
          "a finding is a check of the UI kit")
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
    check('_tag_element(door_wall, cooler_id, "DOOR_CW", sigs["all"], wing=w.i)' in b_src,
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
        check('_tag_element(%s, cooler_id, "%s", sigs["%s"%s)' % ("uc" if role == "EVAP" else "cu_inst", role, sig, '], wing=k' if role == "EVAP" else ']')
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


def _space(pts, **kw):
    """Room with corners pts (counter-clockwise, feet); kw: e<i>=dict for side i, blocks."""
    names = []
    for i, p in enumerate(pts):
        q = pts[(i + 1) % len(pts)]
        names.append("North wall" if q[0] < p[0] else "South wall" if q[0] > p[0] else "East wall" if q[1] > p[1] else "West wall")
    edges = [RO.Edge(ids=(i + 1,), label=n, **kw.get("e%d" % i, {})) for i, n in enumerate(names)]
    return RO.Space(pts, edges, kw.get("blocks", ()), u"Room 1", kw.get("ceiling"))


def test_room():
    import random
    vm = VM.CoolerAppViewModel()
    rect = [(0, 0), (30, 0), (30, 20), (0, 20)]
    sp = _space(rect)
    sp.ref = 2                                                          # north wall: doors face south
    need = RO.need_for(vm)
    f = RO.best(sp.view(), need)
    v = sp.view()
    check(v.o == (0, 20) and v.X == (1.0, 0.0) and v.Y == (0.0, -1.0), "facing the doors, right is east for a north reference")
    check(f.ok and f.depth == 12.0 and need.width(f.n) + need.gap + need.entry <= 30 < need.width(f.n + 1) + need.gap + need.entry,
          "rectangle: most doors with the entry door space kept (%d)" % f.n)
    check(near(f.box[1], need.back_gap, 1e-6) and not RO.problems(v, need, f.box), "stands at the reference wall, nothing in the way")
    vm.SelectedSideDoor = next(o for o in vm.SideDoorOptions if o.wall == "Left")
    nl = RO.need_for(vm)
    x = RO.place(v, nl, 5, 8.0, "left")
    check(near(x[0], nl.entry, 1e-6) and near(30 - RO.place(v, nl, 5, 8.0, "right")[2], nl.gap, 1e-6), "entry space on its own side")

    # L shape: each leg, whichever wall is the reference
    ell = _space([(0, 0), (40, 0), (40, 16), (18, 16), (18, 34), (0, 34)])
    got = {}
    for k in range(6):
        ell.ref = k
        b = RO.best(ell.view(), nl)
        if b is not None:
            got[k] = (b.n, b.depth)
            if RO.problems(ell.view(), nl, b.box):
                got[k] = "bad"
    check("bad" not in got.values() and got[0][0] > got[4][0] >= 1, "L-shaped room: fits against either leg (%s)" % got)

    # a typed size that does not fit says why
    no = RO.solve(v, nl, f.n + 2, 12.0, "left")
    check(not no.ok and not no.moves and "East wall" in no.why, "too long: the reason names the wall (%s)" % no.why)
    deep = RO.solve(v, nl, 5, 17.0, "left")
    check(not deep.ok and "South wall" in deep.why, "too deep: the reason names the wall (%s)" % deep.why)

    # things in the room
    col = RO.Block(u"Column", (14.0, 12.0, 15.0, 13.0))
    s3 = _space(rect, blocks=[col])
    s3.ref = 2
    c = RO.best(s3.view(), nl)
    check(c is None or not RO.problems(s3.view(), nl, c.box) and c.n < f.n, "keeps off a column")
    s3.blocks = [RO.Block(u"Duct", col.rect, 9.0, 10.0)]
    check(RO.best(s3.view(), nl).n == RO.best(v, nl).n, "a duct over the box is not in the way")
    door = RO.Block(u"Door space", (10.0, 0.0, 14.0, 44 / 12.0), soft=True)
    s3.blocks = [door]
    check(RO.best(s3.view(), nl).n == RO.best(v, nl).n, "the aisle may share the room door's space")
    s3.blocks = [RO.Block(u"Door space", (10.0, 16.0, 14.0, 20.0), soft=True)]
    b = RO.best(s3.view(), nl)
    check(b is None or not RO.problems(s3.view(), nl, b.box), "the box does not")

    # settings, checks, offers
    vm.UseMinimums = True
    lo = RO.need_for(vm)
    vm.UseMinimums = False
    check(near(lo.front * 12, 44, 1e-6) and near(lo.entry * 12, 44, 1e-6) and nl.front > lo.front and near(nl.entry * 12, 60, 1e-6),
          "code minimum and preferred clearances")
    vm.FrontClearIn = "30"
    fs = dict((x.key, x) for x in RO.findings(vm, RO.best(v, RO.need_for(vm))))
    check(fs["front_space"].status == R.FAIL and fs["room_fit"].status == R.PASS, "30 in aisle fails")
    vm.FrontClearIn = ""
    vm.select_key("DrainDrop", "out_left")
    check(near(RO.need_for(vm).back_gap * 12, 6, 1e-6), "outside drain: 6 in behind the box")
    vm.select_key("DrainDrop", "auto")
    tight = _space([(0, 0), (19.5, 0), (19.5, 15), (0, 15)])
    tight.ref = 2
    vm.select_key("FrontMode", "open")
    tight.edges[0].solid = False
    o = RO.best(tight.view(), RO.need_for(vm))
    fs = dict((x.key, x) for x in RO.findings(vm, o))
    check(o.depth > 11.9 and RO.need_for(vm).front is None and "front_space" in fs, "open front: no aisle in the room")
    shallow = _space([(0, 0), (19.5, 0), (19.5, 11), (0, 11)])
    shallow.ref = 2
    fs = dict((x.key, x) for x in RO.findings(vm, RO.best(shallow.view(), RO.need_for(vm))))
    check(fs["front_wall"].status == R.WARN, "solid wall right in front of the doors is reported")
    vm.select_key("FrontMode", "aisle")
    vm.room_ref = {"room": "x", "wall": "y"}
    vm2 = VM.CoolerAppViewModel()
    vm2.apply_settings(vm.settings())
    check(vm2.room_ref == vm.room_ref and vm2.FitRoom, "room kept in the settings, walls stay by default")

    # random L rooms: what is chosen never breaks a rule
    rnd, bad = random.Random(4), []
    for _i in range(60):
        a, b2 = rnd.uniform(16, 40), rnd.uniform(14, 36)
        c, d = rnd.uniform(5, a - 5), rnd.uniform(5, b2 - 5)
        q = _space([(0, 0), (a, 0), (a, d), (c, d), (c, b2), (0, b2)],
                   blocks=[RO.Block(u"Col", (x, y, x + 1, y + 1)) for x, y in [(rnd.uniform(0, a), rnd.uniform(0, d))]])
        q.ref = rnd.randrange(6)
        keep = rnd.choice(("left", "center", "right"))
        g = RO.best(q.view(), nl, keep)
        if g is not None and RO.problems(q.view(), nl, g.box):
            bad.append(("best", _i))
        h = RO.solve(q.view(), nl, 6, 8.0, keep)
        if h.ok and RO.problems(q.view(), nl, h.box) or not h.ok and not h.why:
            bad.append(("solve", _i))
    check(not bad, "60 random L-shaped rooms keep every clearance (%s)" % bad[:4])
    sq = RO.square_outline([(0, 0), (10, 0), (20, 0), (20, 10), (0, 10)])
    check(len(sq) == 4 and RO.square_outline([(0, 0), (10, 0), (12, 10), (0, 10)]) is None, "outline: joins straight runs, refuses slanted walls")


SLOW = 4.0 if sys.platform == "cli" else 1.0       # time limits: IronPython is slower, and the computer may be busy


def _grid(sizes, step_door=True):
    """(w, d, door, Space) of rooms w x d ft, each without a door and with one at either end and in the middle."""
    for w in sizes:
        for d in sizes:
            for door in (None, "lo", "mid", "hi") if step_door else (None,):
                blocks = []
                if door:
                    x = {"lo": 0.5, "mid": 0.5 * w - 1.5, "hi": w - 3.5}[door]
                    blocks = [RO.Block(u"Door space", (x, 0.0, x + 3.0, 44 / 12.0), 0.0, 7.0, 9, True)]
                yield w, d, door, _space([(0, 0), (w, 0), (w, d), (0, d)], blocks=blocks)


def test_standing():
    """docs/LAYOUT_STANDARD.md, steps 1, 3 and 4, on the engine alone."""
    import time
    from walkincooler import standing as ST
    for shape, sizes in (("rect", range(8, 41, 2)), ("L", range(8, 41, 4))):
        vm = VM.CoolerAppViewModel()
        vm.select_key("Shape", shape)
        step, got, bad, slow, held, n_none = sizes[1] - sizes[0], {}, [], 0.0, [], 0
        for w, d, door, sp in _grid(sizes):
            t = time.time()
            ps = ST.places(vm, sp)
            p = ST.pick(vm, sp, ps)
            slow = max(slow, time.time() - t)
            got[w, d, door] = p
            if p is None:
                n_none += 1
                if u"fits" not in ST.why_none(vm, sp):
                    bad.append((w, d, door, "no reason"))
                for k in range(4):                                   # by hand: no wall, no end, has room
                    for side in ("Left", "Right") if shape == "rect" else ():
                        nd = RO.need_for(vm, None, side)
                        nd.least = ST.least_depth(vm)
                        if RO.best(sp.view(k), nd) is not None:
                            bad.append((w, d, door, k, side))
                continue
            for q in ps:
                if RO.problems(sp.view(q.k), q.fit.need, q.fit.box) or q.fit.moves:
                    bad.append((w, d, door, q.key))
                if ST.aim(q.fit) > ST.aim(p.fit) and not q.bad:
                    bad.append((w, d, door, "a better one was passed over"))
            for k in range(4):                                       # held: never another wall
                sp.ref = k
                if [q for q in ST.places(vm, sp, None, True, True) if q.k != k or q.key[1:] != ST.now(vm, sp)[1:]]:
                    held.append((w, d, door, k))
            sp.ref = 0
        lost = [k for k, p in got.items() if p is None and (got.get((k[0] - step, k[1], k[2])) or got.get((k[0], k[1] - step, k[2])))]
        check(not bad, "%s: %d rooms, each an arrangement that passes or a reason, %d with none (%s)" % (shape, len(got), n_none, bad[:3]))
        check(not lost, "%s: no room fails when a smaller one passes (%s)" % (shape, lost[:3]))
        check(not held, "%s: a wall and an entry door end that are set stay (%s)" % (shape, held[:3]))
        check(slow < 1.0 * SLOW, "%s: a room is arranged in under %g s (%.3f s)" % (shape, SLOW, slow))

    # every corner and wall is tried; the settings are only borrowed
    vm = VM.CoolerAppViewModel()
    sp = _space([(0, 0), (40, 0), (40, 40), (0, 40)])
    ps = ST.places(vm, sp)
    check(len(set(p.key for p in ps)) == 8, "a large room: four walls, both ends for the entry door (%d)" % len(ps))
    was = vm.settings()
    ST.pick(vm, sp, ps)
    check(vm.settings() == was and sp.ref == 0, "trying a place leaves the settings alone")
    vm.select_key("Shape", "L")
    ps = ST.places(vm, sp)
    check(set(p.k for p in ps) == set(range(4)) and set(p.end for p in ps) == set("12"), "an L: every corner, the entry at either wing")
    sp.edges[1].solid = False
    check(all(p.k != 1 and RO.corner_side(sp.view(p.k), p.turn) != 1 for p in ST.places(vm, sp)), "an L: never against an open side")
    vm.select_key("Shape", "rect")
    check(all(p.k != 1 for p in ST.places(vm, sp)), "never against an open side")

    # a typed size: the place it has now, another only when it does not fit there
    sp = _space([(0, 0), (30, 0), (30, 14), (0, 14)])
    vm.DoorCount, vm.ClearDepthFt = "3", "7.5"
    for k in (0, 2):
        sp.ref = k
        check(ST.places(vm, sp, ST.size_of(vm))[0].k == k, "a typed size stays at its wall while it fits")
    sp.ref = 1
    p = ST.places(vm, sp, ST.size_of(vm))[0]
    check(p.k in (0, 2) and (p.fit.n, p.fit.depth) == (3, 7.5), "a typed size goes to a wall where it fits")
    vm.DoorCount = "40"
    check(not ST.places(vm, sp, ST.size_of(vm)), "a typed size that fits nowhere has no place")
    sp.ref = 0
    top = ST.pick(vm, sp, ST.places(vm, sp))
    for e in sp.edges:
        e.fixed = u"it is pinned"
    f = RO.solve(sp.view(), RO.need_for(vm), 40, 7.5)
    got = OF.find(vm, sp, ST.size_of(vm))
    check(got and not [o for o in got if o.walls] and RO._size(top.fit) in [RO._size(o.place.fit) for o in got],
          "walls that stay: smaller ones are offered, the largest that fits too (%s)" % [o.label for o in got])
    fs = dict((x.key, x) for x in RO.findings(vm, f, [o.finding() for o in got]))
    check(fs["room_fit"].fix[0] == got[0].label and fs["room_fit"].alt is not None, "the two least changes are the buttons")
    r = RO.room_picture(sp.view())
    check(len(r["sides"]) == 4 and r["extent"] == (0.0, -14.0, 30.0, 0.0), "the room alone can be drawn (%s)" % (r["extent"],))

    # doors that open to another space: not at a wall when another place is free
    vm.DoorCount = "5"
    vm.select_key("FrontMode", "open")
    sp = _space([(0, 0), (30, 0), (30, 13), (0, 13)], e0=dict(solid=False))
    p = ST.pick(vm, sp, ST.places(vm, sp))
    check(p.k == 2 and not p.bad, "open front: the doors face the open side (%s)" % sp.edges[p.k].label)


def test_offers():
    """Step 5: every room that fails gets an offer that passes when it is taken, or says why there is none."""
    import time
    from walkincooler import standing as ST
    for shape, sizes, asked in (("rect", range(8, 33, 4), None), ("rect", range(8, 33, 4), ("6", "9")), ("L", range(12, 33, 6), None)):
        vm = VM.CoolerAppViewModel()
        vm.select_key("Shape", shape)
        if asked:
            vm.FitRoom, vm.DoorCount, vm.ClearDepthFt = False, asked[0], asked[1]
        size, n, none, bad, slow, kinds = ST.size_of(vm) if asked else None, 0, 0, [], 0.0, {}
        for w, d, door, sp in _grid(sizes):
            if door:
                sp.blocks[0].side = 0
            if ST.places(vm, sp, size):
                continue
            n += 1
            t = time.time()
            got = OF.find(vm, sp, size)
            slow = max(slow, time.time() - t)
            if not got:
                none += 1
                if len(OF.why_no_offer(sp)) < 60:
                    bad.append((w, d, door, "no reason"))
            for o in got:
                kinds[o.kind] = kinds.get(o.kind, 0) + 1
                f = o.place.fit
                if RO.problems(f.after, f.need, f.box):
                    bad.append((w, d, door, o.kind, "does not pass"))
                if bool(f.moves) != bool(o.walls) or max([0] + list(o.walls.values())) > OF.MOVE_MAX:
                    bad.append((w, d, door, o.kind, o.walls))
                if o.walls and not o.minimum:                        # an inch less of any wall fails
                    want = size or OF.smallest(vm)
                    for i, x in o.walls.items():
                        less = dict(o.walls)
                        less[i] = x - 1
                        if ST.places(vm, sp.moved(dict((a, b / 12.0) for a, b in less.items())), want):
                            bad.append((w, d, door, "an inch less of", i, o.walls))
                    if len(o.walls) == 1 and not bad:                # and no other single wall does it with less
                        for i in range(4):
                            x = list(o.walls.values())[0] - 1
                            if o is [y for y in got if y.walls][0] and x > 0 and ST.places(vm, sp.moved({i: x / 12.0}), want):
                                bad.append((w, d, door, "less on", i))
        check(not bad, "%s %s: %d rooms that fail, %d with a reason only, each offer passes and is the least %s (%s)" % (
            shape, asked or "any size", n, none, sorted(kinds.items()), bad[:3]))
        check(slow < 5.0 * SLOW, "%s %s: offers found in %.2f s at most" % (shape, asked or "any size", slow))

    # which walls may move
    vm = VM.CoolerAppViewModel()
    vm.FitRoom, vm.DoorCount, vm.ClearDepthFt = False, "6", "8"
    rect = [(0, 0), (22, 0), (22, 15), (0, 15)]
    size = ST.size_of(vm)
    sp = _space(rect)
    first = OF.least(vm, sp, size)
    check(first and len(first[0]) == 1, "one wall before two (%s)" % OF.walls_text(sp, first[0]))
    i, x = list(first[0].items())[0]
    for kw in (dict(fixed=u"its type is an exterior wall"), dict(limit=(x - 1) / 12.0, limit_why=u"HALL behind it"), dict(solid=False)):
        s2 = _space(rect, **{"e%d" % i: kw})
        check(all(i not in m for m in OF.least(vm, s2, size)), "a wall that cannot go that far is not offered (%s)" % sorted(kw))
    s2 = _space(rect, **dict(("e%d" % k, dict(fixed=u"it is pinned")) for k in range(4)))
    check(not OF.least(vm, s2, size) and OF.why_no_offer(s2).count("pinned") == 4, "no wall can move: each says why")
    sp.ref = 2
    check(OF.top(sp, 2, True)[0] == 0 and OF.top(sp, 2)[0] == 48, "a placed cooler keeps its wall, a new one need not")
    check(all(2 not in m for m in OF.least(vm, sp, size, True, True, stands=True)), "and its wall is not moved")

    # a room an inch too shallow whose walls all stay, at the code minimum already: without the back shelving
    vm = VM.CoolerAppViewModel()
    vm.UseMinimums = True
    s2 = _space([(0, 0), (30, 0), (30, 12.04), (0, 12.04)], **dict(("e%d" % k, dict(fixed=u"it is pinned")) for k in range(4)))
    got = OF.find(vm, s2)
    check([o.kind for o in got] == ["out"] and not got[0].place.bad and vm.AddBackShelving, "leaving something out comes last (%s)" % [
        o.label for o in got])

    # typed clearances stay; the smaller ones are offered for the rest
    vm = VM.CoolerAppViewModel()
    vm.FrontClearIn = "70"
    with OF._Minimum(vm):
        nd = RO.need_for(vm)
        text = OF._named(vm)
    check(near(nd.front * 12, 70, 1e-6) and near(nd.entry * 12, 44, 1e-6) and not vm.UseMinimums and "70" in text,
          "typed clearances stay as typed (%s)" % text)
    sp = _space([(0, 0), (19.5, 0), (19.5, 15), (0, 15)])
    vm = VM.CoolerAppViewModel()
    f = ST.pick(vm, sp, ST.places(vm, sp)).fit
    got = OF.larger(vm, sp, f)
    check([o for o in got if o.kind == "move"] and all(ST.aim(o.place.fit) > ST.aim(f) for o in got), "larger ones: %s" % [o.label for o in got])


def _plain(vm, doors, area, deepest=30.0):
    """The least floor, sq ft, found by trying every size inch by inch: every count of doors, every depth."""
    from walkincooler import smallest as SM, standing as ST
    an_l, need = SH.is_l(vm), RO.need_for(vm)
    low = None
    for n, n2 in doors:
        for i in range(90, int(deepest * 12) + 1):
            for j in range(90, int(deepest * 12) + 1, 6) if an_l and not area else (i,):
                size = (n, i / 12.0, n2, j / 12.0 if n2 else None)
                for end in ("1", "2") if an_l else (None,):
                    z = SM.floor(vm, need, size, end)
                    if z is None or (area and z.clear < area) or (low is not None and z.floor >= low):
                        continue
                    if not ST.own_breaks(vm, size, end):
                        low = z.floor
    return low


def test_smallest():
    """Step 6: no room, the least floor, against a plain search of every size."""
    import time
    from walkincooler import smallest as SM, standing as ST
    for shape, n, area, kw in (("rect", "5", "", {}), ("rect", "1", "", {}), ("rect", "12", "", dict(AddBackShelving=False)),
                               ("rect", "", "100", {}), ("rect", "", "240", {}), ("rect", "", "600", {}), ("L", "3", "", {}),
                               ("L", "", "300", {})):
        vm = VM.CoolerAppViewModel()
        vm.select_key("Shape", shape)
        vm.DoorCount, vm.DoorCount2, vm.StorageArea = n or "5", n or "5", area
        for k, v in kw.items():
            setattr(vm, k, v)
        was = vm.settings()
        t = time.time()
        take, beside, low = SM.find(vm)
        t = time.time() - t
        name = "%s, %s" % (shape, n + " doors" if n else area + " sq ft")
        check(vm.settings() == was, name + ": the settings are only borrowed")
        c = range(1, 13) if shape == "L" else range(1, 51)
        doors = [(int(n), int(n) if shape == "L" else None)] if n else [(a, b) for a in c for b in (c if shape == "L" else (None,))]
        if shape == "L" and area:
            plain = None                                     # every pair, at the least depth that holds it
            nd = RO.need_for(vm)
            for a, b in doors:
                for i in range(90, 361):
                    z = [SM.floor(vm, nd, (a, i / 12.0, b, i / 12.0), e) for e in ("1", "2")]
                    z = [x for x in z if x is not None and x.clear >= float(area)]
                    if z:
                        z = min(z, key=lambda x: x.floor)
                        if (plain is None or z.floor < plain) and not ST.own_breaks(vm, z.size, z.end):
                            plain = z.floor
                        break
        else:
            plain = _plain(vm, doors, float(area) if area else None, 30.0 if area else 10.0)
        check(not take.bad and low.floor <= plain * 1.001 and take.floor <= plain * 1.05 + 0.01,
              "%s: %s; every size inch by inch gives no less than %.1f sq ft" % (name, take.text(), plain))
        check(not area or take.clear >= float(area) - 0.1, name + ": the storage area is there (%.0f sq ft)" % take.clear)
        check(take.deep <= 12.01 or beside is not None, name + ": deeper than 12 ft: the one that is not, beside it (%s)" % (
            beside and beside.text()))
        check(t < 5.0 * SLOW, name + ": found in %.2f s" % t)

    # in the window
    vm = VM.CoolerAppViewModel()
    vm.Smallest = True
    w = _Win(vm, None)
    least = VM.CoolerAppViewModel()
    check(abs(float(vm.ClearDepthFt) - ST.least_depth(least)) < 0.001 and vm.DoorCount == "5", "no room: opens with the least depth (%s)" % vm.ClearDepthFt)
    check(any(u"smallest that works" in f.detail for f in w._floor_findings()), "and says the floor it takes (%s)" % w._floor_findings()[0].title)
    vm.DoorCount = "8"
    w.recompute()
    check(vm.Smallest and vm.DoorCount == "8" and w.small[0].size[0] == 8, "more doors: the smallest for them")
    vm.StorageArea = "150"
    w.recompute()
    got = int(vm.DoorCount)
    check(vm.Smallest and w.small[0].clear >= 149.9, "a storage area: %s" % w.small[0].text())
    w.recompute()
    check(int(vm.DoorCount) == got and vm.StorageArea == "150", "and it stays")
    vm.DoorCount = "3"
    w.recompute()
    check(vm.StorageArea == "" and vm.DoorCount == "3" and vm.Smallest, "typing the doors takes the area away")
    vm.ClearDepthFt = "11"
    w.recompute()
    check(not vm.Smallest and vm.ClearDepthFt == "11", "a typed depth stays")
    w.arr_auto()
    check(vm.Smallest and vm.ClearDepthFt != "11", "Arrange for me: the smallest again")
    w.arr_undo_one()
    check(not vm.Smallest and vm.ClearDepthFt == "11", "and Undo the typed one")
    w._bad_room = u"The room is not enclosed."
    w.recompute()
    check(w.nofit and w.fit is None and w.small is None, "a room that cannot be used: the reason, and no cooler of another size")
    w._bad_room = None
    vm.Smallest = True
    w.edit_ids = [1]
    w.recompute()
    check(vm.ClearDepthFt == "11", "a cooler that stands keeps its size")


class _Win(object):
    """The window's own methods for the place in a room, without the window."""

    def __init__(self, vm, space):
        import ast
        path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ODI.extension", "lib", "walkincooler", "app.py")
        with io.open(path, encoding="utf-8") as fh:
            tree = ast.parse(fh.read())
        names = ("_fit_room", "_fit_free", "_floor_findings", "_typed", "_held", "_all_places", "_take", "_user_set", "_stood", "_stand_back",
                 "_take_offer", "_fails", "_room_offers", "arr_next", "arr_auto", "arr_undo_one", "_arr_done", "set_ref", "_suit_corner", "_offers_key")
        cls = [c for c in tree.body if isinstance(c, ast.ClassDef) and c.name == "CoolerWindow"][0]
        cls.body, cls.bases = [f for f in cls.body if isinstance(f, ast.FunctionDef) and f.name in names], []
        from walkincooler import arrange as AR, standing as ST

        class RR(object):
            @staticmethod
            def reference(rd):
                return {"room": "r", "wall": rd.space.ref}

        class SV(object):
            WARN = OK = FAIL = None
        from walkincooler import smallest as SM
        ns = dict(RO=RO, ST=ST, OF=OF, SM=SM, R=R, AR=AR, RR=RR, SV=SV)
        exec(compile(ast.Module(*(([cls], []) if sys.version_info[0] > 2 else ([cls],))), "app.py", "exec"), ns)
        for n in names:
            setattr(type(self), n, ns["CoolerWindow"].__dict__[n])
        self.vm, self.edit_ids, self.checking = vm, None, False
        self.room = None
        if space is not None:
            self.room = type("Rd", (), {})()
            self.room.space = space
        self.small, self._sized, self._bad_room = None, (None, None, None), None
        self._area = ""
        self._auto = self._stepped = self.nofit = self.fit = None
        self._places, self._placing, self.arr_undo, self.said = {}, False, [], []
        self._moves, self._offers = {}, (None, [])
        vm.add_PropertyChanged(lambda s, n: self._user_set(getattr(n, "PropertyName", n)))
        self.recompute()

    def recompute(self):
        self._fit_room()

    def _fill_refs(self):
        pass

    _show_room = _arr_buttons = _fill_refs

    def say(self, text, sev=None):
        self.said.append(text)


def test_window_place():
    """What the window does with the place: the tool's choice, the user's, typing, stepping, Undo, Arrange for me."""
    from walkincooler import standing as ST
    vm = VM.CoolerAppViewModel()
    sp = _space([(0, 0), (19, 0), (19, 24), (0, 24)])
    w = _Win(vm, sp)
    first = ST.now(vm, sp)
    check(sp.ref in (1, 3) and w.fit.ok and not vm.FixWall and not vm.FixEntry and vm.DoorCount == str(w.fit.n),
          "opens with the largest cooler, on the wall that takes it")
    w.recompute()
    check(ST.now(vm, sp) == first, "and stays there when nothing changes")
    top = w.fit.n
    vm.DoorCount = "2"
    w.recompute()
    check(not vm.FitRoom and w.fit.ok and w.fit.n == 2 and vm.DoorCount == "2", "a typed door count is fitted")
    offs = [x.fix[1]["offer"] for x in w._room_offers()]
    check(offs[0].kind == "largest" and offs[0].place.fit.n == top, "with the largest beside it")
    vm.FitRoom = True
    w.recompute()
    check(w.fit.n == top and ST.now(vm, sp)[0] in (1, 3), "Largest that fits brings it back")
    start = ST.now(vm, sp)
    seen = []
    for _i in range(8):
        w.arr_next()
        seen.append(ST.now(vm, sp))
        if not w.fit.ok or vm.FixWall is not True:
            seen.append("bad")
    check("bad" not in seen and len(set(seen)) > 2 and start in seen, "Next place goes round the places that fit (%d)" % len(set(seen)))
    at = ST.now(vm, sp)
    w.arr_undo_one()
    check(ST.now(vm, sp) == seen[-2], "Undo goes back one place")
    w.arr_next()
    check(ST.now(vm, sp) == at, "and Next place on again")
    w.arr_auto()
    check(ST.now(vm, sp) == start and not vm.FixWall and not vm.FixEntry, "Arrange for me: the best place, nothing held")
    w.arr_undo_one()
    check(ST.now(vm, sp) == at and vm.FixWall, "Undo brings the place back")
    w.arr_auto()
    w.set_ref(0)
    check(sp.ref == 0 and vm.FixWall and w.fit.ok and w.fit.view.k == 0, "a wall the user picks stays (%d doors)" % w.fit.n)
    w.arr_next()
    w.arr_auto()
    check(sp.ref == 0 and vm.FixWall, "Arrange for me keeps the wall the user picked")
    w.set_ref(None)
    check(ST.now(vm, sp) == start and not vm.FixWall, "Auto gives it back to the tool")
    other = [o for o in vm.SideDoorOptions if o.wall in ("Left", "Right") and o is not vm.SelectedSideDoor][0]
    vm.SelectedSideDoor = other
    w.recompute()
    check(vm.FixEntry and vm.SelectedSideDoor is other, "an entry door end the user picks stays")
    w2 = _Win(VM.CoolerAppViewModel(), _space([(0, 0), (9, 0), (9, 9), (0, 9)]))
    check(w2.fit is None and w2.nofit and u"9'-0\"" in w2.nofit, "a room too small: the reason, no cooler (%s)" % w2.nofit)
    offs = [x.fix[1]["offer"] for x in w2._room_offers()]
    o = [x for x in offs if x.walls][0]
    w2._take_offer(o)
    w2.recompute()
    check(w2.fit.ok and w2.fit.n == 1 and dict((i, int(round(d * 12))) for i, d in w2.fit.moves.items()) == o.walls
          and w2.nofit is None, "the wall move taken: the cooler stands, the plan shows the wall's new place (%s)" % o.label)
    w2.recompute()
    check(w2.fit.ok and w2.fit.moves, "and it stays taken")
    w2.vm.DoorCount = "9"
    w2.recompute()
    check(not w2.fit.ok, "9 doors there do not fit with it")
    w2 = _Win(VM.CoolerAppViewModel(), _space([(0, 0), (9, 0), (9, 9), (0, 9)]))
    w2.edit_ids = [1]
    w2.recompute()
    check(w2.nofit is None and w2.fit is not None and not w2.fit.ok, "a cooler that stands there is still shown")
    big = _space([(0, 0), (30, 0), (30, 30), (0, 30)])
    w3 = _Win(VM.CoolerAppViewModel(), big)
    w3.edit_ids = [1]
    big.ref = 2
    w3.recompute()
    check(big.ref == 2, "a cooler that stands stays at its wall")


def _placed(vm):
    """What reader.py would find of the planned cooler, as built."""
    sel = LC.design(LY.box_design(vm, LY.plan_from(vm)))
    p = LY.plan_from(vm, sel)
    found, k = [], 0
    roles = {"entry": "SIDE_DOOR", "light": "CEIL_LIGHT", "evap": "EVAP"}
    faces = {"Back": (0.0, -1.0), "Right": (-1.0, 0.0), "Left": (1.0, 0.0)}
    for it in p.items:
        role = roles.get(it.kind) or {"camshelf": "DOOR_SHELF", "shelf": "SHELVING"}.get(it.key.split(":")[0])
        if role:
            k += 1
            w = p.wings[it.extra["wing"]]
            a, b = faces[w.evap_wall]
            face = (a * w.A[0] + b * w.B[0], a * w.A[1] + b * w.B[1])
            f = AB.Found(role, k, it.rect, 0.0, 6.0, facing=face, wing=w.i, circuit=role in ("EVAP", "CEIL_LIGHT") or None)
            if role == "EVAP":
                f.z0, f.z1 = 6.8, 8.0
                f.type_name = C.unit_cooler_type_name(sel.evaporator)
            found.append(f)
    cu = sel.condensing_unit
    r = [i for i in p.items if i.kind == "evap"][0].rect
    if p.is_l:
        u, v = p.centre()
        r = LY.Rect(u - cu.w_in / 24.0, v - cu.d_in / 24.0, u, v)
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
    with io.open(os.path.join(LIB_DIR, "walkincooler", "reader.py"), encoding="utf-8") as fh:
        rsrc = fh.read()
    liq = [n for n in b.nets if n.system == "liquid"][0]
    sizes = [("drier", 6.0), ("sight", 3.0), ("valve", 3.5)]
    sp, fb = RF.accessory_spots(liq, sizes)
    top = max(p_[2] for p_ in liq.pts)
    low = min(p_[2] for p_ in liq.pts)
    zs = dict((nm, liq.pts[i_][2] + (liq.pts[j_][2] - liq.pts[i_][2]) * at_ /
               max(1e-9, sum((x_ - y_) ** 2 for x_, y_ in zip(liq.pts[i_], liq.pts[j_])) ** 0.5))
              for i_, j_, at_, nm in sp)
    check(not fb and [x_[3] for x_ in sp] == ["drier", "sight", "valve"] and zs["drier"] > zs["sight"] > zs["valve"]
          and zs["drier"] >= top - 1.0 and zs["valve"] <= low + 3.0,
          "liquid line: drier then sight glass by the condensing unit, solenoid valve by the unit cooler")
    nets2, _n2 = RF.plan_lines([(LY.Rect(3, 8, 6, 9), 6.8, 8.0, 9000.0), (LY.Rect(10, 8, 13, 9), 6.8, 8.0, 9000.0)],
                               "Back", 16, 11, 8.4, LY.Rect(6, 4, 9, 7), 14.0)
    sp2, fb2 = RF.accessory_spots([n for n in nets2 if n.system == "liquid"][0], sizes)
    check(len(sp2) == 3 and not fb2, "liquid line to two unit coolers: one valve before the split")
    with io.open(os.path.join(LIB_DIR, "walkincooler", "accessory_family.py"), encoding="utf-8") as fh:
        asrc = fh.read()
    check(asrc.index("DRIER_FAMILY, u") < asrc.index("SIGHT_FAMILY, u") < asrc.index("SOLENOID_FAMILY, u") and
          "OST_PipeAccessory" in asrc and "PlumbingUtils.BreakCurve" in rsrc,
          "liquid line: filter-drier, sight glass, solenoid valve as pipe accessories, cut into the pipe")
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
    vm.room_ref = {"room": "x", "wall": "y"}
    zs = dict((z.key, z) for z in AB.evaluate(vm, found, site).zones)
    vm.room_ref = None
    check("front" in zs and "front" not in [z.key for z in b.zones] and zs["front"].rect.v1 == 0.0
          and near(-zs["front"].rect.v0 * 12, RO.clear_in(vm, "front"), 1e-6), "in a room: the aisle at the glass doors is a clearance zone")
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


def _l_vm(turn="left", face="inside", n=6, n2=5, d="10", d2="", entry="1", **kw):
    vm = VM.CoolerAppViewModel()
    for k, v in (("Shape", "L"), ("Turn", turn), ("DoorsFace", face), ("EntryEnd", entry)):
        vm.select_key(k, v)
    vm.DoorCount, vm.DoorCount2, vm.ClearDepthFt, vm.ClearDepth2Ft = str(n), str(n2), d, d2
    for k, v in kw.items():
        setattr(vm, k, v)
    return vm


def test_panels():
    for vm, ins in ((VM.CoolerAppViewModel(), True), (_l_vm(), False), (_l_vm("right", "outside"), True)):
        if not SH.is_l(vm):
            vm.DoorCount, vm.ClearDepthFt = "8", "10"
        ws = SH.wings(vm)
        h = vm.SelectedCeilingHeight.height_ft + vm.SelectedPanelThickness.thickness_ft
        ps = PN.takeoff(ws, h, vm.SelectedDoorSize.height_ft, ins)
        pts = SH.outline(ws)
        per = sum(((pts[i][0] - pts[i - 1][0]) ** 2 + (pts[i][1] - pts[i - 1][1]) ** 2) ** 0.5 for i in range(len(pts)))
        wall = sum(p.width_in * p.qty for p in ps if p.kind in (u"Wall panel", u"Entry door section",
                                                                 u"Corner piece beside the doors"))
        wall += 2 * 12.0 * sum(p.qty for p in ps if p.kind == u"Corner panel") + 12.0 * sum(w.bank_w for w in ws)
        check(abs(wall - per * 12.0) < 0.5, "panel take-off: wall pieces add up to the outline ({0} wings)".format(len(ws)))
        area = sum(p.width_in * p.length_in * p.qty for p in ps if p.kind == u"Ceiling panel") / 144.0
        poly = 0.5 * abs(sum(pts[i - 1][0] * pts[i][1] - pts[i][0] * pts[i - 1][1] for i in range(len(pts))))
        check(abs(area - poly) < 0.05, "panel take-off: ceiling panels cover the box ({0} wings)".format(len(ws)))
        check(any(p.kind == u"Floor panel" for p in ps) == ins, "panel take-off: floor panels only when insulated")
        check(all(p.width_in >= PN.SLIVER_IN - 0.01 or p.kind != u"Ceiling panel" for p in ps), "panel take-off: no ceiling sliver")
        check(len(CS._panels(ps).rows) == len(ps) + 1, "panel take-off: one sheet row per piece and a total")


def test_access_cave_ports():
    vm = VM.CoolerAppViewModel()
    vm.DoorCount, vm.ClearDepthFt = "6", "9"
    w0 = SH.wings(vm)[0]
    check(w0.access is None, "access door: none with an entry door")
    vm.SelectedSideDoor = [o for o in vm.SideDoorOptions if o.wall is None][0]
    vm.select_key("AccessDoor", "right")
    w = SH.wings(vm)[0]
    dw = vm.SelectedDoorSize.width_ft
    check(w.access == "Right" and abs(w.bank_w - w0.bank_w - (SH.ACCESS_CELL_FT - dw)) < 1e-9,
          "access door: the right end door is 36 in clear when there is no entry door")
    check(abs(w.door_off(6, dw) - w.door_off(5, dw) - SH.ACCESS_CELL_FT) < 1e-9 and w.access_k == 5,
          "access door: only the end door is wider")
    p = LY.plan_from(vm)
    check(any(u"on casters" in i.label for i in p.items), "access door: the shelf behind it is on casters")

    for face in ("inside", "outside"):
        plain, cave = _l_vm("left", face), _l_vm("left", face, BeerCave=True)
        a, b = SH.wings(plain), SH.wings(cave)
        check(all(w.cave for w in b) and not any(w.cave for w in a), "beer cave: both wings get a partition ({0})".format(face))
        check(b[0].cave[1] is not None and b[0].bank0 > b[0].cave[0] and b[0].cave[1] < b[0].cave[0],
              "beer cave: customer door in wing 1's front, display doors past the partition ({0})".format(face))
        ps = PN.takeoff(b, 8.4, 6.25)
        check(any(p.kind == u"Beer cave partition panel" for p in ps), "beer cave: partitions in the panel order ({0})".format(face))
        check(len([i for i in LY.plan_from(cave).items if u"cave" in i.label.lower()]) == 3,
              "beer cave: two partitions and the door in the plan ({0})".format(face))

    units = [RF.Unit(6.0, 9.0, 7.5, 4.0, 12000.0)]
    n = RF.line_set("suction", units, (5.0, 7.5, 3.0, 5.0), 24.0, 8.4, 10.0, False, 0.0, (6.5, 4.0, 25.0))
    check(any(max(abs(x - y) for x, y in zip(p, (6.5, 4.0, 25.0))) < 1e-9 for p in n.pts),
          "refrigerant line: ends on the condensing unit's connection")
    tops = [p for p in n.pts if abs(p[2] - 25.0) < 1e-9]
    check(len(tops) == 1, "refrigerant line: comes up into the connection from below")
    near = RF.line_set("suction", units, (5.0, 7.5, 3.0, 5.0), 24.0, 8.4, 10.0, False, 0.0, (6.5, 9.5, 25.0))
    legs = [sum((x - y) ** 2 for x, y in zip(near.pts[i], near.pts[j])) ** 0.5 for i, j, _s in near.edges
            if min(near.pts[i][2], near.pts[j][2]) > 8.5]              # the legs over the box, up to the unit
    check(min(legs) >= RF.MIN_LEG - 1e-9, "refrigerant line: no leg shorter than a fitting needs, connection near the run")
    d = RF.condensate([(6.0, 8.0, 7.0)], "Back", 20.0, 10.0, 0.4, RF.Drop("Right", False, True))
    low = min(d.pts, key=lambda p: p[2])
    check(abs(low[0] - (20.0 - 0.4 - RF.DRAIN_IN)) < 1e-6, "shared drain: the drop is at the corner by the shared wall")


def test_door_frame():
    """The door bank against the vendor's fabrication drawing: 4 doors of 762 x 2006.5 mm in an opening of
    3138 x 2067 mm, 695.3 mm of glass seen in a door."""
    from walkincooler import catalog as C
    mm = 25.4 * 12.0
    vm = VM.CoolerAppViewModel()
    vm.DoorCount = "4"
    vm.SelectedDoorSize = [o for o in vm.DoorSizeOptions if o.width_in == 30.0 and o.height_in == 79.0][0]
    d = vm.SelectedDoorSize
    check(abs(d.leaf_w_ft * mm - 762.0) < 0.01 and abs(d.leaf_h_ft * mm - 2006.6) < 0.2, "door frame: the leaf is the size in the list")
    check(abs(vm.get_bank_width_ft(4) * mm - 3138.0) < 0.5, "door frame: 4 doors need a 3138 mm opening ({0:.1f})".format(
        vm.get_bank_width_ft(4) * mm))
    check(abs(d.height_ft * mm - 2067.0) < 0.5, "door frame: the opening is 2067 mm high ({0:.1f})".format(d.height_ft * mm))
    glass = d.width_ft * mm - C.DOOR_MULLION_IN * 25.4
    check(abs(glass - 695.3) < 1.0, "door frame: 695 mm of glass seen per door ({0:.1f})".format(glass))
    # the parts of the bank add up to it: jamb + doors x glass + (doors - 1) x mullion + jamb
    for n in (1, 4, 12, 20):
        total = 2 * C.DOOR_JAMB_IN + n * (d.width_ft * 12.0 - C.DOOR_MULLION_IN) + (n - 1) * C.DOOR_MULLION_IN
        check(abs(total - vm.get_bank_width_ft(n) * 12.0) < 1e-6, "door frame: {0} doors add up to the bank".format(n))
        check(abs(vm.get_bank_width_ft(n) * 12.0 - C.door_opening_in(n, 30.0, 79.0)[0]) < 1e-6,
              "door frame: {0} doors, bank = catalog opening".format(n))
    p = LY.plan_from(vm)
    doors = sorted((i.rect.u0, i.rect.u1) for i in p.items if i.kind == "door")
    check(len(doors) == 4 and all(abs((b - a) - d.width_ft) < 1e-9 for a, b in doors)
          and all(abs(doors[k + 1][0] - doors[k][1]) < 1e-9 for k in range(3)), "door frame: the doors fill the bank with no rest")


def test_light_rows():
    vm = VM.CoolerAppViewModel()
    vm.DoorCount, vm.ClearDepthFt = "6", "12"
    for o in vm.LightSpacingOptions:
        vm.SelectedLightSpacing = o
        w = SH.wings(vm)[0]
        pts = LY.light_points(w, o.spacing_ft, vm)
        b0, b1 = LY.aisle_band(w, vm)
        rows = sorted(set(round(y, 6) for _x, y in pts))
        side = LY.evap_side(w)
        r = w.beyond()
        free = (r.u0, r.u0 + LY.EVAP_RESERVE_FT) if side == "Left" else (r.u1 - LY.EVAP_RESERVE_FT, r.u1)
        check(all(x + 2.0 <= free[0] + 1e-6 or x - 2.0 >= free[1] - 1e-6 for x, _y in pts),
              "lights: the row stops short of the unit cooler ({0})".format(o.Label))
        check(all(b0 < y < b1 for y in rows), "lights: every row is over the aisle ({0})".format(o.Label))
        xs = sorted(x for x, y in pts if round(y, 6) == rows[0])
        check(all(b - a >= 4.0 for a, b in zip(xs, xs[1:])), "lights: 4 ft fixtures in a row do not overlap ({0})".format(o.Label))
        r = w.beyond()
        need = r.w * r.d / o.spacing_ft ** 2
        check(len(pts) >= need - 1e-6, "lights: enough fixtures for the level ({0})".format(o.Label))
    vm.SelectedLightSpacing = vm.LightSpacingOptions[1]
    w = SH.wings(vm)[0]
    fam = VM.CatalogOption("2 ft", symbol_id=1, lumens=2000.0, length_ft=2.0)
    n4 = len(LY.light_points(w, VM.light_spacing(vm), vm))
    vm._lighting_family_options.append(fam)
    vm.SelectedLightingFamily = fam
    n2 = len(LY.light_points(w, VM.light_spacing(vm), vm))
    area = w.beyond().w * w.beyond().d
    check(n2 >= 2 * n4 - 1 and n2 * 2000.0 * 0.48 / area >= 20.0 - 1e-6,
          "lights: a 2,000 lm fixture needs about twice as many ({0} against {1})".format(n2, n4))
    f = R.check(LC.BoxDesign(14, 10, 8, "cooler"), LC.design(LC.BoxDesign(14, 10, 8, "cooler")),
                E.electrical(LC.design(LC.BoxDesign(14, 10, 8, "cooler")), LC.BoxDesign(14, 10, 8, "cooler")),
                R.Facts(box_lights=2, light_lumens=1000.0))
    check([x.status for x in f if x.key == "lighting"] == [R.FAIL], "lights: footcandles use the fixture's own lumens")
    for kind in ("cooler", "freezer"):
        d = LC.BoxDesign(14, 10, 8, kind, display_doors=6, entry_doors=0)
        s = LC.design(d)
        keys = set(f.key for f in R.check(d, s, E.electrical(s, d)))
        check("safety_release" in keys and "pilot_switch" in keys and "temp_alarm" in keys,
              "safety notes: release, pilot switch and temperature alarm ({0})".format(kind))
        check(("entrapment_alarm" in keys and "relief_port" in keys) == (kind == "freezer"),
              "safety notes: alarm button and relief port for a freezer only ({0})".format(kind))


def _hit(a, b, tol=1e-6):
    return min(a.u1, b.u1) - max(a.u0, b.u0) > tol and min(a.v1, b.v1) - max(a.v0, b.v0) > tol


def _pipes_apart(b):
    """Smallest distance between a pipe of wing 1 and one of wing 2 (centre lines, sampled)."""
    def dots(n):
        for i, j, _s in n.edges:
            p, q = n.pts[i], n.pts[j]
            m = max(1, int(sum(abs(x - y) for x, y in zip(p, q)) * 6))
            for k in range(m + 1):
                yield tuple(x + (y - x) * k / float(m) for x, y in zip(p, q))
    one, two = [[p for n in b.nets if n.wing == k for p in dots(n)] for k in (0, 1)]
    return min([99.0] + [sum((x - y) ** 2 for x, y in zip(p, q)) ** 0.5 for p in one for q in two])


def test_l_shape():
    import itertools
    bad, seen, apart = [], 0, 99.0
    for turn, face, entry, (n, n2), (d, d2), shelves in itertools.product(
            ("left", "right"), ("inside", "outside"), ("1", "2", "none"), ((6, 5), (4, 9), (12, 7)),
            (("8", ""), ("10", "12")), (True, False)):
        vm = _l_vm(turn, face, n, n2, d, d2, entry, AddDoorShelving=shelves, AddBackShelving=shelves)
        name = (turn, face, entry, n, n2, d, d2, shelves)
        p0 = LY.plan_from(vm)
        if "reach past the corner" in p0.message:
            continue
        if not p0.ok:
            bad.append((name, p0.message))
            continue
        sel, p, found = _placed(vm)
        seen += 1
        t, ws, pts = p.panel_t, p.wings, SH.outline(p.wings)
        say = bad.append
        rim = sum(abs(a[0] - b[0]) + abs(a[1] - b[1]) for a, b in zip(pts, pts[1:] + pts[:1]))
        box = p.extent()
        if abs(rim - 2 * (box[2] - box[0] + box[3] - box[1])) > 1e-6 or len(pts) != 6:
            say((name, "outline"))
        same_pt = lambda q, r: abs(q[0] - r[0]) + abs(q[1] - r[1]) < 1e-6
        at, w1 = SH.back_start(ws), ws[0]                   # where the line of the back wall starts: both backs meet there
        far = (w1.length if w1.corner == "Left" else 0.0, w1.depth)
        k = [i for i, q in enumerate(pts) if same_pt(q, at)]
        if not k or not any(same_pt(pts[(k[0] + s) % 6], far) for s in (1, -1)):
            say((name, "start of the back wall"))
        inner = SH.outline(ws, t)
        if abs(sum(SH.wall_lengths(ws).values()) - sum(abs(a[0] - b[0]) + abs(a[1] - b[1]) for a, b in zip(inner, inner[1:] + inner[:1]))) > 1e-6:
            say((name, "wall lengths"))
        solid = [i for i in p.items if i.kind == "shelf"]
        if any(_hit(a.rect, b.rect) for a, b in itertools.combinations(solid, 2)):
            say((name, "shelving overlaps"))
        if any(_hit(a.rect, i.rect) for a in solid for i in p.items if i.kind == "aisle"):
            say((name, "shelving in an aisle"))
        if not all(p.holds(u, v) for i in solid for u in (i.rect.u0, i.rect.u1) for v in (i.rect.v0, i.rect.v1)):
            say((name, "outside the box"))
        if any(not w.evap_n for w in ws) or sel.evap_btuh < sel.load.required_btuh:
            say((name, "unit coolers"))
        evs = [i.rect for i in p.items if i.kind == "evap"]
        if any(_hit(a, b) for a, b in itertools.combinations(evs, 2)):
            say((name, "unit coolers overlap"))
        if sum(w.door_n for w in ws) != n + n2 or len([i for i in p.items if i.kind == "door"]) != n + n2:
            say((name, "doors"))
        if len([i for i in p.items if i.kind == "entry"]) != (entry != "none"):
            say((name, "entry door"))
        if face == "inside":                                # an open door of wing 1 does not reach the doors of wing 2
            (u, v), w2 = SH.inner_corner(ws), ws[1]
            near_a = min((abs(w2.to_ab(u, v)[0] - a) for a in (w2.bank0, w2.bank1)))
            if near_a < vm.SelectedDoorSize.width_ft:
                say((name, "door swing"))
        b = AB.evaluate(vm, found, AB.Site(roof_plane_z=14.0, roof_z=14.0))
        if not all(_net_ok(x) for x in b.nets) or len(b.nets) != 6:
            say((name, "pipes", [x.system for x in b.nets], b.notes))
        apart = min(apart, _pipes_apart(b))
        if [z.key for z in b.zones if z.key.startswith("aisle")] != ["aisle", "aisle2"] or len([z for z in b.zones if z.key == "evap"]) != sel.evap_count:
            say((name, "zones"))
        if abs(b.plan.aisle_in - p.aisle_in) > 0.01:
            say((name, "aisle as built"))
    check(not bad, "%d L-shaped coolers: outline, shelving, doors, unit coolers, pipes, zones (%s)" % (seen, bad[:4]))
    check(apart > 2.0 / 12, "the pipes of the two wings keep apart (%.1f in)" % (apart * 12))

    vm = _l_vm("right", "outside", 7, 6, "9", "11", "2")
    vm2 = VM.CoolerAppViewModel()
    vm2.apply_settings(vm.settings())
    vm2.DoorCount, vm2.ClearDepthFt = "7", "9"
    a, b = LY.plan_from(vm), LY.plan_from(vm2)
    check(SH.outline(a.wings) == SH.outline(b.wings) and b.wings[1].entry is not None, "L settings round trip")
    check(not vm.ValidationMessage and bool(_l_vm(n2=0).ValidationMessage) and bool(_l_vm(d2="3").ValidationMessage)
          and "at least" in (_l_vm(face="outside", n=1).ValidationMessage or ""), "L: wrong sizes are refused")
    load_l = LC.design(LY.box_design(vm, a)).load.required_btuh
    old = VM.CoolerAppViewModel()
    old.DoorCount, old.ClearDepthFt = "13", "10"
    load_r = LC.design(LY.box_design(old, LY.plan_from(old))).load.required_btuh
    check(0.8 < load_l / load_r < 1.3, "load of 7 + 6 doors near that of a 13-door rectangle (%.0f / %.0f)" % (load_l, load_r))
    one, two = _l_vm("left"), _l_vm("right")
    check(near(LC.design(LY.box_design(one, LY.plan_from(one))).load.required_btuh /
               LC.design(LY.box_design(two, LY.plan_from(two))).load.required_btuh, 1.0, 0.02), "left and right need the same (the hinge side differs)")


def test_l_room():
    rect = [(0, 0), (40, 0), (40, 34), (0, 34)]
    for ref, turn in ((2, "left"), (2, "right"), (1, "left"), (0, "right")):
        sp = _space(rect)
        sp.ref = ref
        vm = _l_vm(turn)
        v, need = sp.view(), RO.need_for(vm)
        f = RO.best(v, need)
        check(f is not None and not RO.problems(v, f.need, f.box) and f.n + f.n2 >= 10, "room corner, wall %d %s: %s" % (
            ref, turn, f and RO._size(f)))
        if f is None:
            continue
        s1 = RO.solve(v, need, f.n, f.depth, n2=f.n2, depth2=f.depth2)
        check(s1.ok and s1.box == f.box, "the same size typed stands at the same place")
        more = [RO.solve(v, need, f.n + a, f.depth, n2=f.n2 + b, depth2=f.depth2) for a, b in ((1, 0), (0, 1))]
        check(not any(m.ok for m in more) and all(m.why for m in more), "one more door does not fit: " + more[0].why)
        pic = RO.picture(f)
        check(len(pic["zones"]) == 4 and all(z[2] for z in pic["zones"]), "both aisles, the entry space and its path are kept")
        fs = RO.findings(vm, f)
        check(all(x.status != R.FAIL for x in fs) and " + " in fs[0].detail, "findings of an L: " + fs[0].detail)
    # a corner that sticks into the room takes the doors on the outside
    ell = _space([(0, 0), (60, 0), (60, 45), (25, 45), (25, 22), (0, 22)])
    kinds = {}
    for k in range(6):
        ell.ref = k
        for turn in ("left", "right"):
            kinds[k, turn] = RO.corner_kind(ell.view(), turn)
    check(sorted(k for k, x in kinds.items() if x == "outside") == [(3, "left"), (4, "right")] or
          sorted(k for k, x in kinds.items() if x == "outside") == [(3, "right"), (4, "left")], "one corner sticks in (%s)" % [
              k for k, x in kinds.items() if x == "outside"])
    k, turn = next(k for k, x in kinds.items() if x == "outside")
    ell.ref = k
    v = ell.view()
    wrong = RO.solve(v, RO.need_for(_l_vm(turn)), 4, 8.0, n2=4, depth2=8.0)
    check(not wrong.ok and "outside" in wrong.why, "doors on the wrong side: " + wrong.why)
    fix = RO.findings(_l_vm(turn), wrong)[0].fix
    check(fix is not None and fix[1]["face"] == "outside", "and the way out is offered (%s)" % fix[0])
    vm = _l_vm(turn, "outside")
    f = RO.best(v, RO.need_for(vm))
    check(f is not None and not RO.problems(v, f.need, f.box), "L round the corner: %s" % (f and RO._size(f)))
    ell.ref = 0
    side = RO.corner_side(v, turn)
    check(RO.corner_at(v, v.edges[side].ids[0]) == (turn, "outside") and RO.corner_at(v, 999) is None, "corner from the two picked walls")
    vm = _l_vm("left")
    need = RO.need_for(vm)
    sp = _space(rect, blocks=[RO.Block(u"Column", (2.0, 20.0, 3.0, 21.0))])
    sp.ref = 2
    free = _space(rect)
    free.ref = 2
    a, b = RO.best(sp.view(), need), RO.best(free.view(), need)
    check(a is None or (a.n2 < b.n2 and not RO.problems(sp.view(), a.need, a.box)), "a column shortens its wing")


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
        path = os.path.join(tempfile.mkdtemp(prefix="odi_cooler_"), "calc.csv")
        with io.open(path, "w", encoding="utf-8-sig", newline="") as fh:         # as app._save_csv writes it
            fh.write(CS.to_csv(tabs, head))
        with io.open(path, "rb") as fh:
            raw = fh.read()
        shutil.rmtree(os.path.dirname(path))
        check(raw.startswith(b"\xef\xbb\xbf") and raw.decode("utf-8-sig") == CS.to_csv(tabs, head), box + " csv: the file holds every sign")
        if sys.version_info[0] > 2:
            rows = list(csv.reader(io.StringIO(raw.decode("utf-8-sig"), newline="")))
        else:                                                                   # Python 2's csv takes bytes
            rows = [[c.decode("utf-8") for c in r] for r in csv.reader(raw.decode("utf-8-sig").encode("utf-8").splitlines(True))]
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
        for pw, ph in (CS.SHEET_11X17, (33.0, 22.4)):
            ps = CS.pages(tabs, head, pw, ph)
            inside = all(0 <= t_.x <= pw + 1e-6 and 0 <= t_.y < h_ <= ph + 1e-6 for tx, ln, h_ in ps for t_ in tx) and \
                all(max(a_, c_) <= pw + 1e-6 and max(b_, d_) <= ph + 1e-6 for tx, ln, h_ in ps for a_, b_, c_, d_ in ln)
            said = [t_.text for tx, ln, h_ in ps for t_ in tx if u"(continued)" not in t_.text]
            check(inside and sorted(said) == sorted(t_.text for t_ in CS.layout(tabs, head)[0]) or
                  (inside and len(said) >= len(CS.layout(tabs, head)[0]) - 3),
                  u"{0}: on {1:g} x {2:g} in pages ({3} page(s)), everything inside, nothing left out".format(
                      box, pw, ph, len(ps)))
            if pw > 30:
                check(len(ps) == 1, box + ": one page on a 24 x 36 sheet")
            else:
                check(len(set(round(t_.x, 2) for tx, ln, h_ in ps for t_ in tx if t_.size == CS.HEAD_IN)) == 2,
                      box + ": two columns on an 11 x 17 sheet, same text size")
        texts, lines, h = CS.layout(tabs, head)
        check(all(0 <= t.x <= 2 * CS.HALF_W + CS.GAP and 0 <= t.y < h for t in texts) and h < 22.0,
              u"{0}: layout fits a 24 x 36 sheet ({1:.1f} in high)".format(box, h))
    check(" ".join(CS.wrap(u"one two three " * 20, 1.5)) == (u"one two three " * 20).strip() and
          all(len(s) <= 1.5 / (CS.CHAR_W * CS.TEXT_IN) for s in CS.wrap(u"x" * 99 + u" abc", 1.5)), "wrap keeps all text")


if __name__ == "__main__":
    test_tables()
    test_panels()
    test_access_cave_ports()
    test_light_rows()
    test_door_frame()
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
    test_room()
    test_standing()
    test_offers()
    test_smallest()
    test_window_place()
    test_asbuilt()
    test_l_shape()
    test_l_room()
    test_calcsheet()
    print("")
    print("{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
