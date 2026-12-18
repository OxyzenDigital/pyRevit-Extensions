# -*- coding: utf-8 -*-
"""CPython verification suite for the Commercial Kitchen engine (lib/commkitchen).

Run:  python dev_tools/verify_commkitchen.py [--png]
--png also renders the test layouts to dev_tools/out/kitchen/*.png (needs Pillow).
"""

import ast
import io
import re
import os
import math
import sys
import xml.etree.ElementTree as ET

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
PULL_DIR = os.path.join(REPO_ROOT, "ODI.extension", "ODI.tab", "01_MODELING.panel", "Kitchens.pulldown")
OUT_DIR = os.path.join(REPO_ROOT, "dev_tools", "out", "kitchen")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

INT_FORMATS = set()


def _spy(text, where):
    """text.format that notes a whole number shown with a precision: IronPython, in Revit, refuses {0:.0f} for an int."""
    def out(*a, **k):
        import string
        fm = string.Formatter()
        auto = 0
        for _t, name, spec, _c in fm.parse(text):
            if name is None:
                continue
            if name[:1] in ("", ".", "["):
                name, auto = str(auto) + name, auto + 1
            if spec and "." in spec and "{" not in spec:
                v = fm.get_field(name, a, k)[0]
                if isinstance(v, int) and not isinstance(v, bool):
                    INT_FORMATS.add("%s: {%s:%s} gets %r" % (where, name, spec, v))
        return text.format(*a, **k)
    return out if hasattr(text, "isalpha") else text.format


def watch_formats():
    """Load the tool with every x.format(...) under _spy (CPython; under IronPython the tool itself raises)."""
    import importlib.abc
    import importlib.util

    class Calls(ast.NodeTransformer):
        def __init__(self, name):
            self.name = name

        def visit_Call(self, n):
            self.generic_visit(n)
            if isinstance(n.func, ast.Attribute) and n.func.attr == "format":
                n.func = ast.copy_location(ast.Call(ast.Name("_spy_", ast.Load()), [
                    n.func.value, ast.Constant("%s:%d" % (self.name, n.lineno))], []), n)
            return ast.fix_missing_locations(n)

    class Loader(importlib.abc.Loader):
        def __init__(self, path):
            self.path = path

        def create_module(self, spec):
            return None

        def exec_module(self, m):
            m._spy_ = _spy
            m.__file__ = self.path
            with io.open(self.path, encoding="utf-8") as f:
                tree = Calls(os.path.basename(self.path)).visit(ast.parse(f.read()))
            exec(compile(tree, self.path, "exec"), m.__dict__)

    class Finder(importlib.abc.MetaPathFinder):
        def find_spec(self, name, path, target=None):
            p = os.path.join(LIB_DIR, *name.split(".")) + ".py"
            if name.startswith("commkitchen.") and os.path.isfile(p):
                return importlib.util.spec_from_loader(name, Loader(p), origin=p)
            return None
    sys.meta_path.insert(0, Finder())


if sys.version_info[0] > 2:
    watch_formats()

from commkitchen import catalog as C  # noqa: E402
from commkitchen import layout as L  # noqa: E402
from commkitchen import rules as R  # noqa: E402
from commkitchen import sprites as S  # noqa: E402
from odishared import follow as FW  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
        print("FAIL  " + msg)
    else:
        print("ok    " + msg)


def fails(checks):
    return [c for c in checks if c.severity == "fail"]


# ---------------------------------------------------------------------------
def test_format():
    check(C.fmt_ft_in(110) == "9'-2\"", "fmt 110")
    check(C.parse_ft_in("12'-6\"") == 150.0, "parse 12'-6\"")
    check(C.parse_ft_in("14") == 168.0, "parse bare ft")
    check(C.parse_ft_in("150\"") == 150.0, "parse inches")
    check(C.recognize("ODI - CK Fryer 15 : Standard") == "fryer", "recognize ODI fryer")
    check(C.recognize("True T-49F Freezer") == "reachin_frz2", "recognize 2-door freezer")
    check(C.recognize("Advance Tabco 3 Compartment Sink") == "three_comp", "recognize 3 comp sink")
    check(C.recognize("Eagle Hand Sink HSA-10") == "hand_sink", "recognize hand sink")
    check(C.recognize("Zurn Floor Sink FD2375") == "floor_sink", "recognize floor sink")


def test_calcs():
    cfg = L.Config()
    c = R.hood_calc_len(cfg, 96.0, "medium")
    check(abs(c["exhaust_cfm"] - 2400.0) < 1e-6, "8 ft medium-duty wall canopy = 2400 cfm")
    check(C.DUCT_V_MIN <= c["v_round"] <= C.DUCT_V_MAX, "duct velocity in range (%.0f fpm)" % c["v_round"])
    check(abs(c["mua_cfm"] - 2040.0) < 1e-6, "MUA 85 %")
    c = R.hood_calc_len(cfg, 96.0, "heavy")
    check(abs(c["exhaust_cfm"] - 3200.0) < 1e-6, "heavy duty 400 cfm/ft")
    check(L.hot_lineup(L.Config(hot=["fryer", "charbroil24"])) == ["fryer", "baffle", "charbroil24"],
          "baffle between fryer and charbroiler")
    check(L.hot_lineup(L.Config(hot=["fryer", "griddle36"])) == ["fryer", "griddle36"], "no baffle fryer/griddle")


def test_default():
    cfg = L.Config()
    sc, info = L.plan(cfg)
    ch = R.run(sc)
    check(info["ok"], "default layout fits (%s x %s, %.0f sf, %d evals)" % (C.fmt_ft_in(sc.W), C.fmt_ft_in(sc.D),
                                                                          sc.area_sf(), info["evals"]))
    check(not fails(ch), "default layout has no failing checks: %s" % [c.text for c in fails(ch)])
    check(sc.of("floor_sink"), "floor sinks placed")
    check(sc.of("ansul") and sc.of("pull_station") and sc.of("k_ext"), "fire devices placed")
    p = sc.of("pull_station")[0]
    d = L.rect_dist(p.body, sc.hood.body)
    check(C.PULL_MIN <= d <= C.PULL_MAX, "pull station 10-20 ft from hood (%.0f\")" % d)
    for h in sc.of("hand_sink"):
        check(set(h.guard_need) <= set(h.guards), "hand sink guards fitted where needed")
    return sc


def test_fixed():
    cfg = L.Config(W=192.0, D=168.0, hot=["fryer", "fryer", "griddle36"])
    sc, info = L.plan(cfg)
    check(info["ok"], "16x14 ft fixed room fits")
    check(not fails(R.run(sc)), "16x14 ft fixed room passes: %s" % [c.text for c in fails(R.run(sc))])
    small = L.Config(W=120.0, D=96.0)
    sc2, info2 = L.plan(small)
    check(not info2["ok"] and fails(R.run(sc2)), "10x8 ft room reports what does not fit")
    return sc


def test_rules_negative():
    cfg = L.Config(W=192.0, D=168.0)
    sc = L.pack(cfg, 192.0, 168.0)
    # take the hand sinks out: hand sink rule must fail
    sc.insts = [i for i in sc.insts if i.key != "hand_sink"]
    check(any(c.ref.startswith("FDA 5-203.11") and c.severity == "fail" for c in R.run(sc)), "no hand sink -> fail")
    sc = L.pack(cfg, 192.0, 168.0)
    f = sc.get("fryer")
    f.relocate("back", sc.hood.lo + 2.0, sc.W, sc.D)
    check(any(c.ref == "IMC 507.12" and not c.ok for c in R.run(sc)), "fryer at hood edge -> overhang fail")
    sc = L.pack(L.Config(W=192.0, D=168.0, hot=["fryer", "charbroil24"], auto_baffle=False), 192.0, 168.0)
    check(any(c.ref.startswith("NFPA 96 12.1.2.3") and not c.ok for c in R.run(sc)), "fryer by charbroiler -> fail")
    sc = L.pack(L.Config(W=192.0, D=168.0, hot=["fryer", "charbroil24"]), 192.0, 168.0)
    check(all(c.ok for c in R.run(sc) if c.ref.startswith("NFPA 96 12.1.2.3")), "baffle fitted -> pass")
    sc = L.pack(cfg, 192.0, 168.0)
    sc.insts = [i for i in sc.insts if i.key != "floor_sink"]
    check(any(c.ref == "IPC 802" and not c.ok for c in R.run(sc)), "no floor sinks -> indirect waste fail")


def test_variants():
    out = []
    for name, kw in (("hood_center_door_left", dict(hood_pos="center", door_pos="left")),
                     ("hood_right_heavy", dict(hood_pos="right", hot=["fryer", "fryer", "charbroil24", "griddle24"])),
                     ("aisle48_10ft_hood", dict(aisle=48.0, hood_len=120.0,
                                                hot=["fryer", "fryer", "griddle36", "fry_dump"])),
                     ("door_auto", dict(door_pos="auto")),
                     ("two_door_cold", dict(line=[("prep_table48", 1, "auto"), ("three_comp", 1, "auto"),
                                                  ("hand_sink", 2, "auto"), ("reachin_ref2", 1, "auto"),
                                                  ("reachin_frz2", 1, "auto"), ("ice", 1, "auto"),
                                                  ("mop_sink", 1, "auto"), ("shelving", 2, "auto")]))):
        cfg = L.Config(**kw)
        sc, info = L.plan(cfg)
        ch = R.run(sc)
        check(info["ok"], "%s fits (%s x %s, %.0f sf)" % (name, C.fmt_ft_in(sc.W), C.fmt_ft_in(sc.D), sc.area_sf()))
        check(not fails(ch), "%s passes: %s" % (name, [c.text for c in fails(ch)]))
        out.append((name, sc, ch))
    return out


def test_assembly():
    """Required items: a planned kitchen needs nothing; take items out and each comes back as a need with a
    spot that follows the layout rules (and a suggested sink brings its floor sink); companions know their
    parent; the offset round-trips."""
    from commkitchen import assembly as A
    from commkitchen import rules as R
    cfg = L.Config()
    sc, info = L.plan(cfg)
    check(A.needs(sc) == [], "assembly: planned kitchen needs nothing")
    par = dict((i.key, A.parent_of(sc, i)) for i in sc.insts if i.key in ("ansul", "pull_station", "k_ext",
                                                                            "water_heater"))
    check(all(p is not None for p in par.values()), "assembly: companions have a parent")
    check(par.get("ansul") is not None and par["ansul"].key == "hood", "assembly: suppression -> hood")
    fs3 = [i for i in sc.insts if i.key == "floor_sink"]
    sc.insts = [i for i in sc.insts if i.key not in ("ansul", "k_ext", "three_comp", "hand_sink") and i not in fs3]
    ns = A.suggest(sc, A.needs(sc))
    got = dict((n.key, n) for n in ns)
    for k in ("ansul", "k_ext", "three_comp", "hand_sink", "floor_sink"):
        check(k in got, "assembly: missing %s reported" % k)
        check(k in got and got[k].spot is not None, "assembly: spot for %s" % k)
    for n in ns:
        if n.spot is not None and n.spot.eq.mount in (C.FLOOR, C.WALL):
            others = [i for i in sc.insts if i.solid]
            check(not any(L.overlaps(n.spot.body, o.body) for o in others), "assembly: %s spot is free" % n.key)
    ch = [c for c in R.run(sc) if c.group == u"Required items"]
    check(len([c for c in ch if c.severity == "fail"]) >= 5, "assembly: required items fail in the rules")
    off = FW.offset((10.0, 20.0, 0.0, 0.0, 1.0), (40.0, 25.0, 50.0, -1.0, 0.0))
    back = FW.from_offset((10.0, 20.0, 0.0, 0.0, 1.0), off)
    check(abs(back[0] - 40.0) < 1e-6 and abs(back[1] - 25.0) < 1e-6 and abs(back[2] - 50.0) < 1e-6,
          "assembly: offset round-trips")
    moved = FW.from_offset((100.0, 0.0, 0.0, 1.0, 0.0), off)      # parent moved and turned
    check(abs(math.hypot(moved[0] - 100.0, moved[1]) - math.hypot(30.0, 5.0)) < 1e-6,
          "assembly: offset follows a turned parent")


def test_mep():
    """Piping and duct plans: every network present, no clash or piece too short for its fittings, the grease
    interceptor outside and deeper than the drain, each 3-comp bowl to its own floor sink."""
    from commkitchen import mep as M
    for name, kw in (("default", {}), ("fixed16x14", dict(W=192.0, D=168.0)),
                     ("center_left", dict(hood_pos="center", door_pos="left")),
                     ("right_heavy", dict(hood_pos="right", hot=["fryer", "fryer", "charbroil24", "griddle24"])),
                     ("aisle48", dict(aisle=48.0, hood_len=120.0, hot=["fryer", "fryer", "griddle36", "fry_dump"])),
                     ("sewer_left", dict(sewer_wall="left")), ("sewer_front", dict(sewer_wall="front"))):
        cfg = L.Config(**kw)
        sc, info = L.plan(cfg)
        mp = M.plan(sc, cfg)
        keys = set(n.key for n in mp.nets)
        need = set(["grease", "san", "vent", "cw", "hw", "gas", "exhaust", "mua", "cool_sup", "cool_ret", "indirect"])
        check(need <= keys, "%s: networks %s" % (name, sorted(need - keys) or "all"))
        pr = [p for p in M.problems(mp) if not p.startswith("duct")]
        check(not pr, "%s: piping clean %s" % (name, pr[:3]))
        gi = sc.of("grease_int")
        check(bool(gi) and gi[0].eq.mount == C.BURIED, "%s: grease interceptor buried outside" % name)
        check(mp.data.get("ggi_depth", 0) > 0, "%s: interceptor set at the drain invert" % name)
        tc = sc.of("three_comp")
        ind = [e for n in mp.nets if n.key == "indirect" for e in n.edges]
        check(not tc or len([1 for n in mp.nets if n.key == "indirect" for e in n.ends.values() if "air gap" in str(e)])
              >= 3, "%s: each 3-comp bowl drains to a floor sink through an air gap" % name)


def test_mepcheck():
    """Built-MEP checks on the planned networks read back as built: clean as planned, and a flattened drain or a
    loose equipment connection is caught."""
    from commkitchen import mep as M
    from commkitchen import mepcheck as MC
    for name, kw in (("default", {}), ("center_left", dict(hood_pos="center", door_pos="left")),
                     ("sewer_front", dict(sewer_wall="front"))):
        cfg = L.Config(**kw)
        sc, info = L.plan(cfg)
        b = MC.from_plan(sc, M.plan(sc, cfg))
        out = MC.check(sc, b)
        bad = [c.text[:90] for c in fails(out) if "clash" not in c.text]
        check(not bad, "%s: built MEP as planned passes %s" % (name, bad[:3]))
        check(any(c.group == "Built MEP" for c in out), "%s: Built MEP group present" % name)
    cfg = L.Config()
    sc, info = L.plan(cfg)
    b = MC.from_plan(sc, M.plan(sc, cfg))
    flat = [s for s in b.segs if s.kind == "pipe" and s.cls == "Sanitary" and not s.flex and len(s.pts) == 2
            and math.hypot(s.pts[1][0] - s.pts[0][0], s.pts[1][1] - s.pts[0][1]) >= 24]
    s = flat[0]
    s.pts = [s.pts[0], (s.pts[1][0], s.pts[1][1], s.pts[0][2])]
    check(any("slope" in c.text for c in fails(MC.check(sc, b))), "flattened drain fails the slope check")
    b = MC.from_plan(sc, M.plan(sc, cfg))
    p = [x for x in b.ports if x.key == "hand_sink" and x.connected][0]
    p.connected, p.comp, p.to = False, None, None
    check(any(p.label in c.text or "not connected" in c.text.lower() or "unconnected" in c.text.lower()
              for c in fails(MC.check(sc, b))), "loose hand sink connection fails")


def test_famspecs():
    """Family specs build without Revit (Autodesk stubbed): primitive arity, connector targets, unique params,
    every catalog family has a spec."""
    import types

    class _Meta(type):
        def __getattr__(cls, n):
            return cls

    _Any = _Meta("_Any", (object,), {"__init__": lambda self, *a, **k: None})
    saved = dict((n, sys.modules.get(n)) for n in ("Autodesk", "Autodesk.Revit", "Autodesk.Revit.DB"))
    try:
        for n in ("Autodesk", "Autodesk.Revit"):
            sys.modules[n] = types.ModuleType(n)
        db = types.ModuleType("Autodesk.Revit.DB")
        for d in ("commkitchen", "odishared"):                # a module's __getattr__ is not asked in IronPython
            for fn in [x for x in os.listdir(os.path.join(LIB_DIR, d)) if x.endswith(".py")]:
                with io.open(os.path.join(LIB_DIR, d, fn), encoding="utf-8") as f:
                    for n in set(re.findall(r"\b[A-Z]\w*", f.read())):
                        setattr(db, str(n), _Any)
        db.__getattr__ = lambda n: _Any
        sys.modules["Autodesk.Revit.DB"] = db
        sys.modules.pop("commkitchen.famgen", None)
        from commkitchen import famgen as F
        specs = F.build_specs()
    finally:
        for n, m in saved.items():
            if m is None:
                sys.modules.pop(n, None)
            else:
                sys.modules[n] = m
        sys.modules.pop("commkitchen.famgen", None)
    arity = {"box": 9, "cylz": 8, "pbox": 11}
    bad = []
    for n, sp in specs.items():
        names = [p[0] for p in sp.params]
        if len(names) != len(set(names)):
            bad.append((n, "duplicate params"))
        for p in sp.prims:
            if len(p) != arity[p[0]]:
                bad.append((n, "arity", p[0]))
            elif p[0] == "box" and not (p[1] < p[2] and p[3] < p[4] and p[5] < p[6]):
                bad.append((n, "empty box"))
            elif p[0] == "cylz" and not p[4] < p[5]:
                bad.append((n, "empty cylinder"))
            elif p[0] == "box" and p[8] and p[8] not in names:
                bad.append((n, "visibility param", p[8]))
        for c in sp.connectors:
            if not 0 <= c[2] < len(sp.prims):
                bad.append((n, "connector prim", c))
    check(not bad, "family specs well-formed (%d): %s" % (len(specs), bad))
    missing = sorted(set(e.family for e in C.EQUIP.values() if e.family not in specs and e.key != "grease_int"))
    missing += [C.ggi_family(g) for g in sorted(C.GGI_DIMS) if C.ggi_family(g) not in specs]
    check(not missing, "every catalog item has a family spec: %s" % missing)


def test_files():
    for root, _d, files in os.walk(os.path.join(LIB_DIR, "commkitchen")):
        for n in files:
            p = os.path.join(root, n)
            if n.endswith(".py"):
                src = open(p, "rb").read().decode("utf-8")
                try:
                    ast.parse(src)
                    ok = True
                except SyntaxError as ex:
                    ok = False
                    print(ex)
                check(ok, "parses: " + n)
                check(not re.search(r"(?<![\w\\])[fF][rR]?[\"']", src), "no f-strings (IronPython): " + n)
            elif n.endswith(".xaml"):
                try:
                    ET.parse(p)
                    ok = True
                except ET.ParseError as ex:
                    ok = False
                    print(ex)
                check(ok, "xaml well-formed: " + n)
    for root, _d, files in os.walk(PULL_DIR):
        for n in files:
            if n.endswith(".py"):
                src = open(os.path.join(root, n), "rb").read().decode("utf-8")
                try:
                    ast.parse(src)
                    ok = True
                except SyntaxError:
                    ok = False
                check(ok, "parses: " + os.path.relpath(os.path.join(root, n), PULL_DIR))


def test_long_galley():
    """The largest cook line with both ends open: deeper rooms put the hand sinks out of reach, so the search tries
    shallower ones; the Class K extinguisher goes outside a built wall by the open end when the walls are full."""
    from commkitchen import choices as CH
    k = dict(CH.PRESETS[-1][2])
    k["sides"] = {"left": "open", "right": "open"}
    sc, info = L.plan(L.Config(**k))
    check(info.get("ok"), "galley grill: a room is found ({0:.1f} x {1:.1f} ft)".format(sc.W / 12.0, sc.D / 12.0))
    check(sc.W <= 360.0 and sc.D <= 180.0, "galley grill: long and narrow, not the 40 x 35 ft fallback")
    check(not fails(R.run(sc)), "galley grill: nothing to fix {0}".format([c.text[:60] for c in fails(R.run(sc))]))
    ks = sc.of("k_ext")
    check(len(ks) == 1 and sc.cfg.side(ks[0].wall) == "wall", "galley grill: the Class K extinguisher is on a built wall")


def test_rolled_wye():
    """A sanitary drain close beside the interceptor outlet line comes in on a rolled wye: at 45 degrees to the line,
    long enough for its fittings; only where no plain 45 can be had."""
    from commkitchen import mep as M
    sc, _i = L.plan(L.Config(sides={"left": "open"}, shape="ell-right"))
    m = M.get(sc)
    check(not M.problems(m), "L open left: no pipe problem {0}".format(M.problems(m)[:2]))
    for key, _to, jpt in m.data.get("joins", []):
        net = [n for n in m.nets if n.key == key][0]
        for a, b, d, r in net.edges:
            p, q = net.pts[a], net.pts[b]
            if r == "building drain" and jpt in (p, q):
                o = p if q == jpt else q
                v = [o[i] - jpt[i] for i in range(3)]
                ln = math.sqrt(sum(x * x for x in v))
                dl = m.data["ggi_join"][3]
                cosang = -(v[0] * dl[0] + v[1] * dl[1]) / ln
                check(abs(math.degrees(math.acos(min(1.0, cosang))) - 45.0) < 2.0 and ln >= 12.0,
                      "L open left: the drain enters at 45 degrees, {0:.1f}\" long".format(ln))


def test_exhaust_units():
    """Exhaust in units of 3,000 cfm at most: a collar, a grease duct sized for 2,000 fpm or less and a fan each."""
    from commkitchen import choices as CH
    from commkitchen import famspecs as FS
    from commkitchen import mep as M
    from commkitchen import replan as RP
    from commkitchen import report as RT
    check(C.exhaust_units(3000.0) == 1 and C.exhaust_units(3001.0) == 2 and C.exhaust_units(5600.0) == 2 and
          C.exhaust_units(9100.0) == 4, "exhaust units: 3,000 cfm each at most")
    for cfm in (1200.0, 2400.0, 2800.0, 3000.0):
        d = C.grease_duct(cfm)
        v = cfm / (math.pi * (d / 24.0) ** 2)
        check(C.DUCT_V_MIN <= v <= C.DUCT_V_TARGET and (d == C.DUCT_DIAS[0] or
              cfm / (math.pi * ((d - 2.0) / 24.0) ** 2) > C.DUCT_V_TARGET),
              "grease duct for {0:.0f} cfm: {1:.0f}\" at {2:.0f} fpm, the smallest at 2,000 or less".format(cfm, d, v))
    for n in (C.hood_family(1, 18.0), C.hood_family(2, 16.0, 84.0), C.fan_family(18.0)):
        sp = FS.cached_specs().get(n)
        ports = [p for p in FS.spec_ports(sp)] if sp else []
        ex = [p for p in ports if p[0] == "ExhaustAir"]
        want = C.parse_exhaust_family(n)
        check(sp is not None and len(ex) == want[1] and all(abs(p[1] - want[2]) < 1e-6 for p in ex) and
              any(p[0] == FS.VERSION_PARAM for p in sp.params), "sized family {0}: {1} collar(s)".format(n, len(ex)))
    kw = [k for name, _d, k in CH.PRESETS if name == "Grill, larger"][0]
    sc, _i = L.plan(L.Config(**kw))
    h = R.hood_calc(sc.cfg, sc)
    fans = sorted(sc.of("exh_fan"), key=lambda f: f.along)
    check(h["exhaust_cfm"] > C.FAN_CFM_MAX and h["units"] == 2 and len(fans) == 2 and
          sc.hood.family == C.hood_family(2, h["duct_round"], h["spacing"]) and
          all(f.family == C.fan_family(h["duct_round"]) for f in fans),
          "Grill: {0:,.0f} cfm in {1} units, {2} fans".format(h["exhaust_cfm"], h["units"], len(fans)))
    check(all(abs(f.along - (sc.hood.along + o)) < 0.5 for f, o in zip(fans, C.collar_offsets(2, h["spacing"]))),
          "Grill: a fan over each collar")
    check(C.DUCT_V_MIN <= h["v_round"] <= C.DUCT_V_MAX, "Grill: {0:.0f}\" grease ducts at {1:,.0f} fpm".format(
        h["duct_round"], h["v_round"]))
    m = M.get(sc)
    ex = [n for n in m.nets if n.key == "exhaust"]
    check(len(ex) == 2 and all(len(n.edges) == 1 and abs(n.edges[0][2] - h["duct_round"]) < 1e-6 for n in ex),
          "Grill: two grease ducts, straight up, {0:.0f}\"".format(h["duct_round"]))
    ch = R.run(sc)
    check(not [c for c in ch if c.severity in ("fail", "warn") and ("fan" in c.text.lower() or "duct" in c.text)],
          "Grill: no fan or duct warning")
    txt = RT.calc_text(sc.cfg, sc)
    check(u"2 unit(s) of 2,800 cfm" in txt and u"3,000 cfm splits the hood" in txt, "Numbers shows the exhaust units")
    r = RP.replan(as_model(sc))
    check(len(r.of("exh_fan")) == 2 and r.hood.family == sc.hood.family and
          not any(getattr(f, "changed", False) or f.elem_id is None for f in r.of("exh_fan")),
          "Grill replan: both fans kept")
    small, _i = L.plan(L.Config())
    hs = R.hood_calc(small.cfg, small)
    check(hs["units"] == 1 and len(small.of("exh_fan")) == 1 and C.parse_exhaust_family(small.hood.family)[1] == 1,
          "default kitchen: one exhaust unit ({0:,.0f} cfm)".format(hs["exhaust_cfm"]))


def test_arranged_hand_sink():
    """Your arrangement with the one hand sink out of reach of the cook line: the plan adds the second on its own."""
    from commkitchen import arrange as A
    big = L.Config(W=360.0, D=150.0)
    sc, _i = L.plan(big)
    c = A.capture(big, sc)
    for r in c.arrange["items"]:
        if r[0] == "hand_sink":
            r[1], r[2] = "front", 205.0
    s2, _i = L.plan(c)
    far = [x for x in R.run(s2) if x.ref == "FDA 5-204.11" and x.severity == "fail"]
    check(A.active(c) and len(s2.of("hand_sink")) == 2 and not far and
          any(u"Hand sink 2 added" in n for n in s2.notes), "arranged: second hand sink added, {0}".format(
              [x.text for x in far][:1]))


def test_column_taps():
    """Grill as an L: two supply diffusers in one column share a branch (a takeoff and a flex for the near one), no
    clash; a drain keeps clear of every P-trap's body."""
    from commkitchen import choices as CH
    from commkitchen import mep as M
    kw = dict([k for name, _d, k in CH.PRESETS if name == "Grill, larger"][0])
    kw["shape"], kw["hood_pos"] = "ell-left", "left"
    sc, _i = L.plan(L.Config(**kw))
    m = M.get(sc)
    check(not M.problems(m), "Grill L: no pipe or duct problem {0}".format(M.problems(m)[:2]))
    sup = [n for n in m.nets if n.key == "cool_sup"][0]
    adj = {}
    for a, b, d, r in sup.edges:
        adj.setdefault(a, []).append(r)
        adj.setdefault(b, []).append(r)
    taps = [n for n, rs in adj.items() if sorted(rs) == ["branch", "branch", "flex"]]
    check(len(taps) == 1 and len(sup.attach) == len(sc.of("sup_diff")) + 1,         # + the unit's riser
          "Grill L: one diffuser on a takeoff ({0}, {1} ends)".format(len(taps), len(sup.attach)))
    pts, edges = M.merged(m, M.PIPE)
    ad = {}
    for i, e in enumerate(edges):
        ad.setdefault(e[0], []).append(i)
        ad.setdefault(e[1], []).append(i)
    check(not M._trap_clashes(m, pts, edges, ad), "Grill L: drains clear of the P-traps")
    shifted = [list(e) for e in edges]                      # a drain moved under a trap is caught
    dv = m.devices[0]
    top = __import__("commkitchen.sprites", fromlist=["x"]).local_to_room(dv.base, *dv.ports[0][2])
    pts2 = list(pts) + [(top[0] - 30.0, top[1] + 0.5, top[2] - 3.0), (top[0] + 30.0, top[1] + 0.5, top[2] - 3.0)]
    shifted.append([len(pts2) - 2, len(pts2) - 1, 3.0, "spine", "san"])
    check(bool(M._trap_clashes(m, pts2, shifted, ad)), "a drain through a P-trap is a clash")


def test_step_hints():
    """What the window shows beside each placement step, for every preset: an error here stops the whole Create tab."""
    from commkitchen import choices as CH
    from commkitchen import rules as R
    for name, _d, kw in CH.PRESETS:
        sc, _i = L.plan(L.Config(**kw))
        try:
            h = CH.hints(sc, R.run(sc))
            check(u"farthest" in h["hand"], u"step hints: {0}: {1}".format(name, h["hand"]))
        except Exception as ex:
            check(False, u"step hints: {0}: {1}".format(name, ex))


def test_labels():
    """The names on the plan never overlap, whatever the scale, and every piece of equipment keeps its name."""
    from commkitchen import labels as LB
    from commkitchen import sprites as S
    for name, _d, kw in CH_PRESETS():
        sc, _i = L.plan(L.Config(**kw))
        for k in (1.2, 1.6, 2.1, 4.0):
            scr = lambda r: (r[0] * k, -r[3] * k, r[2] * k, -r[1] * k)
            lbs, floor = [], []
            for it in sc.insts:
                if it.eq.mount in (C.CEILING, C.ROOF, C.INFLOOR):
                    continue
                big = it.eq.mount in (C.FLOOR, C.WALL)
                w = len(it.eq.short)
                n = S.wall_normal(it.wall)
                lb = LB.Label(scr(it.body), ([(it.eq.short, 11, 7.2 * w, 14.6)] if big else []) + [(it.eq.short, 9, 5.9 * w, 12.0)],
                              0 if big else 3, (-n[0], n[1]))
                lbs.append(lb)
                if big:
                    floor.append(lb)
            got = LB.place(lbs)
            at = [LB.box(p[0], p[1], w[2], w[3]) for _l, w, p in got]
            over = sum(1 for i in range(len(at)) for j in range(i) if LB.hit(at[i], at[j], 0.0))
            lost = [b.words[0][0] for b in floor if not any(g[0] is b for g in got)]
            check(not over and (k < 1.6 or not lost), "plan names: {0} at {1} px/in: {2} of {3} shown, {4} overlap {5}".format(
                name, k, len(got), len(lbs), over, lost))
    for p, w in ((LB.Label((0, 0, 100, 40), [("A", 9, 30.0, 12.0)]), (50.0, 20.0)),):
        g = LB.place([p, LB.Label((0, 0, 100, 40), [("B", 9, 30.0, 12.0)], 1), LB.Label((45, 15, 55, 25), [("C", 9, 90.0, 60.0)], 2)])
        check(g[0][2] == w and len(g) == 2, "plan names: the middle first, the next shifted, one without a place left out")


def test_caption():
    """The plan's caption names the side the hood is drawn on, for every preset, and for the plan turned."""
    from commkitchen import sprites as S
    src = open(os.path.join(LIB_DIR, "commkitchen", "createtab.py"), "rb").read().decode("utf-8")
    check('hood wall at the {0}' in src and 'S.screen_side("back")' in src, "the caption takes the hood wall's side from the drawing")
    turns = [((1.0, 0.0), (0.0, 1.0)), ((0.0, -1.0), (1.0, 0.0)), ((-1.0, 0.0), (0.0, -1.0)), ((0.0, 1.0), (-1.0, 0.0))]
    for name, _d, kw in CH_PRESETS():
        sc, _i = L.plan(L.Config(**kw))
        ok = sc.hood is None or sc.hood.wall == "back"
        for M in turns:                              # the back wall's middle from the room's, through the drawing's own axes
            (_a, b), (_c, d) = M
            x, y = -b * sc.D / 2.0, -d * sc.D / 2.0
            ok = ok and S.screen_side("back", M) == (("right" if x > 0 else "left") if abs(x) > abs(y) else ("top" if y > 0 else "bottom"))
        check(ok and S.screen_side("back") == "bottom", "plan caption: {0}: hood wall at the {1}".format(name, S.screen_side("back")))


def CH_PRESETS():
    from commkitchen import choices as CH
    return CH.PRESETS


def test_window():
    """The window follows the ODI UI standard (docs/UI_STANDARD.md): every control the Python uses is in app.xaml; no
    style block and no colours in it (odishared.ui.theme); the kit's form, checks and bridge; the standard's words."""
    lib = os.path.join(LIB_DIR, "commkitchen")
    xaml = open(os.path.join(lib, "app.xaml"), "rb").read().decode("utf-8")
    names = set(re.findall(r'x:Name="(\w+)"', xaml))
    src = u"".join(open(os.path.join(lib, n), "rb").read().decode("utf-8") for n in ("app.py", "createtab.py"))
    used = set(re.findall(r"(?:self|app|w|self\.w|self\.app)\.((?:btn|lb|txt|pnl|chk|cb|rb|cv|tab|ex|sp|col|status)[A-Z]?\w*)\b",
                          src))
    used = set(u for u in used if re.match(r"(btn|txt|pnl|chk|tab|lb|cb|rb|ex|cv|sp|col)[A-Z]", u) or u == "statusLabel")
    used -= set(re.findall(r"self\.(\w+)\s*(?:,\s*self\.\w+\s*)*=", src))          # made in code, not in the XAML
    check(not used - names, "every control app.py and createtab.py use is in app.xaml {0}".format(sorted(used - names)))
    check("Window.Resources" not in xaml and "StaticResource" not in xaml, "no style block of its own in app.xaml")
    check(not re.search(r'"#[0-9A-Fa-f]{6}"', xaml), "no colours in app.xaml: Kit* brushes only")
    for tab, form, plan, res in (("tabCreate", "pnlForm", "cvPlan", "pnlChecks"), ("tabCheck", "pnlCkForm", "cvCheck", "pnlCkChecks")):
        at = [xaml.index('x:Name="{0}"'.format(n)) for n in (tab, form, plan, res)]
        check(at == sorted(at), "{0}: settings left, plan in the middle, checks right".format(tab))
    check("UT.apply(self)" in src and "UW.Bridge" in src and "odishared.ui import form" in src,
          "the window takes the kit's theme, bridge and form")
    for old in (u"Update model", u"Arrange automatically", u"\"Remove\"", u"Check room", u"Create new"):
        check(old not in xaml and old not in src, "the standard's words: no {0}".format(old))
    for word in (u'Content="Update"', u"Arrange for me", u"Take out", u"Pick room or line", u"Reference plane",
                 u'Header="  Create  "', u'Header="  Check  "'):
        check(word in xaml, "app.xaml says " + word)
    check("forms.alert(u\"\\n\\n\".join" not in src and "title=u\"Commercial Kitchen\")" not in src,
          "results go in the window, not in a dialog")


# ---------------------------------------------------------------------------
def render(name, sc, checks, scale=4):
    from PIL import Image, ImageDraw
    pad = 40
    W, D = sc.W, sc.D
    img = Image.new("RGB", (int(W * scale + 2 * pad), int(D * scale + 2 * pad + 18 * 14)), "white")
    g = ImageDraw.Draw(img)

    def P(u, v):
        return (pad + u * scale, pad + v * scale)

    def rect(r, outline, fill=None, width=1):
        a, b = P(r[0], r[1]), P(r[2], r[3])
        g.rectangle([a, b], outline=outline, fill=fill, width=width)
    rect((-6, -6, W + 6, D + 6), (40, 40, 40), (200, 200, 200))
    rect((0, 0, W, D), (40, 40, 40), (255, 255, 255))
    d = sc.door
    if d is not None:
        rect((d.lo, D - 1, d.hi, D + 6), (255, 255, 255), (255, 255, 255))
        for _n, z in d.zones(W, D, C.AISLE_MIN):
            rect(z, (239, 68, 68))
    for i in sc.insts:
        for zd in i.zdefs:
            z = i.zones[zd.name]
            col = {S.WORK: (203, 213, 225), S.KEEP: (234, 88, 12), S.INFO: (250, 204, 21)}[zd.kind]
            if zd.kind != S.WORK:
                rect(z, col)
    order = {C.CEILING: 5, C.HOOD: 4, C.WALLHIGH: 3, C.INFLOOR: 2, C.UNDER: 1}
    for i in sorted(sc.insts, key=lambda x: order.get(x.eq.mount, 0)):
        rgb = i.eq.rgb
        if i.eq.mount == C.HOOD:
            rect(i.body, (71, 85, 105), None, 3)
            continue
        if i.eq.mount == C.CEILING:
            rect(i.body, rgb, None, 2)
        elif i.eq.mount in (C.UNDER,):
            rect(i.body, rgb, None, 1)
        else:
            fill = tuple(int(c + (255 - c) * 0.55) for c in rgb)
            rect(i.body, rgb, fill, 2)
        cu, cv = i.centre()
        g.text(P(cu - len(i.eq.short) * 0.6, cv - 1.2), i.eq.short, fill=(0, 0, 0))
        for s in i.guards:
            du, dv = S.wall_dir(i.wall)
            a = i.hi if s == "hi" else i.lo
            p0 = S.wall_point(i.wall, a, 0, W, D)
            p1 = S.wall_point(i.wall, a, i.d + 2, W, D)
            g.line([P(*p0), P(*p1)], fill=(0, 0, 0), width=3)
    y = pad + D * scale + 16
    g.text((pad, y - 12), u"%s  %s x %s  %.0f sf" % (name, C.fmt_ft_in(W), C.fmt_ft_in(D), sc.area_sf()), fill=(0, 0, 0))
    for c in [c for c in checks if c.severity in ("fail", "warn")][:12]:
        g.text((pad, y), (u"%s %s" % (c.severity.upper(), c.text))[:150].encode("ascii", "replace").decode(),
               fill=(200, 0, 0) if c.severity == "fail" else (180, 110, 0))
        y += 14
    if not os.path.isdir(OUT_DIR):
        os.makedirs(OUT_DIR)
    img.save(os.path.join(OUT_DIR, name + ".png"))


def test_hood_and_shapes():
    """The hood is the next stock size over the cook line; every shape fits with a clean route, gas above or below."""
    from commkitchen import mep as M
    for hot, want in ((["fryer", "fryer", "griddle36", "range36"], 120.0), (["fryer", "fryer", "griddle36"], 96.0),
                      (["griddle24"], 48.0)):
        cfg = L.Config(hot=hot)
        check(L.hood_len(cfg) == want, "hood: %s -> %g in (want %g)" % ("+".join(hot), L.hood_len(cfg), want))
    for shape in ("rect", "L-left", "L-right", "galley"):
        for gas in ("ceiling", "floor"):
            cfg = L.Config(shape=shape, sides=dict(L.SHAPE_SIDES[shape]), gas_route=gas)
            sc, info = L.plan(cfg)
            bad = [c.text for c in R.run(sc) if c.severity == "fail"] + M.problems(M.get(sc))
            check(info["ok"] and not bad, "shape %s, gas %s: %s" % (shape, gas, bad[:3]))
            off = [i.key for i in sc.insts if i.eq.mount == C.WALL and not sc.cfg.stands(i.wall)]
            check(not off, "shape %s: wall items only on walls %s" % (shape, off))


def test_circuits():
    """Every powered item has one circuit; breakers carry 125 %; hard-wired items get a disconnect."""
    from commkitchen import choices as CH
    from commkitchen import elec as E
    for hard in ([], CH.PLUGGABLE):
        sc, _i = L.plan(L.Config(hardwired=list(hard)))
        cs = E.circuits(sc)
        items = [i for i in sc.insts if i.eq.mount in (C.FLOOR, C.WALL) and i.eq.kw]
        got = [c.item for c in cs if getattr(c, "item", None) is not None]
        check(all(sum(1 for g in got if g is i) == 1 for i in items), "circuits: one for each powered item")
        check(all(c.breaker >= c.amps * 1.25 - 0.01 for c in cs), "circuits: breakers at 125 %")
        check(all(c.members for c in cs), "circuits: every circuit has something on it")
        sp = [x for c in cs for x in c.slots]
        check(len(sp) == len(set(sp)), "circuits: panel spaces used once")
        n = len([d for d in sc.of("disconnect")])
        check((n >= len(items)) if hard else n <= 1, "circuits: %d disconnects, hard=%s" % (n, bool(hard)))


def test_choices():
    """The steps read back what they set, and the compared layouts use walls they have."""
    from commkitchen import choices as CH
    for st in CH.STEPS:
        for c in st.choices:
            cfg = L.Config()
            st.put(cfg, c.key)
            check(st.current(cfg) == c.key, "step %s: %s reads back" % (st.key, c.key))
    cfg = L.Config()
    check(all(st.current(cfg) != CH.CUSTOM for st in CH.STEPS), "steps: the default kitchen is one of the choices")
    check(CH.cook_order(["range36", "fryer", "griddle36"]) == ["fryer", "griddle36", "range36"], "cook order")
    sc, _i = L.plan(cfg)
    b = CH.as_built(cfg, sc.insts)
    check(sorted(b.hot) == sorted(cfg.hot) and CH.qty(b, "three_comp") == 1, "as built: the design of a planned kitchen")


def as_model(sc):
    """The planned kitchen as reader.py would read it back: ids, the tool's items, real connectors."""
    import copy
    from commkitchen import mep as M
    ports = M.inst_ports(sc, sc.cfg, None, 6.0, R.roof_h(sc.cfg))
    out = []
    for k, i in enumerate(sc.insts):
        j = copy.copy(i)
        j.elem_id, j.tool, j.guards, j.serves, j.of, j.ports = 1000 + k, True, list(i.guards), [], None, ports.get(k)
        j.role = None
        if j.source == "plan":
            j.source = "model"
        out.append(j)
    s = S.Scene(sc.cfg, sc.W, sc.D, sc.door, out)
    s.t_wall = 6.0
    return s


def stand(room, cfg, keep=None):
    """The kitchen laid out in the room, read back as standing there; keep: only these items."""
    from commkitchen import roomfit as RF
    p = RF.arrange(cfg, room)
    if keep:
        p.sc.insts = [i for i in p.sc.insts if i.key in keep]
    sc = as_model(p.sc)
    for i in sc.insts:
        i.ours = True
    room.scenes, room.design, room._views = {p.turn: sc}, L.Config.from_dict(p.sc.cfg.to_dict()), {}
    return p


def test_layout_standard():
    """docs/LAYOUT_STANDARD.md, "Testing it": a grid of rooms, each arranged or given an offer that passes, the least."""
    import time
    from commkitchen import choices as CH
    from commkitchen import roomfit as RF
    door = {"none": lambda W: [], "lo": lambda W: [(0, 24.0, 36.0, "in")], "mid": lambda W: [(0, W / 2.0, 36.0, "in")]}
    RF.arrange(L.Config(), RF.rectangle(150.0, 150.0, []))     # not timed: the first one loads and compiles (IronPython)
    for who, kw, cases in (("default", {}, ("none", "lo", "mid")), ("small fry", dict(hot=["fryer", "fryer", "griddle36"]), ("none", "mid")),
                           ("no hood", dict(hood_on=False), ("lo",))):
        cfg, worst, odd, n = L.Config(**kw), (0.0, None), [], 0
        for dn in cases:
            good = {}
            for W in range(120, 289, 42):
                for D in range(120, 289, 42):
                    t0 = time.time()
                    p = RF.arrange(cfg, RF.rectangle(float(W), float(D), door[dn](W)))
                    worst = max(worst, (time.time() - t0, (dn, W, D)))
                    good[W, D] = p is not None and not p.sc.failures
                    n += 1
            odd += [(dn, a) for a, ok in good.items() if not ok and any(
                [g and b[0] <= a[0] and b[1] <= a[1] for b, g in good.items()])]
        check(not odd, "standard, %s: no room fails where a smaller one passes, %d rooms %s" % (who, n, odd[:3]))
        t, (dn, W, D) = worst
        again = None
        if t >= 2.0:                           # a pause of the whole process (memory let go) can fall in any room: once more
            L._PLANS.clear()
            t0 = time.time()
            RF.arrange(cfg, RF.rectangle(float(W), float(D), door[dn](W)))
            again = time.time() - t0
        check(min(t, again or t) < 2.0, "standard, %s: the slowest room takes %.2f s%s, door %s, %d x %d (under 1 s on a free "
              "machine; IronPython spreads the layout tries over the cores)" % (
                  who, t, "" if again is None else " (again: %.2f s)" % again, dn, W, D))
    # offers: the least first, every one passes, an inch less does not
    cfg = L.Config()
    for W, D, dn in ((144.0, 144.0, "lo"), (168.0, 156.0, "mid"), (156.0, 156.0, "lo")):
        room = RF.rectangle(W, D, door[dn](W))
        got, why = RF.offers(cfg, room)
        t = "offers %gx%g %s: " % (W, D, dn)
        mv = [o for o in got if o.kind == "walls"]
        check(mv and all([not o.plan.sc.failures and not fails(R.run(o.plan.sc)) for o in got]), t + "all pass %s" % [o.label for o in got])
        check([sum(o.moves.values()) for o in mv] == sorted([sum(o.moves.values()) for o in mv]), t + "the least first")
        for o in mv:
            for s, d in o.moves.items():
                p = RF.arrange(cfg, room, None, dict([(k, v - (k == s)) for k, v in o.moves.items()]))
                check(p.sc.failures or fails(R.run(p.sc)), t + "%s: an inch less fails" % o.label)
            q = o.plan.turn
            check(len(RF.moved_lines(room, q, o.moves)) == len(o.moves), t + "the plan has the wall's old place")
    room = RF.rectangle(120.0, 120.0, door["mid"](120.0))
    mv = [o for o in RF.offers(cfg, room)[0] if o.kind == "walls"]
    check(mv and len(mv[0].moves) == 2 and not RF.wall_moves(cfg, RF.rectangle(120.0, 120.0, door["mid"](120.0), tops={0: 0, 1: 0, 3: 0})),
          "offers: two walls only when no single one does it %s" % [o.label for o in mv])
    room = RF.rectangle(144.0, 144.0, door["lo"](144.0), tops={0: 0, 1: 6, 2: 0, 3: 0})
    got, why = RF.offers(cfg, room)
    check(not [o for o in got if o.kind == "walls"] and "cannot move" in why and "0'-6\"" in why, "offers: none, and why: %s" % why)
    # the hood set where it does not work: another place for it is the offer, and no wall moves
    tried = 0
    for W in range(150, 235, 12):
        room = RF.rectangle(float(W), 168.0, door["lo"](W))
        held = L.Config(hood_pos="center")
        if not RF.arrange(held, room, 0).sc.failures or RF.arrange(cfg, room, 0).sc.failures:
            continue
        got, _w = RF.offers(held, room, 0)
        tried += 1
        check(got and got[0].kind == "again" and not [o for o in got if o.moves], "offers %d: the same walls before any move %s" % (
            W, [o.label for o in got]))
    check(tried, "offers: a hood held where it does not fit")
    # a hood that stands there never moves; the rest is laid out under and around it
    for keep in (("hood",), ("hood", "range36", "three_comp"), None):
        room = RF.rectangle(216.0, 160.0, [(2, 60.0, 36.0, "in")])
        p0 = stand(room, cfg, keep)
        c = RF.wanted(cfg if keep else CH.as_built(room.design, [i for i in room.scenes[p0.turn].insts if i.source != "exterior"]), room)
        p = RF.arrange(c, room)
        was = dict([(i.elem_id, (i.wall + "", i.along)) for i in room.scenes[p0.turn].insts])
        off = [i.key for i in p.sc.insts if i.elem_id is not None and i.solid | (i.key == "hood") and
               (i.wall + "", i.along) != was[i.elem_id]]
        check(not p.sc.failures and not fails(R.run(p.sc)) and not off and len(p.sc.of("hood")) == 1,
              "standing %s: laid out round it, nothing moved %s" % (keep or "kitchen", off or p.sc.failures[:2]))
        if keep is None:
            check(not [i for i in p.sc.insts if i.elem_id is None], "standing kitchen: complete, nothing added")
    room = RF.rectangle(160.0, 150.0, [(2, 60.0, 36.0, "in")])
    p0 = stand(room, cfg, ("hood",))



    room.scenes[p0.turn].hood.elem_id = type("Int64", (int,), {})(1000)       # as Revit gives it: json does not take it
    room._views = {}
    row = room.view(p0.turn).into(RF.wanted(cfg, room)).standing[0]
    check(type(row["id"]) is int, "standing: element ids that can be stored")
    side = room.view(p0.turn).names["back"]
    got, _w = RF.offers(RF.wanted(cfg, room), room)
    check(got and all([side not in o.moves for o in got]) and "stands against it" in RF.top(room, side)[1],
          "standing hood: its wall stays, the offers are %s" % [o.label for o in got])
    for o in got:
        h = o.plan.sc.hood
        off = [a - b for a, b in zip(room.view(o.plan.turn, o.moves).to((0.0, 0.0)), room.view(o.plan.turn).to((0.0, 0.0)))]
        check(abs(h.along - off[0] - room.scenes[p0.turn].hood.along) < 0.01, "standing hood: not moved by '%s'" % o.label)
    # a column, a second door, an L, a jog, a room that is neither
    col = (90.0, 90.0, 108.0, 108.0)
    room = RF.rectangle(228.0, 192.0, [(0, 24.0, 36.0, "in"), (2, 60.0, 36.0, "in")], [(u"Column", col, 0.0, 120.0)])
    p = RF.arrange(cfg, room)
    z = [r for d in p.sc.doors() for _n, r in d.zones(p.sc.W, p.sc.D, C.AISLE_MIN)]
    hit = [i.key for i in p.sc.insts if i.solid and (L.hits_any(i.body, z) or L.overlaps(i.body, p.sc.blocks[0].body))]
    check(not p.sc.failures and not fails(R.run(p.sc)) and len(p.sc.doors()) == 2 and not hit, "a column and two doors kept clear %s" % hit)
    ell = RF.polygon([(0.0, 0.0), (200.0, 0.0), (200.0, 110.0), (110.0, 110.0), (110.0, 200.0), (0.0, 200.0)], [(0, 30.0, 36.0, "in")])
    p = RF.arrange(cfg, ell)
    check(len(RF.turns(ell)) >= 2 and L.is_ell(p.sc.cfg) and not p.sc.failures, "an L-shaped room is laid out as an L %s" % p.sc.failures[:2])
    tight = RF.polygon([(0.0, 0.0), (170.0, 0.0), (170.0, 90.0), (90.0, 90.0), (90.0, 160.0), (0.0, 160.0)], [(0, 30.0, 36.0, "in")])
    got, why = RF.offers(cfg, tight)
    check(got or why, "an L that is too small: offers %s or why none: %s" % ([o.label for o in got], why))
    jog = RF.polygon([(0.0, 0.0), (216.0, 0.0), (216.0, 150.0), (196.0, 150.0), (196.0, 170.0), (0.0, 170.0)], [(0, 24.0, 36.0, "in")])
    p = RF.arrange(cfg, jog)
    check(not p.sc.failures and not L.is_ell(p.sc.cfg) and len(p.sc.blocks) == 1, "a jog is kept clear, not an L")
    tee = RF.polygon([(0.0, 100.0), (100.0, 100.0), (100.0, 0.0), (200.0, 0.0), (200.0, 100.0), (300.0, 100.0), (300.0, 200.0), (0.0, 200.0)])
    check("rectangle or an L" in (RF.blocked(tee) or ""), "a T-shaped room: the reason is given")


def test_smallest():
    """No room given: a plain search of every size, 8 in. by 8 in., finds nothing smaller by more than 5%."""
    for who, kw in (("small fry", dict(hot=["fryer", "fryer", "griddle36"])), ("no hood", dict(hood_on=False))):
        sc, info = L.plan(L.Config(**kw))
        most, less, n = 0.95 * sc.W * sc.D, [], 0
        for W in range(96, 300, 8):
            for D in range(96, 300, 8):
                if not 0.75 * most <= W * D < most or max(W, D) > L.Config().max_ratio * min(W, D):
                    continue
                n += 1
                c = L.Config(W=float(W), D=float(D), **kw)
                got = L.first_fit(c)
                if got is not None and not L.by_hood(got, c.W, c.D):
                    less.append((W, D))
        check(info["ok"] and n > 20 and not less, "smallest, %s: %.0f sf, %d smaller rooms tried %s" % (who, sc.area_sf(), n, less[:3]))


def test_fitting_directions():
    """The pipes' directions are the model's, not the kitchen's: a hood on an east or west wall turns the wyes too."""
    path = os.path.join(LIB_DIR, "commkitchen", "mepbuild.py")
    with io.open(path, encoding="utf-8") as fh:
        src = fh.read().split("\n")
    at = [i for i, x in enumerate(src) if x.startswith("def _dir_from(")][0]
    end = [i for i, x in enumerate(src) if i > at and x[:1].strip()][0]
    from commkitchen import mep as M

    class P(object):
        def __init__(self, *a):
            self.X, self.Y, self.Z = a

    class Fr(object):
        def vec(self, du, dv):                            # the kitchen turned 90 degrees
            return P(-dv, du, 0.0)

    class G(object):
        fr, pts = Fr(), {0: (0.0, 0.0, 0.0), 1: (10.0, 0.0, 0.0)}
    scope = {"M": M, "XYZ": P}
    exec(compile("\n".join(src[at:end]) + "\n", "mepbuild.py", "exec"), scope)
    d = scope["_dir_from"](None, G(), (0, 1), 0)
    check((round(d.X, 6), round(d.Y, 6), d.Z) == (0.0, 1.0, 0.0), "fittings turn with the kitchen")


def test_wet_round_a_corner():
    """The wet items together: near each other along the walls, round a corner too."""
    from commkitchen import roomfit as RF
    n, round_, far = 0, 0, []
    for W in range(144, 265, 24):
        for D in range(120, 217, 24):
            sc = RF.arrange(L.Config(), RF.rectangle(float(W), float(D), [(0, 24.0, 36.0, "in")])).sc
            wet = sc.of("three_comp", "dump_sink")
            if sc.failures or len(wet) < 2:
                continue
            n += 1
            round_ += wet[0].wall != wet[1].wall
            far += [(W, D)] if not L.together(sc.cfg, sc.W, sc.D, wet[0], wet[1]) else []
    check(n > 10 and round_ and len(far) * 4 <= n, "wet items near each other: %d rooms, %d round a corner, %d apart %s" % (
        n, round_, len(far), far[:3]))


def test_drainage():
    """Floor sinks by the size of the sink and the DFU; every bowl over a floor sink; pipe and vent sizes by DFU."""
    from commkitchen import drainage as DR
    from commkitchen import famspecs as FS
    from commkitchen import mep as M
    check(DR.size_for(DR.CWV_DFU, 14, 2) == 2.5 and DR.size_for(DR.CWV_DFU, 21) == 5.0, "CWV size by DFU (IPC 915.2.2)")
    # every branch into the drain at 45 degrees (or square through a combination wye); cleanouts in reach
    for shape in ("rect", "L-left", "L-right", "galley"):
        sc, _i = L.plan(L.Config(shape=shape, sides=dict(L.SHAPE_SIDES[shape])))
        mp = M.get(sc)
        acc = [i for i, it in enumerate(sc.insts) if it.key in ("grease_int", "insp_chamber")]
        co = M.cleanouts(mp, access=acc)
        check(all([c["far"] <= 1200.0 and c["bend"] <= 480.0 for c in co.values()]) and "grease" in co,
              "cleanouts %s: %s" % (shape, dict((k, (round(c["far"]), round(c["bend"]))) for k, c in co.items())))
        n = mp.net("grease")
        sq = [tuple(q) for q in mp.data.get("combo_wyes", [])]
        bad = []
        for e in [e for e in n.edges if e[3] == "spine"]:
            for i in (e[0], e[1]):
                br = [f for f in n.edges if f[3] == "branch" and i in (f[0], f[1])]
                for f in br:
                    o = n.pts[f[1] if f[0] == i else f[0]]
                    d = M._unit(n.pts[i], o)
                    flat = abs(d[2]) < 0.2
                    if flat and abs(abs(d[0]) - abs(d[1])) > 0.1 and n.pts[i] not in sq:
                        bad.append(n.pts[i])
        check(not bad, "45 degree branch entries %s: %s" % (shape, bad[:2]))
    # the DFU in the families: the ODI ones carry it, a placed family's own value wins
    info = dict((x[0], x[3]) for x in FS._info(C.EQUIP["three_comp"]))
    check(info.get("ODI DFU") == "2" and DR.dfu_of(u"3 DFU", None) == 3.0 and DR.dfu_of(u"", 1.0) == 1.0,
          "ODI DFU in the families: %s" % info.get("ODI DFU"))
    sc, _i = L.plan(L.Config())
    mop = sc.of("mop_sink")[0]
    g0 = R.gi_calc(sc.cfg, sc.insts, sc.W, sc.D)["dfu"]
    mop.dfu_own = DR.eq_dfu(mop) + 4.0
    g1 = R.gi_calc(sc.cfg, sc.insts, sc.W, sc.D)["dfu"]
    del mop.dfu_own
    check(abs(g1 - g0 - 4.0) < 1e-6, "a family's own DFU sizes the interceptor: %s -> %s" % (g0, g1))
    check(DR.vent_size(3.0) == 1.5 and DR.vent_size(1.5) == 1.25 and DR.vent_size(4.0, 50.0) == 2.5,
          "vent half the drain, 1-1/4 min, one size up past 40 ft (IPC 906.2)")
    eq = C.EQUIP["three_comp"]
    check(len(DR.groups(eq)) == 1, "default 3-comp sink: one floor sink")
    w0, b0 = eq.w, eq.bowls
    try:
        eq.w = 120.0
        check(len(DR.groups(eq)) == 2, "120 in 3-comp sink: bowls too far apart for one floor sink -> 2")
        eq.w, eq.bowls = 132.0, 5
        check(len(DR.groups(eq)) >= 2, "5-bowl sink: more lines than one floor sink takes -> 2+")
        eq.w, eq.bowls = 120.0, 3
        L._PLANS.clear()
        FS._CACHE[:] = []                      # the family as the longer sink: wider bowls
        sc, _i = L.plan(L.Config(W=300.0, D=168.0))
        tc = sc.get("three_comp")
        fs = [f for f in sc.insts if f.key == "floor_sink" and "three_comp" in f.serves]
        check(tc is not None and len(fs) == 2, "120 in sink placed with two floor sinks (%d)" % len(fs))
        g = R.gi_calc(sc.cfg, sc)
        check(abs(sum(r[1] for r in g["rows"]) - g["dfu"]) < 1e-6 and all(x["ok"] for x in g["sinks"]),
              "floor sinks within their lines and DFU %s" % [(x["lines"], x["dfu"]) for x in g["sinks"]])
        tot = sum(d for f in sc.insts if f.key == "floor_sink" for _k, _n, d in getattr(f, "outlets", []) if _k == "three_comp")
        check(abs(tot - 6.0) < 1e-6, "the sink's 6 DFU counted once over its two floor sinks (%g)" % tot)
        mp = M.get(sc)
        ind = mp.net("indirect")
        lines = [e for e in ind.edges if e[3] == "indirect three_comp"]
        mine = set([e[0] for e in lines] + [e[1] for e in lines])
        ends = [ind.pts[n] for n, k in ind.ends.items() if k == "air gap" and n in mine]
        near = [min(math.hypot(p[0] - f.centre()[0], p[1] - f.centre()[1]) for f in fs) for p in ends]
        check(lines and max(near) < 9.0, "every bowl's air gap over a floor sink (%.1f in)" % max(near))
        sz = mp.data["dfu_sizes"]
        check(sz["grease_main"] >= sz["grease_req"] and sz["cwv_vent"] >= sz["cwv_vent_req"], "drains and vents at least the DFU size %s" % sz)
        check(not M.problems(mp), "long sink routes clean %s" % M.problems(mp)[:3])
        from commkitchen import replan as RP
        r = RP.replan(as_model(sc))
        check(not r.removed and not [i for i in r.insts if i.elem_id is None], "long sink: Kitchen Check keeps both floor sinks %s" % r.changes)
    finally:
        eq.w, eq.bowls = w0, b0
        L._PLANS.clear()
        FS._CACHE[:] = []


def test_duct_notes():
    """The plan's note and the check say the same about the ducts, and every room has a clean route: a riser above a
    duct's layer is not in its way; a main over a diffuser's neck is a clash."""
    from commkitchen import mep as M
    from commkitchen import roomfit as RF
    left = []
    for W in range(120, 289, 24):
        for D in (120, 168, 192, 216, 240):
            p = RF.arrange(L.Config(), RF.rectangle(float(W), float(D), [(0, 60.0 if W < 150 else 84.0, 36.0, "out")]))
            mp = M.get(p.sc)
            bad = M.problems(mp, kinds=(M.DUCT,))
            said = [n for n in mp.notes if n.startswith(u"Ducts: ")]
            check(bool(bad) == bool(said) and (not bad or bad[0] in said[0]), "ducts {0}x{1}: the note says what the check says".format(W, D))
            if bad:
                left.append((W, D, bad[0]))
    check(not left, "ducts: a clean route in every room {0}".format(left))
    net = M.Net("cool_sup", "sup", M.DUCT, u"Cooling supply")
    net.path([(0.0, 0.0, 129.0), (60.0, 0.0, 129.0), (120.0, 0.0, 129.0)], 14.0, "main")
    net.path([(60.0, 0.0, 129.0), (60.0, 17.0, 129.0)], 14.0, "branch")
    net.path([(60.0, 17.0, 129.0), (60.0, 2.0, 128.0)], 14.0, "flex")
    mp = M.MepPlan()
    mp.nets.append(net)
    check([x for x in M.problems(mp) if u"clash" in x], "ducts: a main over the neck of its own diffuser is a clash")


def test_door_positions():
    """Rooms whose door position left a clash: risers past one ring corner tee off each other, the drain choices are
    also tried together, and Arrange takes another hood wall that serves as well when the piping of the first clashes."""
    from commkitchen import mep as M
    from commkitchen import roomfit as RF
    for W, D, door, how in DOOR_ROOMS:
        room = RF.rectangle(float(W), float(D), [(0, door, 36.0, "in")])
        p = RF.piped(RF.arrange(L.Config(hood_pos="auto"), room), room, 4.875)
        mp = M.get(p.sc, 4.875)
        bad = M.problems(mp)
        check(not p.sc.failures and not bad, "%dx%d, door at %g: clean (%s) %s" % (W, D, door, how, bad[:2]))
    # two risers past one corner: the farther tees off the nearer one's line point, the piece between carries both
    r, a, b = (4.0, 26.0, 183.0), (4.0, 22.0, 183.0), (4.0, 13.0, 183.0)
    got = M._chain_legs([[(100.0, 26.0, 183.0)], [r, a, (-2.4, 22.0, 183.0)], [r, b, (-2.4, 13.0, 183.0)]],
                        [(1.0, "main"), (0.5, "branch"), (0.75, "branch")])
    check(got[0] is None and got[1] == (r, 0.75, "branch") and got[2] == (a, 0.75, "branch"),
          "risers past one corner chain %s" % (got,))
    c = M.drain_combos()
    check(len(c) > 1000 and c[:2] == [{"spine": 6, "san": 0, "exit": 1, "gi": 3}, {"spine": 8, "san": 4, "exit": 0, "gi": 3}],
          "the drain choices tried together come in the same order on every engine %s" % c[:2])


def test_update_keeps_routes():
    """Update routes a kitchen as Place did: read back from Revit (float noise in every position and connector, the items
    in another order, their connectors too) and started from the choices, the order and the floor sinks' roles stored with the room, every
    pipe and the building connections stay;
    and the routing counts its tries, never the clock."""
    import random
    from commkitchen import mep as M
    from commkitchen import replan as RP
    from commkitchen import roomfit as RF
    check(not hasattr(M, "BUDGET"), "the route search stops by a count of tries, not by the clock")

    def nets(mp):
        return sorted([(n.key, sorted([(tuple(round(x, 2) for x in n.pts[a]), tuple(round(x, 2) for x in n.pts[b]), d, r)
                                        for a, b, d, r in n.edges])) for n in mp.nets])
    rnd = random.Random(7)
    for W, D, door in ((180, 180, 94.0), (156, 156, 40.0), (190, 204, 128.0), (240, 204, 112.0), (120, 216, 22.0)):
        room = RF.rectangle(float(W), float(D), [(0, door, 36.0, "in")])
        sc = RF.piped(RF.arrange(L.Config(hood_pos="auto"), room), room, 4.875).sc
        mp = M.get(sc, 4.875)
        for _n in range(2):
            s = as_model(sc)
            s.t_wall = 4.875
            rnd.shuffle(s.insts)

            def nz(x):
                return x + rnd.choice((-1.0, 1.0)) * 1e-7 * rnd.random()
            for i in s.insts:
                i.along, i.y0 = S.snap(nz(i.along)), S.snap(nz(i.y0))
                i.body = tuple(S.snap(nz(x)) for x in i.body)
                if i.ports:
                    i.ports = [(q[0], q[1], tuple(nz(x) for x in q[2]), q[3]) + tuple(q[4:]) for q in i.ports]
                    rnd.shuffle(i.ports)                 # Revit lists an item's connectors in no fixed order
            s.routes, s.order = dict(mp.tweak), RP.order_of(sc)
            m1 = M.get(RP.replan(s), 4.875)
            check(nets(m1) == nets(mp) and not m1.data["tries"],
                  "%dx%d, door at %g: Update keeps every route (tries %s)" % (W, D, door, m1.data["tries"]))

    # a kitchen placed before the choices were stored (other routes): the first Update keeps its water, gas, sewer and vent
    # connections where they add no problem, the second changes nothing
    from commkitchen import mepcheck as MC

    def opens(mp):
        return sorted([(n.key, tuple(round(x, 1) for x in n.pts[k])) for n in mp.nets for k, v in n.ends.items() if v == "open"])
    for W, D, door, old in ((190, 204, 128.0, {"exit": 2}), (264, 144, 40.0, {"vtr": 10, "cw_src": -1})):
        room = RF.rectangle(float(W), float(D), [(0, door, 36.0, "in")])
        sc = RF.piped(RF.arrange(L.Config(hood_pos="auto"), room), room, 4.875).sc
        om = M._plan_once(sc, sc.cfg, 4.875, None, dict(old), ducts=False)
        s = as_model(sc)
        s.t_wall = 4.875
        rnd.shuffle(s.insts)
        s.ends_were = [(o.cls, o.pt) for o in MC.from_plan(sc, om).opens]
        s1 = RP.replan(s)
        m1 = M.get(s1, 4.875)
        check(opens(m1) == opens(om) and not M.pipe_problems(m1),
              "%dx%d, door at %g, placed before: Update keeps the building connections %s" % (W, D, door, m1.tweak))
        s2 = as_model(s1)
        s2.t_wall = 4.875
        rnd.shuffle(s2.insts)
        s2.routes, s2.order = dict(m1.tweak), RP.order_of(s1)
        m2 = M.get(RP.replan(s2), 4.875)
        check(nets(m2) == nets(m1) and not m2.data["tries"], "%dx%d, door at %g: the second Update changes nothing" % (W, D, door))


DOOR_ROOMS = [(190, 204, 128.0, "two water risers past one ring corner"), (192, 192, 130.0, "the same"),
              (168, 180, 110.0, "drain choices together"), (240, 204, 112.0, "drain choices together"),
              (252, 204, 22.0, "a building drain long enough for its fittings"),
              (252, 192, 184.0, "the other hood wall, as good"),
              (168, 180, 94.0, "a branch crossed over the spine drops a line further out"), (180, 180, 94.0, "the same")]


def test_fitting_room():
    """No pipe is shorter than the fittings at its ends take, as measured in Revit (fittings.py), over a grid of rooms: gas,
    water and drains; and a joint nobody measured is told, not assumed."""
    from commkitchen import fittings as FT
    from commkitchen import mep as M
    from commkitchen import roomfit as RF

    def scene(W, D, kw, door=None):
        if door is None:
            return L.plan(L.Config(W=float(W), D=float(D), **kw))[0]
        return RF.arrange(L.Config(**kw), RF.rectangle(float(W), float(D), [(0, door, 36.0, "in")])).sc
    cases = [(W, D, kw, None) for W in (120, 152, 190, 228, 288) for D in (120, 168, 204, 240)
             for kw in ({}, {"gas_route": "floor"})]
    cases += [(190, 204, {"hood_pos": "auto"}, d) for d in (40.0, 132.0, 150.0)] + [(168, 180, {"hood_pos": "auto"}, 40.0)]
    short, unknown, n = {}, [], {}
    for W, D, kw, door in cases:
        mp = M.get(scene(W, D, kw, door), 4.875)
        pts, edges = M.merged(mp, M.PIPE)
        for e in edges:
            n[FT.KIND[e[4]]] = n.get(FT.KIND[e[4]], 0) + 1
        got, un = M.short_pipes(pts, edges)
        for i, length, need in got:
            short.setdefault(FT.KIND[edges[i][4]], []).append((W, D, door, edges[i][3], round(length, 1), round(need, 1)))
        unknown += [(W, D, M._fmt(pts[k])) for k in un]
    for kind, name in (("steel", "gas"), ("copper", "water"), ("dwv", "drains and vents")):
        check(n.get(kind, 0) > 200 and not short.get(kind), "%s: every piece has room for its fittings, %d pieces in %d rooms %s" % (
            name, n.get(kind, 0), len(cases), short.get(kind, [])[:3]))
    check(not unknown, "every joint the router makes was measured %s" % unknown[:3])
    # the piece of the reported kitchen: tee 2" with its reducer, then a 1-1/2" elbow, 6-1/2" apart; they take 7"
    pts = [(-40.0, 0.0, 0.0), (0.0, 0.0, 0.0), (40.0, 0.0, 0.0), (0.0, 6.5, 0.0), (0.0, 6.5, -40.0)]

    def piece(main, dia, net):
        return M.short_pipes(pts, [[0, 1, main, "main", net], [1, 2, main, "main", net], [1, 3, dia, "riser", net],
                                   [3, 4, dia, "riser", net]])
    got, _un = piece(2.0, 1.5, "gas")
    check([round(x[2], 1) for x in got] == [7.0], "a 6-1/2 in. piece between a 2 in. tee and an elbow is short %s" % got)
    check(not piece(1.5, 1.5, "gas")[0] and not piece(1.25, 0.5, "cw")[0], "the same piece is long enough for smaller ones")
    check(len(piece(2.0, 2.0, "san")[0]) == 0 and len(piece(3.0, 2.0, "san")[0]) == 1, "drains: the reducer counts too")
    check(piece(1.75, 1.0, "gas")[1] == [1] and FT.tee("cw", 4.0, 4.0, 1.0) is None, "a size that was not measured is told")


def test_replan():
    """Update: nothing changes when nothing moved; the hood and the devices follow what did."""
    from commkitchen import mep as M
    from commkitchen import replan as RP
    base, _i = L.plan(L.Config(W=264.0, D=144.0))
    r = RP.replan(as_model(base))
    check(not r.removed and not [i for i in r.insts if i.elem_id is None], "replan: unchanged kitchen stays %s" % r.changes)
    check(not M.problems(M.get(r)), "replan: unchanged kitchen routes clean")
    s = as_model(base)
    for i in s.insts:
        i.label = u"ODI - CK " + i.key              # as the reader names them
    g0, g1 = M.get(base).data["gas"], M.get(RP.replan(s)).data["gas"]
    check([g0[k] for k in ("main", "cook", "heater")] == [g1[k] for k in ("main", "cook", "heater")],
          "replan: gas pipes keep their sizes {0}".format([(g0[k], g1[k]) for k in ("main", "cook", "heater")]))
    s = as_model(base)
    s.insts = [i for i in s.insts if i.key != "range36"]
    r = RP.replan(s)
    check(r.hood.w == 96.0 and r.hood.elem_id is not None, "replan: range deleted -> 8 ft hood, same element")
    check(not M.problems(M.get(r)) and not [c for c in R.run(r) if c.severity == "fail"], "replan: range deleted passes")
    s = as_model(base)
    s.insts = [i for i in s.insts if i.key not in ("mop_sink", "hand_sink", "reachin_frz1")]
    r = RP.replan(s)
    new = set(i.key for i in r.insts if i.elem_id is None)
    check(set(("mop_sink", "hand_sink", "reachin_frz1")) <= new, "replan: missing items come back %s" % sorted(new))
    ids = [i.elem_id for i in r.insts if i.elem_id is not None]
    check(len(ids) == len(set(ids)) and not set(ids) & set(r.removed), "replan: each element once, none both kept and removed")


def test_replan_shapes():
    """L and galley kitchens read back unchanged; the water heater is over the mop sink; circuits use plain names."""
    from commkitchen import elec as E
    from commkitchen import mep as M
    from commkitchen import replan as RP
    for shape in ("L-left", "L-right", "galley"):
        sc, _i = L.plan(L.Config(shape=shape, sides=dict(L.SHAPE_SIDES[shape])))
        mop, wh = sc.get("mop_sink"), sc.get("water_heater")
        check(wh.wall == mop.wall and wh.lo < mop.hi and mop.lo < wh.hi, "%s: water heater over the mop sink" % shape)
        m = M.get(sc)
        for key, _to, jpt in m.data.get("joins", []):
            net = [n for n in m.nets if n.key == key][0]
            ends = [(net.pts[e[0]], net.pts[e[1]]) for e in net.edges if e[3] == "building drain"]
            near = [sum((x - y) ** 2 for x, y in zip(p, q)) ** 0.5 for p, q in ends if jpt in (p, q)]
            check(near and min(near) >= 14.0, "%s: room for the tee at the interceptor outlet %s" % (shape, near))
        r = RP.replan(as_model(sc))
        check(not r.removed and not r.changes, "replan %s: unchanged kitchen stays %s" % (shape, r.changes))
        check(not M.problems(M.get(r)), "replan %s: routes clean" % shape)
    s = as_model(L.plan(L.Config())[0])
    for i in s.insts:
        i.label = u"ODI - CK " + i.key
    check(not [c.label for c in E.circuits(s) if u"ODI - CK" in c.label], "circuits: no family names in the load names")


def test_sparse():
    """Check room on a room with little in it: no hood, one item, only your own things. Reads, plans, reports."""
    import traceback
    from commkitchen import elec as E
    from commkitchen import mep as M
    from commkitchen import replan as RP
    from commkitchen import report as RT
    base, _i = L.plan(L.Config())
    sets = [("only %s" % k, (lambda i, k=k: i.key == k)) for k in sorted(set(i.key for i in base.insts))]
    sets += [("no %s" % k, (lambda i, k=k: i.key != k)) for k in sorted(set(i.key for i in base.insts))]
    sets += [("empty", lambda i: False), ("no hood or cooking", lambda i: i.key != "hood" and i.eq.hood != "required")]
    for add in (True, False):
        for name, keep in sets:
            s = as_model(base)
            s.cfg = L.Config.from_dict(base.cfg.to_dict())
            s.cfg.add_missing = add
            s.insts = [i for i in s.insts if keep(i)]
            err = u""
            try:
                R.run(s)
                RT.calc_text(s.cfg, s)
                E.circuits(s)
                if any(i.solid for i in s.insts):
                    r = RP.replan(s)
                    R.run(r)
                    RT.calc_text(r.cfg, r)
                    M.get(r)
            except Exception:
                err = traceback.format_exc()[-700:]
            check(not err, "sparse room, %s, add=%s %s" % (name, add, err))


def test_rules():
    """The layout rules: prep opposite the cook line, the cleaning sinks together with the mop sink at the outer end and
    12" (or a splash guard) from food, hand sink near the way in or prep, hood in 2 ft steps, no hood, door on any side."""
    from commkitchen import choices as CH
    from commkitchen import mep as M
    check(L.Config().shape == "rect" and all(h % 24.0 == 0.0 for h in C.HOOD_SIZES), "rules: straight first, hoods in 2 ft steps")
    for kw in ({}, dict(hood_pos="right"), dict(hot=["fryer", "griddle24"]), dict(aisle=48.0), dict(door_leaves=2)):
        sc, info = L.plan(L.Config(**kw))
        t = "rules %s: " % kw
        h, p = sc.hood, sc.get("prep_table48")
        check(info["ok"] and p.wall == "front" and h.lo <= p.along <= h.hi, t + "prep opposite the cook line")
        tc, ds, ms = sc.get("three_comp"), sc.get("dump_sink"), sc.get("mop_sink")
        check(tc.wall == ds.wall and L.rect_dist(tc.body, ds.body) < 0.1 and L.rect_dist(tc.body, ms.body) <= 24.0 and
              L.rect_dist(ds.body, ms.body) > 24.0, t + "one cleaning group, mop sink at its outer end")
        wet, food = sc.of("three_comp", "dump_sink", "mop_sink"), [i for i in sc.solids() if L.dry(i.eq)]
        near = [(a.key, b.key) for a in wet for b in food if L.rect_dist(a.body, b.body) < 11.9 and not a.guards]
        check(not near, t + "12 in from food or a guard %s" % near)
        check(len(sc.of("dry_shelf")) == 1, t + "drying shelf")
        hs, d = sc.of("hand_sink"), sc.door
        dp = S.wall_point(d.wall, d.along, 0.0, sc.W, sc.D)
        check(len(hs) == 1 and (L.pt_rect_dist(dp, hs[0].body) <= C.ENTRY_REACH or
                                L.rect_dist(hs[0].body, p.body) <= C.ENTRY_REACH), t + "one hand sink by the way in or prep")
    sc, info = L.plan(L.Config(hood_on=False))
    check(info["ok"] and sc.hood is None and not sc.of("exh_fan", "mua_unit", "ansul", "pull_station", *C.HOT_KEYS) and
          not fails(R.run(sc)) and not M.problems(M.get(sc)), "rules: no Type I hood, nothing that belongs to one")
    check(sc.area_sf() < L.plan(L.Config())[0].area_sf(), "rules: no hood is smaller")
    for w in ("front", "left", "right"):
        sc, info = L.plan(L.Config(door_wall=w))
        check(info["ok"] and sc.door.wall == w and not fails(R.run(sc)), "rules: door on the %s" % w)
    sc, info = L.plan(L.Config(W=228.0, D=106.0))
    check(info["ok"] and any(i.guards for i in sc.of(*C.CLEAN_KEYS)) and not fails(R.run(sc)), "rules: too tight for 12 in, a guard")
    sc, info = L.plan(L.Config(sides=dict(left="part", right="part", front="part")))
    for w in ("left", "right", "front"):
        run = L.wall_runs(sc.cfg, sc.insts, w, sc.W, sc.D)
        off = [i.key for i in sc.solids() if i.wall == w and not any(a - 0.1 <= i.lo and i.hi <= b + 0.1 for a, b in run)]
        check(not off and sum(b - a for a, b in run) <= S.wall_len(w, sc.W, sc.D), "rules: wall behind all equipment on the %s %s" % (w, off))
    check(sc.door.opening, "rules: no door where the wall goes away")
    c = L.Config()
    CH.swap(c, "range36", "charbroil24")
    CH.swap(c, "ice", "shelving")
    check(c.hot == ["fryer", "fryer", "griddle36", "charbroil24"] and not CH.qty(c, "ice") and CH.qty(c, "shelving") == 1, "rules: swap kinds")
    info = L.plan(L.Config(W=300.0, D=160.0, door_wall="front", door_pos=200.0))[0]
    check(info.door.along == 200.0 and not info.failures, "rules: a door that is there stays there")


def test_grid():
    """The 2x4 lay-in grid: troffers, diffusers and grilles in its tiles, all of them in, troffers turned with the grid,
    border tiles 5" or wider where everything fits so, the same grid found again from the items, the ceiling check passing."""
    from commkitchen import mep as M
    for kw in ({}, dict(ceiling_grid="across"), dict(shape="ell-left"), dict(shape="ell-right", hood_pos="right"),
               dict(W=192.0, D=168.0), dict(mua_mode="ceiling"), dict(hood_on=False, hot=[])):
        sc, info = L.plan(L.Config(**kw))
        t = "grid %s: " % kw
        g = L.ceiling_grid(sc.cfg, sc.W, sc.D, sc.hood, sc.insts)
        items = [i for i in sc.insts if i.key in L.GRID_KEYS]
        check(g is not None and items and all(g.on(i.body) for i in items), t + "in the tiles")
        short = lambda s: sum([int(n.split(u" of ")[1].split()[0]) - int(n.split(u": ")[1].split()[0]) for n in s.notes
                               if n.startswith(u"Lights:") or n.startswith(u"Cooling:")])
        free, _i = L.plan(L.Config(**dict(kw, ceiling_grid="none")))       # the same kitchen without a grid
        check(short(sc) <= short(free), t + "as many fit as without a grid %s" %
              [n for n in sc.notes if n.startswith(u"Lights:") or n.startswith(u"Cooling:")])
        lt = sc.of("light")
        check(all((i.body[2] - i.body[0] > i.body[3] - i.body[1]) == g.long_u for i in lt), t + "troffers with the grid")
        wide = min(g.border()) >= 5.0 - 0.01
        if not wide:                                      # only when something would have no place in any wider one
            real = L.grid_choices
            L.grid_choices = lambda *a, **k: [x for x in real(*a, **k) if min(x.border()) >= 5.0 - 0.01]
            try:
                other = L.pack(sc.cfg, sc.W, sc.D)
            finally:
                L.grid_choices = real
            wide = short(other) > short(sc)
        check(wide, t + "border tiles %s" % (g.border(),))
        ch = [c for c in R.run(sc) if c.ref == "Ceiling"]
        check(ch and ch[0].ok, t + "ceiling check %s" % [c.text for c in ch])
    sc, _i = L.plan(L.Config(ceiling_grid="none"))
    check(L.ceiling_grid(sc.cfg, sc.W, sc.D) is None and len(sc.of("light")) >= 1, "grid none: lights placed freely")


def test_ell():
    """The L: the rectangle bent, equipment on both sides of both wings."""
    from commkitchen import arrange as A
    from commkitchen import choices as CH
    from commkitchen import mep as M
    from commkitchen import replan as RP
    for sh in ("ell-left", "ell-right"):
        for kw in ({}, dict(hood_pos="right"), dict(hood_on=False), dict(hot=["fryer", "griddle24"]),
                   dict(sides=dict((w, "part") for w in ("front", "left", "right", "end", "end2"))),
                   dict(sides=dict(end="open", end2="open"))):
            cfg = L.Config(shape=sh, **kw)
            sc, info = L.plan(cfg)
            W, D = sc.W, sc.D
            n = L.notch(sc.cfg, W, D)
            ws = L.walls(sc.cfg, W, D)
            t = "%s %s: " % (sh, kw)
            bad = fails(R.run(sc)) + M.problems(M.get(sc))
            check(info["ok"] and not sc.failures and not bad, t + "passes %s %s" % (sc.failures, bad[:3]))
            check(n is not None and abs(sc.area_sf() * 144 - (W * D - (n[2] - n[0]) * (n[3] - n[1]))) < 0.1 and
                  min(n[2] - n[0], n[3] - n[1]) >= C.ELL_LEG - 0.1 and sc.area_sf() < 230, t + "area %.0f sf" % sc.area_sf())
            check(not [i.key for i in sc.insts if (i.solid or i.eq.mount in (C.CEILING, C.INFLOOR)) and L.overlaps(i.body, n)],
                  t + "nothing in the store")
            check(not [i.key for i in sc.insts if "work" in i.zones and L.overlaps(i.zones["work"], n)], t + "aisles inside the wings")
            inner = [i for i in sc.solids() if i.wall in ("front", L.inner_side(sc.cfg))]
            check(len(inner) >= 2, t + "equipment on the inner sides too")
            out = S.wall_len("back", W, D) + S.wall_len(L.outer_side(sc.cfg), W, D)
            inn = sum(S.wall_len(w, W, D) for w in ws if w in ("front", L.inner_side(sc.cfg)))
            check(abs(out - inn - sum(L.wings(sc.cfg))) < 0.1, t + "the outer walls are longer by the corner")
            p = L.outline(sc.cfg, W, D)
            sh2 = sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(p, p[1:] + p[:1])) / 2.0
            check(len(p) == 6 and abs(sh2 - sc.area_sf() * 144) < 0.1, t + "outline")
            check(abs(sum(S.wall_len(w, W, D) for w in ws) - 2 * (W + D)) < 0.1 and
                  all(S.wall_xy(w, *(S.wall_point(w, 40.0, 7.0, W, D) + (W, D))) == (40.0, 7.0) for w in ws), t + "walls")
            r = RP.replan(as_model(sc))
            check(not r.changes, t + "read back unchanged %s" % r.changes)
            it = sc.get("ice")
            got = [A.move(cfg, sc, (it.key, it.wall, it.along), d) for d in (-1, 1)]
            check(all(q.ok and not L.plan(q.cfg)[0].failures or not q.ok and q.text for q in got), t + "items change places")
    c = L.Config(shape="ell-left", sides=dict(front="open", right="open"), W=360.0, D=200.0, wing_back=60.0, wing_side=90.0)
    check(L.notch(c, 360.0, 200.0)[1] == 60.0 and any("past the open edge" in x.text for x in R.run(L.plan(c)[0])),
          "narrow open wing is a warning")
    check(L.notch(L.Config(), 300.0, 200.0) is None and L.area(L.Config(), 300.0, 200.0) == 60000.0, "a rectangle has no notch")
    check(set(k[0] for k, _c in CH.layouts(L.Config(), True)) == set(["rect"]) and
          set(k[0] for k, _c in CH.layouts(c, True)) == set(["ell-left"]), "layouts offered for a room that is there")
    old = L.Config.from_dict({"shape": "L-left", "door_pos": "right"})
    check(old.shape == "rect" and old.side("front") == "counter" and old.side("right") == "open", "an earlier layout opens as a rectangle")


def test_arrange():
    """Moving things by hand: swap, round the end, nudge, other wall, kept together; never into a clearance problem."""
    import json
    import random
    from commkitchen import arrange as A
    from commkitchen import choices as CH
    floor = lambda s: sorted((i.key, i.wall, round(i.along, 2)) for i in s.insts if i.solid or i.key == "hood")
    on = lambda s, w: [i.key for i in sorted(s.insts, key=lambda i: i.lo) if i.wall == w and i.solid and
                       i.key not in C.HOT_KEYS and i.key != "baffle"]
    at = lambda i: (i.key, i.wall, i.along)
    cfg = L.Config()
    sc, _i = L.plan(cfg)
    c = A.capture(cfg, sc)
    c = L.Config.from_dict(json.loads(json.dumps(c.to_dict())))
    check(cfg.arrange is None and A.active(c) and floor(L.plan(c)[0]) == floor(sc), "arrange: held as planned")
    big = L.Config(W=300.0, D=150.0)
    sb = L.plan(big)[0]
    # swap there and back
    r = A.move(big, sb, at(sb.get("dump_sink")), 1)
    s1 = L.plan(r.cfg)[0]
    f0, f1 = on(sb, "front"), on(s1, "front")
    k = f0.index("dump_sink")
    check(r.ok and (s1.W, s1.D) == (sb.W, sb.D) and f1 == f0[:k] + [f0[k + 1], "dump_sink"] + f0[k + 2:],
          "arrange: swap %s -> %s" % (f0, f1))
    r = A.move(r.cfg, s1, r.sel, -1)
    check(on(L.plan(r.cfg)[0], "front") == f0, "arrange: swap back")
    # round the end: the last goes first, the others keep their order
    r = A.move(big, sb, at(sb.get("mop_sink")), 1)
    f1 = on(L.plan(r.cfg)[0], "front")
    check(r.ok and f1 == ["mop_sink"] + f0[:-1], "arrange: round the end %s" % f1)
    # 1 inch, pushing
    r = A.nudge(big, sb, at(sb.get("reachin_ref1")), 1)
    s1 = L.plan(r.cfg)[0]
    mv = dict((i.key, i.along - sb.get(i.key).along) for i in s1.insts if i.wall == "back" and i.solid and i.key != "fryer")
    check(r.ok and mv["reachin_ref1"] == 1 and mv["reachin_frz1"] == 1 and mv["ice"] == 1 and mv["ventless"] == 0,
          "arrange: nudge pushes %s %s" % (r.text, mv))
    r = A.nudge(cfg, sc, at(sc.get("reachin_frz1")), 1)
    check(not r.ok and "door" in r.text and r.grow, "arrange: nudge into the door refused, %s" % r.text)
    r = A.nudge(cfg, sc, at(sc.get("mop_sink")), 1)
    check(not r.ok and r.cfg is None and "corner" in r.text, "arrange: no nudge through the corner, %s" % r.text)
    r = A.move(cfg, sc, at(sc.get("ice")), 1)
    s1 = L.plan(r.cfg)[0]
    check(r.ok and "splash guard" in r.text and any(i.guards for i in s1.of(*C.CLEAN_KEYS)) and not fails(R.r_splash(s1)),
          "arrange: closer than 12 in gets a guard")
    # cook line
    r = A.move(big, sb, at(sb.get("range36")), -1)
    s1 = L.plan(r.cfg)[0]
    check(r.ok and r.cfg.hot == ["fryer", "fryer", "range36", "griddle36"] and len(s1.of("baffle")) == 1 and not s1.failures,
          "arrange: cook line %s %s" % (r.cfg.hot, r.text))
    CH.set_hot(r.cfg, "fryer", 3)
    check(r.cfg.hot == ["fryer"] * 3 + ["range36", "griddle36"], "arrange: own cook line order kept %s" % r.cfg.hot)
    s1 = L.plan(r.cfg)[0]
    check(not [x for x in A.State(r.cfg).problems()] or s1.failures, "arrange: longer hood moves things or is reported")
    r = A.move(big, sb, at(sb.hood), 1)
    s1 = L.plan(r.cfg)[0]
    h, hot = s1.hood, [i for i in s1.insts if i.key in C.HOT_KEYS]
    check(r.ok and h.lo > 1 and min(i.lo for i in hot) - h.lo >= 5.9 and h.hi - max(i.hi for i in hot) >= 5.9,
          "arrange: the cook line moves with its hood")
    # kept together
    r = A.tie(cfg, sc, at(sc.get("reachin_ref1")), 1)
    gap0 = sc.get("reachin_frz1").along - sc.get("reachin_ref1").along
    cc, sel, s1 = r.cfg, r.sel, sc
    for d in (-1, -1, 1, 1, 1, 1):
        r = A.move(cc, s1, sel, d)
        if r.ok:
            cc, sel = r.cfg, r.sel
            s1 = L.plan(cc)[0]
            check(abs(s1.get("reachin_frz1").along - s1.get("reachin_ref1").along - gap0) < 0.01, "arrange: kept together")
    check(len(A.neighbours(cc, s1, sel)[2]) == 2, "arrange: names of what is kept together")
    r = A.untie(cc, s1, sel)
    check(r.ok and not A.neighbours(r.cfg, s1, r.sel)[2], "arrange: separated")
    # another wall: no room here, the larger room offered works
    r = A.to_wall(cfg, sc, at(sc.get("prep_table48")), "back")
    check(not r.ok and r.grow, "arrange: other wall needs a larger room")
    s1 = L.plan(r.grow[1])[0]
    check(not s1.failures and s1.get("prep_table48").wall == "back" and s1.W * s1.D > sc.W * sc.D, "arrange: " + r.grow[0])
    # settings changed afterwards
    two = L.Config(line=[(k, 2 if k == "hand_sink" else n, w) for k, n, w in cfg.line])
    s2 = L.plan(two)[0]
    r = A.move(two, s2, at(s2.get("ice")), -1)
    c = L.Config.from_dict(r.cfg.to_dict())
    CH.set_qty(c, "dump_sink", 0)
    check(not L.plan(c)[0].of("dump_sink"), "arrange: removed item is gone")
    c = A.drop(r.cfg, at(s2.of("hand_sink")[0]))
    CH.set_qty(c, "hand_sink", 1)
    s1 = L.plan(c)[0]
    check([i.label for i in s1.of("hand_sink")] == [s2.of("hand_sink")[1].label], "arrange: the picked one is removed")
    c = L.Config.from_dict(r.cfg.to_dict())
    c.hood_pos = "right"
    c2 = L.Config(hood_pos="right", line=two.line)
    check(not A.active(c) and floor(L.plan(c)[0]) == floor(L.plan(c2)[0]), "arrange: another layout is automatic")
    c = L.Config.from_dict(r.cfg.to_dict())
    c.W, c.D = 200.0, 100.0
    check(bool(L.plan(c)[0].failures), "arrange: too small a room is reported")
    # many random moves in every layout: what was clear stays clear, nothing is lost
    rnd = random.Random(5)
    for kw in ({}, dict(shape="L-left", sides=dict(L.SHAPE_SIDES["L-left"])), dict(W=264.0, D=144.0),
               dict(shape="L-right", sides=dict(L.SHAPE_SIDES["L-right"])), dict(shape="galley", sides=dict(L.SHAPE_SIDES["galley"])),
               dict(W=300.0, D=200.0), dict(shape="ell-left"), dict(shape="ell-right", hood_on=False)):
        cc = L.Config(**kw)
        s1 = s0 = L.plan(cc)[0]
        keys = sorted(i.key for i in s0.insts if (i.solid and i.key != "baffle") or i.key == "hood")
        n = 0
        for _x in range(40):
            it = rnd.choice([i for i in s1.insts if A.movable(i.key) and i.key != "baffle"])
            q = rnd.random()
            d = rnd.choice((-1, 1))
            if q < 0.5:
                r = A.move(cc, s1, at(it), d, False)
            elif q < 0.75:
                r = A.nudge(cc, s1, at(it), d, False)
            elif q < 0.85:
                r = A.tie(cc, s1, at(it), d)
            elif q < 0.9:
                r = A.untie(cc, s1, at(it))
            else:
                r = A.to_wall(cc, s1, at(it), rnd.choice(L.wall_names(cc)), False)
            if not r.ok:
                continue
            n += 1
            cc = r.cfg
            s1 = L.plan(cc)[0]
            now = sorted(i.key for i in s1.insts if (i.solid and i.key != "baffle") or i.key == "hood")
            got = min([abs(i.along - r.sel[2]) for i in s1.insts if i.key == r.sel[0] and i.wall == r.sel[1]] or [99])
            bad = [x.text for x in R.r_fit(s1) + R.r_aisles(s1) if x.severity == "fail"]
            lost = [k for k in now if k != "hand_sink"] != [k for k in keys if k != "hand_sink"] or \
                now.count("hand_sink") < keys.count("hand_sink")     # a hand sink may be added (out of reach)
            if s1.failures or lost or got > 0.1 or bad:
                check(False, "arrange: random moves %s: %s %s %s" % (kw, r.text, s1.failures, bad))
                break
        check(n > 8 and not s1.failures, "arrange: %d random moves in %s" % (n, kw))


if __name__ == "__main__":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    test_format()
    test_calcs()
    sc = test_default()
    fx = test_fixed()
    test_rules_negative()
    test_layout_standard()
    test_smallest()
    test_fitting_directions()
    test_wet_round_a_corner()
    var = test_variants()
    test_mep()
    test_mepcheck()
    test_assembly()
    test_hood_and_shapes()
    test_circuits()
    test_choices()
    test_arrange()
    test_rules()
    test_ell()
    test_grid()
    test_drainage()
    test_duct_notes()
    test_fitting_room()
    test_door_positions()
    test_update_keeps_routes()
    test_replan()
    test_replan_shapes()
    test_sparse()
    test_famspecs()
    test_files()
    test_window()
    test_long_galley()
    test_rolled_wye()
    test_exhaust_units()
    test_arranged_hand_sink()
    test_column_taps()
    test_step_hints()
    test_labels()
    test_caption()
    if "--png" in sys.argv:
        render("default", sc, R.run(sc))
        render("fixed_16x14", fx, R.run(fx))
        for name, s, ch in var:
            render(name, s, ch)
    check(not INT_FORMATS, "whole numbers shown with a precision (IronPython refuses them) %s" % sorted(INT_FORMATS))
    print("\n%d failure(s)" % len(FAILS))
    sys.exit(1 if FAILS else 0)
