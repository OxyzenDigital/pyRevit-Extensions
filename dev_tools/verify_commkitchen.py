# -*- coding: utf-8 -*-
"""CPython verification suite for the Commercial Kitchen engine (lib/commkitchen).

Run:  python dev_tools/verify_commkitchen.py [--png]
--png also renders the test layouts to dev_tools/out/kitchen/*.png (needs Pillow).
"""

import ast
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
    for hot, want in ((["fryer", "fryer", "griddle36", "range36"], 120.0), (["fryer", "fryer", "griddle36"], 84.0),
                      (["griddle24"], 48.0)):
        cfg = L.Config(hot=hot)
        check(L.hood_len(cfg) == want, "hood: %s -> %g in (want %g)" % ("+".join(hot), L.hood_len(cfg), want))
    for shape in ("rect", "L-left", "L-right", "galley"):
        for gas in ("ceiling", "floor"):
            cfg = L.Config(shape=shape, sides=dict(L.SHAPE_SIDES[shape]), gas_route=gas)
            sc, info = L.plan(cfg)
            bad = [c.text for c in R.run(sc) if c.severity == "fail"] + M.problems(M.get(sc))
            check(info["ok"] and not bad, "shape %s, gas %s: %s" % (shape, gas, bad[:3]))
            off = [i.key for i in sc.insts if i.eq.mount == C.WALL and cfg.side(i.wall) != "wall"]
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


def test_replan():
    """Update: nothing changes when nothing moved; the hood and the devices follow what did."""
    from commkitchen import mep as M
    from commkitchen import replan as RP
    base, _i = L.plan(L.Config(W=264.0, D=144.0))
    r = RP.replan(as_model(base))
    check(not r.removed and not [i for i in r.insts if i.elem_id is None], "replan: unchanged kitchen stays %s" % r.changes)
    check(not M.problems(M.get(r)), "replan: unchanged kitchen routes clean")
    s = as_model(base)
    s.insts = [i for i in s.insts if i.key != "range36"]
    r = RP.replan(s)
    check(r.hood.w == 84.0 and r.hood.elem_id is not None, "replan: range deleted -> 7 ft hood, same element")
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
    var = test_variants()
    test_mep()
    test_mepcheck()
    test_assembly()
    test_hood_and_shapes()
    test_circuits()
    test_choices()
    test_replan()
    test_replan_shapes()
    test_sparse()
    test_famspecs()
    test_files()
    if "--png" in sys.argv:
        render("default", sc, R.run(sc))
        render("fixed_16x14", fx, R.run(fx))
        for name, s, ch in var:
            render(name, s, ch)
    print("\n%d failure(s)" % len(FAILS))
    sys.exit(1 if FAILS else 0)
