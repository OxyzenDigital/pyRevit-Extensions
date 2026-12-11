# -*- coding: utf-8 -*-
"""CPython verification suite for the coffee station engine (lib/coffeestation).

Run:  python dev_tools/verify_coffeestation.py
"""

import io
import itertools
import os
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from coffeestation import catalog as C  # noqa: E402
from coffeestation import layout as L  # noqa: E402
from coffeestation import rules as R  # noqa: E402

FAILS = []
EPS = 0.02


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
        print("FAIL  " + msg)
    else:
        print("ok    " + msg)


def fails(st):
    return [c for c in R.check(st) if not c.ok and c.severity == "fail"]


def geometry(st, tag):
    """What must hold for any station, whatever the options."""
    cfg = st.cfg
    bad = []
    on_top = sorted([i for i in st.items if i.eq.mount == C.COUNTER], key=lambda i: i.x)
    for i in on_top:
        if i.x0 < -EPS or i.x1 > st.L + EPS:
            bad.append("%s off the end of the counter" % i.key)
    for a, b in zip(on_top, on_top[1:]):
        if a.x1 > b.x0 + EPS:
            bad.append("%s overlaps %s" % (a.key, b.key))
    cabs = sorted(st.cabs, key=lambda c: c.x0)
    if cabs:
        if abs(cabs[0].x0) > EPS or abs(cabs[-1].x1 - st.L) > EPS:
            bad.append("cabinets do not run the length of the counter")
        for a, b in zip(cabs, cabs[1:]):
            if abs(a.x1 - b.x0) > EPS:
                bad.append("gap or overlap between cabinets at %.2f" % a.x1)
    for n in st.nets:
        for p, q, dia in n.edges:
            if p == q:
                bad.append("zero-length pipe in %s" % n.label)
            if sum(1 for k in range(3) if abs(p[k] - q[k]) > EPS) > 1 and n.system == "cw":
                bad.append("water pipe off axis in %s" % n.label)
            if n.system == "indirect" and abs(p[2] - q[2]) > EPS and (abs(p[0] - q[0]) > EPS or abs(p[1] - q[1]) > EPS):
                run = ((p[0] - q[0]) ** 2 + (p[1] - q[1]) ** 2) ** 0.5
                if abs(p[2] - q[2]) / run < C.DRAIN_SLOPE / 12.0 - 1e-3:
                    bad.append("drain flatter than 1/4 in per ft in %s" % n.label)
    drains = st.drains()
    sinks = st.of("floor_sink")
    if drains and not sinks:
        bad.append("drains with no floor sink")
    if sinks and len(drains) > C.FS_LINES * len(sinks):
        bad.append("more than %d lines to a floor sink" % C.FS_LINES)
    powered = [i for i in on_top if i.eq.kw > 0]
    if len(st.of("recept")) != len(powered):
        bad.append("%d outlets for %d powered machines" % (len(st.of("recept")), len(powered)))
    check(not bad, "%s: geometry holds%s" % (tag, "" if not bad else " -- " + "; ".join(sorted(set(bad))[:4])))


# ---------------------------------------------------------------------------------------------------------------------
# The default station
# ---------------------------------------------------------------------------------------------------------------------
st = L.plan(L.Config())
geometry(st, "default")
check(not fails(st), "default: every check passes" + "".join(" -- " + c.text for c in fails(st)[:2]))
check(st.cfg.counter_h <= C.ADA_COUNTER_MAX, "default: top no higher than the 34 in reach obstruction limit")
check(len(st.of("floor_sink")) == 1 and st.fs_mode == "under", "default: one floor sink, under the counter in an open bay")
check(len(st.of("filter")) == 1, "default: one water filter")
cs = R.circuits(st)
check(len(cs) == len(st.of("recept")) + 1, "default: a circuit per powered machine plus the lights")
check(len(set(c.number for c in cs)) == len(cs), "default: circuit numbers are unique")
ld = R.load(st, cs)
check(abs(ld["connected"] - sum(c.va for c in cs)) < 1e-6 and ld["connected"] > 0, "default: connected load adds up")
fc = R.light_fc(st)
check(fc is not None and fc >= C.LIGHT_FC_MIN, "default: at least 20 fc on the counter (%.0f)" % (fc or 0))
check(R.report(st) and R.schedule(st), "default: report and schedule are produced")

# ---------------------------------------------------------------------------------------------------------------------
# Every combination of the main choices plans without a geometry fault
# ---------------------------------------------------------------------------------------------------------------------
n = 0
for flow, ck, bk, fsm, backing, cups in itertools.product(
        [k for k, _ in C.FLOWS], [k for k, _ in C.COFFEE_KINDS], [k for k, _ in C.BEV_KINDS],
        [k for k, _ in C.FLOOR_SINKS], [k for k, _ in C.BACKINGS], [k for k, _ in C.CUP_KINDS]):
    for counts in ((1, 0, 0, 0), (2, 1, 1, 1), (4, 2, 3, 2)):
        cfg = L.Config(flow=flow, coffee_kind=ck, bev_kind=bk, floor_sink=fsm, backing=backing, cups=cups,
                       n_coffee=counts[0], n_capp=counts[1], n_bev=counts[2], n_microwave=counts[3],
                       counter_d=36.0 if bk in ("fountain", "frozen") else 30.0)
        s = L.plan(cfg)
        tag = "%s/%s/%s/%s/%s/%s/%s" % (flow, ck, bk, fsm, backing, cups, counts)
        bad0 = len(FAILS)
        # quiet unless it fails
        out, sys.stdout = sys.stdout, io.StringIO()
        try:
            geometry(s, tag)
            R.check(s), R.report(s), R.schedule(s), R.circuits(s)
        finally:
            sys.stdout = out
        if len(FAILS) > bad0:
            print("FAIL  " + FAILS[-1])
        n += 1
print("ok    %d option combinations planned and checked" % n)

# ---------------------------------------------------------------------------------------------------------------------
# The rules catch what they should
# ---------------------------------------------------------------------------------------------------------------------
check(any("403.5.1" in c.ref for c in fails(L.plan(L.Config(aisle=30.0)))), "a 30 in aisle fails ADA 403.5.1")
check(fails(L.plan(L.Config(counter_h=38.0))), "a 38 in top fails the reach check")
check(fails(L.plan(L.Config(bev_kind="fountain", counter_d=24.0))), "a fountain on a 24 in top fails")
check(fails(L.plan(L.Config(n_coffee=4, n_bev=3, max_len=96.0))), "a station longer than the wall fails")
half = L.plan(L.Config(backing="half"))
check(abs(half.cfg.wall_h - C.HALF_WALL_H) < EPS, "a half wall is finished to 5 ft")
big = L.plan(L.Config(n_coffee=4, n_capp=2, n_bev=3, hot_water=True))
check(len(big.of("floor_sink")) >= 2, "more than six drain lines gets a second floor sink")
none = L.plan(L.Config(n_coffee=0, n_capp=0, n_bev=0, n_microwave=1, creamer=False))
check(not none.of("floor_sink") and not none.of("filter"), "no wet machines: no floor sink, no filter")

# ---------------------------------------------------------------------------------------------------------------------
# Arranging by hand, the whole catalog, and the families the builder asks for
# ---------------------------------------------------------------------------------------------------------------------
from coffeestation import arrange as AR  # noqa: E402
from coffeestation import famspecs as F  # noqa: E402

cfg = L.Config()
base = L.order_of(cfg)
r = AR.add(cfg, "frozen")
check(r.ok and L.order_of(r.cfg).count("frozen") == 1 and cfg.order is None, "add puts one in and leaves its input alone")
check(L.order_of(r.cfg)[r.sel] == "frozen" and L.order_of(r.cfg)[r.sel - 1] == "iced", "a slushy goes in after the cold drinks")
m = AR.move(r.cfg, r.sel, -1)
check(m.ok and L.order_of(m.cfg)[m.sel] == "frozen" and m.sel == r.sel - 1, "move left changes places with the neighbour")
rl = AR.move(r.cfg.copy(flow="rl"), r.sel, -1)
check(rl.sel == r.sel + 1, "flow right to left: left on the drawing is later in the order")
sm = L.plan(m.cfg)
it = [i for i in sm.items if i.slot == m.sel][0]
check(it.key == "frozen", "the placed item carries its slot")
check(not AR.move(cfg, 0, -1).ok, "the first item cannot move left")
check(L.order_of(AR.remove(r.cfg, r.sel).cfg) == base, "remove takes it out again")
check(L.order_of(AR.swap(cfg, 1, "brewer").cfg)[1] == "brewer", "swap puts another kind in the same place")
check(L.order_of(AR.auto(m.cfg).cfg) == L.order_of(r.cfg), "arrange for me restores the usual order")
many = cfg
for _n in range(C.MAX_OF_A_KIND + 2):
    many = AR.add(many, "capp").cfg
check(AR.count(many, "capp") == C.MAX_OF_A_KIND, "no more than %d of a kind" % C.MAX_OF_A_KIND)
sp = L.plan(AR.add(cfg, "space").cfg)
check([i for i in sp.items if i.key == "space"] and all(i.eq.family for i in sp.items if i.key != "space"),
      "a clear stretch is an item with no family")
check(not L.plan(L.Config(order=[])).counter, "an empty counter plans")

every = [k for _t, ks in C.GROUPS for k in ks]
check(sorted(every) == sorted(k for k, e in C.EQUIP.items() if e.mount in C.ON_TOP), "every counter item is in a group")
big = L.plan(L.Config(order=every, counter_d=42.0))
geometry(big, "whole catalog")
specs = F.specs_for(big)
want = set(i.eq.family for i in big.items if i.eq.family)
want |= set(F.cabinet_name(c.kind, c.w, big.cfg.cab_mat, big.cfg.cab_d, big.cfg.cab_h) for c in big.cabs)
check(not (want - set(specs)), "a family spec for everything placed" + "".join(" -- " + n for n in sorted(want - set(specs))[:3]))
for sp_ in specs.values():
    for c in sp_.connectors:
        if not 0 <= c[2] < len(sp_.prims):
            check(False, "%s: connector on a solid that is not there" % sp_.name)

# ---------------------------------------------------------------------------------------------------------------------
# Your own (downloaded) family in place of a generated one
# ---------------------------------------------------------------------------------------------------------------------
from coffeestation import own as OWN  # noqa: E402

o = OWN.entry("C:/dl/Maker 774.rfa", [0.0, -33.0, 0.5, 26.0, 0.0, 42.0], conns=2)      # origin at the left rear corner
check(o["name"] == "Maker 774" and OWN.size(o) == (26.0, 33.0, 41.5), "a family is measured by its box")
check(OWN.offset(o) == (-13.0, 0.0, -0.5), "its origin is shifted so the box stands centred, back to the wall, on the top")
t = OWN.turn(o)
check(OWN.size(t) == (33.0, 26.0, 41.5) and OWN.offset(t) == (-16.5, 26.0, -0.5), "a quarter turn swaps width and depth")
t4 = OWN.turn(OWN.turn(OWN.turn(t)))
check(OWN.size(t4) == OWN.size(o) and OWN.offset(t4) == OWN.offset(o), "four quarter turns come back")
mine = L.plan(L.Config(order=["btc", "frozen", "frozen", "condiment"], counter_d=42.0, own={"frozen": o}))
fz = mine.of("frozen")
check(all((i.w, i.d, i.h) == (26.0, 33.0, 41.5) for i in fz), "the counter is laid out to the family's size")
geometry(mine, "own family")
check(C.EQUIP["frozen"].family not in F.specs_for(mine, skip=("frozen",)), "no generated family for a mapped kind")
check(L.plan(L.Config(own={"cup_tubes": o})).of("cup_tubes")[0].w == C.EQUIP["cup_tubes"].w, "only counter machines can be mapped")
check(L.Config(own={"frozen": o}).copy().own == {"frozen": o}, "a copy keeps the mapping")

# ---------------------------------------------------------------------------------------------------------------------
# Families prepared with Prepare Family (the standards shared with the kitchen)
# ---------------------------------------------------------------------------------------------------------------------
from coffeestation import prepare as PR  # noqa: E402

std = {"cs.frozen": {"family": "Maker 774", "type": "A", "file": "Maker 774.rfa", "w": 26.0, "d": 33.0, "h": 41.5, "turn": 90},
       "cs.cab_doors": {"family": "Vendor Base", "type": "B", "file": "Vendor Base.rfa", "w": 30.0, "d": 24.0, "h": 34.5,
                        "turn": 0, "controls": ["ODI Width"]},
       "ice": {"family": "Kitchen Ice", "type": "C", "file": "k.rfa", "w": 30.0, "d": 30.0, "h": 80.0, "turn": 0}}
keys = [k for k, _l in PR.items()]
check(all(PR.is_key(k) for k in keys) and "cs.btc" in keys and "cs.cab_doors" in keys and "cs.cup_tubes" not in keys,
      "Prepare Family lists the counter machines and the cabinets, under their own prefix")
check(sorted(PR.records(std)) == ["cab_doors", "frozen"], "a kitchen record of the same name is not the coffee station's")
oe = PR.own_entries(std, "X")
check(list(oe) == ["frozen"] and OWN.size(oe["frozen"]) == (26.0, 33.0, 41.5) and oe["frozen"]["rec"]["turn"] == 90,
      "a prepared machine is laid out to its recorded size")
check(list(PR.cabinets(std)) == ["doors"], "a prepared cabinet stands for its kind")

# ---------------------------------------------------------------------------------------------------------------------
# Source hygiene: IronPython 2.7 reads these files, keep them ASCII
# ---------------------------------------------------------------------------------------------------------------------
pkg = os.path.join(LIB_DIR, "coffeestation")
for name in sorted(os.listdir(pkg)):
    if name.endswith(".py"):
        data = io.open(os.path.join(pkg, name), "rb").read()
        check(all(b < 128 for b in bytearray(data)), "%s is ASCII" % name)

print("")
print("%d failure(s)" % len(FAILS))
sys.exit(1 if FAILS else 0)
