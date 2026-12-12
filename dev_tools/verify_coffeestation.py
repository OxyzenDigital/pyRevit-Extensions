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
# L-shaped stations: the return inside or outside, at the start or the end
# ---------------------------------------------------------------------------------------------------------------------
def rect_of(st):
    """(x0, y0, x1, y1) of a run's counter in the main run's frame."""
    a = st.leg.pt(0.0, 0.0) if st.leg is not None else (0.0, 0.0)
    b = st.leg.pt(st.L, st.D) if st.leg is not None else (st.L, st.D)
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1]))


def run_ok(g):
    """One run of an L: its cabinets fill it, and nothing stands in the corner or outside it."""
    bad = []
    x = 0.0
    for c in g.cabs:
        if abs(c.x0 - x) > EPS:
            bad.append("cabinets leave a gap at {0:g}".format(x))
        x = c.x1
    if abs(x - g.L) > EPS:
        bad.append("cabinets end at {0:g} of {1:g}".format(x, g.L))
    c0, c1 = g.corner
    for i in g.counter:
        if i.x0 < c0 + L.END - EPS or i.x1 > g.L - c1 - L.END + EPS:
            bad.append("{0} in the corner or off the end".format(i.key))
    row = g.row
    for p, q in zip(row, row[1:]):
        if min(p.s1, q.s1) - max(p.s0, q.s0) > EPS:
            bad.append("{0} and {1} share counter".format(p.key, q.key))
    for fs in g.of("floor_sink"):
        if fs.x0 < c0 - EPS or fs.x1 > g.L - c1 + EPS:
            bad.append("floor sink under the corner")
    for n in g.drains():
        if n.air_gap < max(2.0 * n.dia, C.AIR_GAP_MIN) - EPS:
            bad.append("air gap")
    return bad


n_l, bad_l = 0, []
for ell, at, flow, depth, rl in itertools.product(("in", "out"), ("start", "end"), ("lr", "rl"), (30.0, 36.0),
                                                  (48.0, 72.0, 96.0, 144.0)):
    cfg = L.Config(ell=ell, ell_at=at, flow=flow, counter_d=depth, ell_len=rl, backing="new")
    tag = "{0} {1} {2} D{3:g} R{4:g}".format(ell, at, flow, depth, rl)
    st = L.plan(cfg)
    r = st.ret
    n_l += 1
    bad = run_ok(st) + run_ok(r)
    m, t = rect_of(st), rect_of(r)
    if min(m[2], t[2]) - max(m[0], t[0]) > EPS and min(m[3], t[3]) - max(m[1], t[1]) > EPS:
        bad.append("the two tops overlap")
    right = at == "end"
    if ell == "in":                        # the return comes out from the main run's front, flush with its end
        want = (st.L - depth if right else 0.0, depth, st.L if right else depth, depth + r.L)
    else:                                  # it goes back from the main run's front, beyond its end
        want = (st.L if right else -depth, depth - r.L, st.L + depth if right else 0.0, depth)
    if max(abs(p - q) for p, q in zip(t, want)) > EPS:
        bad.append("the return is at {0}, not {1}".format(t, want))
    if sorted(L.order_of(cfg) + L.order_of(cfg, 1)) != sorted(L.default_order(cfg)):
        bad.append("items lost or made up")
    if (st.corner != (0.0, 0.0)) != (ell == "in") or (r.corner != (0.0, 0.0)) != (ell == "out"):
        bad.append("the corner belongs to the wrong run")
    corner = [c for g in st.legs for c in g.cabs if c.kind == "corner"]
    if len(corner) != 1 or abs(corner[0].w - depth) > EPS:
        bad.append("no corner cabinet")
    if abs(R.return_length(st) - max(rl, L.RET_MIN + (depth if ell == "in" else 0.0))) > 6.0:
        bad.append("return {0:g} long for {1:g}".format(R.return_length(st), rl))
    names = [i.name for g in st.legs for i in g.machines]
    if len(names) != len(set(names)):
        bad.append("two machines with one name")
    if len(R.circuits(st)) != sum(len(g.of("recept")) for g in st.legs) + 1:
        bad.append("circuits")
    f = [c.text for c in fails(st)]
    if f:
        bad.append("checks fail: " + f[0][:80])
    if bad:
        bad_l.append(tag + ": " + "; ".join(bad[:3]))
check(not bad_l, "{0} L-shaped stations: both turns, both ends, both flows: geometry, corner, order, checks{1}".format(
    n_l, "" if not bad_l else " | " + " | ".join(bad_l[:4])))

st = L.plan(L.Config(ell="in", ell_at="end"))
check(st.ret.leg.pt(0.0, 0.0) == (st.L, st.D) and st.ret.leg.pt(10.0, 0.0) == (st.L, st.D + 10.0)
      and st.ret.leg.pt(0.0, 10.0) == (st.L - 10.0, st.D), "inside at the end: the return runs toward the customer, "
                                                            "facing back along the main run")
st = L.plan(L.Config(ell="out", ell_at="start"))
check(st.ret.leg.pt(st.ret.L, 0.0) == (0.0, st.D) and st.ret.leg.pt(st.ret.L, 10.0) == (-10.0, st.D),
      "outside at the start: the return goes back round the end of the wall, facing away from the main run")
st = L.plan(L.Config(ell="in"))
check(all(R.corner_gap(g, s)[0] >= L.CORNER_KEEP - EPS for g, s in ((st, "right"), (st.ret, "left"))),
      "inside corner: machines 12 in away on both runs")
dr = L.plan(L.Config(ell="in", order=["btc", "condiment", "lid_rack"], ret_order=["microwave"]))
check(dr.beside is not None and dr.beside.kind == "doors" and dr.cabs[-1].kind == "corner",
      "a door cabinet, not drawers, beside the blind corner: the way into it")
check(st.zones[0].x1 <= st.L - st.D + EPS and st.ret.wall == (-st.D, st.ret.L) and st.wall == (0.0, st.L),
      "inside corner: the aisle stops at the return, whose wall finish goes on to the corner")
st = L.plan(L.Config(ell="out"))
check(st.ret.wall == (st.D, st.ret.L) and st.ret.cabs[0].kind == "corner" and st.ret.cabs[0].deep and
      st.ret.front == (0.0, st.ret.L), "outside corner: no wall behind the corner square, a full-depth cabinet under it")
heavy = L.Config(ell="in", ell_len=60.0, ret_order=["btc", "btc", "fountain", "frozen"])
st = L.plan(heavy)
c = [c for c in R.check(st) if c.severity == "fail" and c.group == u"Corner"]
check(len(c) == 1 and st.ret.L > st.ret.want and "lengthen" in c[0].text, "a return too short for what is on it fails, "
                                                                           "and says to lengthen it")
tight = L.plan(L.Config(ell="in", aisle=48.0))
check(any(c.ref == C.REFS["turn"] and c.severity == "warn" for c in R.check(tight)),
      "inside corner with under 60 in clear: no room to turn a wheelchair")
check(not [c for c in R.check(L.plan(L.Config())) if c.group == u"Corner" or c.text.startswith(u"Return")],
      "a straight run has no corner checks")

# arranging round the corner
for at, flow in itertools.product(("start", "end"), ("lr", "rl")):
    cfg = L.Config(ell="in", ell_at=at, flow=flow, ell_len=120.0, order=["cup_tubes", "btc", "iced"],
                   ret_order=["condiment", "lid_rack"])
    st = L.plan(cfg)
    left, rightleg = st.phys
    it = max(left.row, key=lambda i: i.x)              # the last on the left run goes right, round the corner
    r1 = AR.move(cfg, it.sel, 1)
    st1 = L.plan(r1.cfg)
    got = [i for g in st1.legs for i in g.items if i.sel is not None and i.sel == r1.sel]
    ok = (r1.ok and len(got) == 1 and got[0].key == it.key and got[0].leg != it.leg and
          got[0] is min(st1.phys[1].row, key=lambda i: i.x))
    r2 = AR.move(r1.cfg, r1.sel, -1)
    ok = ok and r2.ok and L.legs_order(r2.cfg) == L.legs_order(cfg) and r2.sel == it.sel
    far = min(left.row, key=lambda i: i.x)
    ok = ok and not AR.move(cfg, far.sel, -1).ok
    check(ok, "L at the {0}, flow {1}: an item goes round the corner and back, and stops at the far end".format(at, flow))
cfg = L.Config(ell="out", ell_len=96.0)
r = AR.add(cfg, "frozen", after=(1, 0))
check(r.sel == (1, 1) and L.order_of(r.cfg, 1)[1] == "frozen" and AR.count(r.cfg, "frozen") == 1,
      "an item is added on the return, after the one selected there")
r = AR.remove(r.cfg, r.sel)
check(L.legs_order(r.cfg) == L.legs_order(cfg), "and taken out again")
r = AR.swap(cfg, (1, 0), "napkin")
check(r.ok and L.order_of(r.cfg, 1)[0] == "napkin", "another kind in the same place on the return")
r = AR.move(cfg, L.plan(cfg).ret.row[0].sel, -1)
straight = r.cfg.copy(ell=None)
check(sorted(L.order_of(straight)) == sorted(L.default_order(cfg)) and L.order_of(straight, 1) == [] and
      L.plan(straight).ret is None, "turning the L off brings what was on the return back to the one run")
r = AR.auto(r.cfg)
check(r.ok and r.cfg.ret_order is None and L.legs_order(r.cfg) == L.legs_order(cfg), "Arrange for me shares the items "
                                                                                      "out over both runs again")
specs = F.specs_for(L.plan(L.Config(ell="out")))
check(any("Corner Cabinet" in n for n in specs) and len([n for n in specs if "Countertop" in n]) == 1,
      "family specs cover the return and its corner cabinet")

# ---------------------------------------------------------------------------------------------------------------------
# The floor sink where the user puts it
# ---------------------------------------------------------------------------------------------------------------------
def anchored(frm, along, back, **kw):
    return L.plan(L.Config(fs_anchor={"from": frm, "along": along, "back": back}, **kw))


base = L.plan(L.Config())
check(L.plan(L.Config(fs_anchor={"from": "auto", "along": 20.0, "back": 20.0})).fs.x == base.fs.x and
      base.fs_at is None, "floor sink: 'where the tool puts it' is the automatic place")
bad_fs = []
for frm, along, back in itertools.product(("start", "end"), (24.0, 60.0, 111.0, 150.0), (8.0, 14.0, 20.0, 40.0, 60.0)):
    st = anchored(frm, along, back)
    fs = st.fs
    x = along if frm == "start" else st.L - along
    tag = "{0} {1:g} {2:g}".format(frm, along, back)
    if abs(fs.x - x) > EPS or abs(fs.y + fs.d / 2.0 - back) > EPS:
        bad_fs.append(tag + ": not where it was put")
    under = back + 6.0 <= st.cfg.counter_d - st.cfg.overhang
    if (st.fs_mode == "under") != under:
        bad_fs.append(tag + ": mode " + str(st.fs_mode))
    if under and not [c for c in st.cabs if c.kind == "utility" and c.x0 <= fs.x0 + EPS and fs.x1 <= c.x1 + EPS]:
        bad_fs.append(tag + ": no open bay over it")
    for n in st.drains():                  # every line ends over the sink, above its rim
        e = n.edges[-1][1]
        if not (fs.x0 - EPS <= e[0] <= fs.x1 + EPS and fs.y - EPS <= e[1] <= fs.front + EPS):
            bad_fs.append(tag + ": a line ends off the sink at ({0:g}, {1:g})".format(e[0], e[1]))
            break
    if len(st.drains()) != len(base.drains()) or run_ok(st):
        bad_fs.append(tag + ": " + "; ".join(run_ok(st) or ["lines lost"]))
check(not bad_fs, "floor sink at 40 offsets from either end: where it was put, an open bay over it when under the "
                  "counter, every line rerouted to it" + ("" if not bad_fs else " | " + " | ".join(bad_fs[:4])))
st = anchored("start", 60.0, 28.0)
check(st.fs_straddle and any(c.severity == "fail" and "toe" in c.text for c in R.check(st)),
      "a floor sink half under the cabinet face fails")
st = anchored("end", 60.0, 14.0)
check(not st.fs_straddle and not fails(st) and any("where you put it" in c.text for c in R.check(st)),
      "one under the counter passes and is reported")
st = anchored("start", 900.0, 400.0)
check(st.fs.x1 <= st.L and st.notes and "moved" in st.notes[0], "one put off the station is moved onto it, with a note")
st = anchored("start", 30.0, 14.0, ell="in", ell_at="start")
check(st.fs.x0 >= st.corner[0] and st.ret.fs_at is None, "on an L the placed floor sink is the main run's, clear of "
                                                         "the corner")
far = anchored("end", 20.0, 14.0, order=["frozen", "btc", "btc", "iced", "capp", "fountain", "condiment", "lid_rack"])
low = [c for c in R.check(far) if "Too long" in c.text]
check(len(far.drains()) == 6 and bool(low) == any(n.low < n.air_gap - EPS for n in far.drains()),
      "lines too long to keep falling to a far floor sink are reported")

# ---------------------------------------------------------------------------------------------------------------------
# Checks know their run: a click on one selects the item it is about, not its twin on the other run
# ---------------------------------------------------------------------------------------------------------------------
st = L.plan(L.Config(ell="in", ell_len=60.0, order=["cup_tubes", "btc", "iced", "condiment", "lid_rack"],
                     ret_order=["btc", "btc", "frozen"]))
cs = R.check(st)
short = [c for c in cs if c.severity == "fail" and "lengthen it" in c.text]
check(len(short) == 1 and R.items_of(st, short[0]) and all(i.leg == 1 for i in R.items_of(st, short[0])),
      "the check on a return that is too short names the items on the return only")
ret = [c for c in cs if c.text.startswith("Return: ")]
check(ret and all(i.leg == 1 for c in ret for i in R.items_of(st, c)), "every check of the return is about items on it")
main = [c for c in cs if getattr(c, "leg", None) == 0 and c.keys]
check(main and all(i.leg == 0 for c in main for i in R.items_of(st, c)), "every check of the main run is about items on it")
fsr = [c for c in ret if "floor_sink" in c.keys]
check(fsr and R.items_of(st, fsr[0]) == [st.ret.fs], "the return's floor sink check is about the return's floor sink")
tags = [R.tag(i) for g in st.legs for i in g.items if i.slot is not None and i.eq.mount == C.COUNTER]
check(len(tags) == len(set(tags)), "every machine has its own tag across both runs")

# ---------------------------------------------------------------------------------------------------------------------
# A move that breaks a rule is refused, with the reason; Shift moves by the inch
# ---------------------------------------------------------------------------------------------------------------------
full = L.Config(ell="in", ell_len=108.0, order=["cup_tubes", "btc", "capp"], ret_order=["iced", "condiment", "lid_rack"])
st = L.plan(full)
it = max(st.row, key=lambda i: i.x)                    # the last on the main run, next to the corner
r = AR.move(full, it.sel, 1)
check(not r.ok and r.cfg is full and "return" in r.text and r.fix and r.fix[1]["ell_len"] > 108.0 and not fails(st),
      "a machine the return has no room for stays on the main run, and the status says how long the return has to be")
longer = full.copy(**r.fix[1])
r2 = AR.move(longer, it.sel, 1)
check(r2.ok and not fails(L.plan(r2.cfg)), "with the return that much longer it goes round the corner")
walled = L.Config(max_len=L.plan(L.Config()).L, ell="in", ell_len=120.0, order=L.default_order(L.Config())[:-1],
                  ret_order=["microwave"])
stw = L.plan(walled)
r = AR.move(walled, (1, 0), 1 if stw.phys[0] is stw.ret else -1)
check(not r.ok and "wall has" in r.text, "a move that makes the counter longer than the wall is refused")

plain = L.Config()
st = L.plan(plain)
cond = st.of("condiment")[0]
row = st.row
before = row[cond.slot - 1]                            # stands left of the clear stretch
r = AR.nudge(plain, before.sel, 1)
st1 = L.plan(r.cfg)
moved = dict((i.sel, i.x) for i in st1.row)
check(r.ok and abs(moved[before.sel] - before.x - 1.0) < EPS and st1.L == st.L and
      all(abs(moved[i.sel] - i.x) < EPS for i in row if i.sel not in (before.sel, cond.sel)) and
      not geometry(st1, "nudge"), "Shift moves an item 1 in into the clear stretch, and nothing else moves")
r0 = AR.nudge(r.cfg, row[0].sel, -1)
check(not r0.ok and "end of the counter" in r0.text, "an item at the end of the counter does not move off it")
r1 = AR.nudge(plain, row[1].sel, -1)
check(not r1.ok and "least between" in r1.text, "an item 2 in from its neighbour does not move into it")
far = AR.nudge(plain, row[0].sel, 1)                   # the first: everything up to the clear stretch moves with it
stf = L.plan(far.cfg)
check(far.ok and all(abs(stf.row[k].x - row[k].x - 1.0) < EPS for k in range(cond.slot)) and
      all(abs(stf.row[k].x - row[k].x) < EPS for k in range(cond.slot + 1, len(row))),
      "with no room next to it, what stands between it and the clear stretch moves with it")
back = AR.nudge(far.cfg, row[0].sel, -1)
check(back.ok and abs(L.plan(back.cfg).row[0].x - row[0].x) < EPS and
      [round(i.x, 3) for i in L.plan(back.cfg).row][1:cond.slot] == [round(i.x + 1.0, 3) for i in row][1:cond.slot],
      "moved back, only it goes back: the others keep their place")
c = plain
for _n in range(200):
    rr = AR.nudge(c, before.sel, 1)
    if not rr.ok:
        break
    c = rr.cfg
stc = L.plan(c)
check(not rr.ok and not geometry(stc, "nudged to the stop") and stc.L == st.L and
      stc.of("condiment")[0].s1 - stc.of("condiment")[0].s0 >= L._width(c, "condiment") - EPS,
      "moved by the inch until it stops: the counter stays as long and the clear stretch keeps its least width")
sw = AR.move(r.cfg, before.sel, -1)
tk = AR.remove(r.cfg, before.sel)
ad = AR.add(r.cfg, "btc")
check(all(x.ok and not geometry(L.plan(x.cfg), "after a nudge") for x in (sw, tk, ad)) and
      len(tk.cfg.gaps or [0] * len(tk.cfg.order) + [0]) == len(tk.cfg.order) + 1 and
      len(ad.cfg.gaps) == len(ad.cfg.order) + 1, "changing places, taking out and adding keep what was moved by the inch")
ell = L.Config(ell="in", ell_len=120.0, order=["cup_tubes", "btc", "iced"], ret_order=["condiment", "lid_rack", "trash"])
ste = L.plan(ell)
lid = ste.ret.of("lid_rack")[0]
rn = AR.nudge(ell, lid.sel, -1 if lid.x > ste.ret.of("condiment")[0].x else 1)
stn = L.plan(rn.cfg)
check(rn.ok and rn.cfg.ret_gaps and not rn.cfg.gaps and abs(abs(stn.ret.of("lid_rack")[0].x - lid.x) - 1.0) < EPS and
      [i.x for i in stn.row] == [i.x for i in ste.row], "on the return too, and the main run stays as it was")
check(AR.auto(rn.cfg).ok and AR.auto(rn.cfg).cfg.ret_gaps is None, "Arrange for me puts back what was moved by the inch")

# ---------------------------------------------------------------------------------------------------------------------
# The record of a placed station: opened again, updated in place, checked against the model
# ---------------------------------------------------------------------------------------------------------------------
import json  # noqa: E402

from coffeestation import record as REC  # noqa: E402


class _O(object):
    pipes, circuits, clearances, panel = True, False, True, 0


def recorded(cfg, origin=(10.0, 5.0, 0.0)):
    st = L.plan(cfg)
    items = dict((R.tag(i), (100 + n, (float(n), 1.0, 0.0))) for n, i in
                 enumerate([i for g in st.legs for i in g.items if i.eq.mount in (C.COUNTER, C.FLOORSINK)]))
    rec = REC.pack(cfg, _O, origin, (1.0, 0.0, 0.0), (0.0, 1.0, 0.0), 311, st.L, "CS-TEST01", items)
    return st, json.loads(json.dumps(rec))             # as it comes back out of the model


cfg = AR.nudge(L.Config(ell="in", ell_len=120.0, order=["cup_tubes", "btc", "iced"],
                        ret_order=["condiment", "lid_rack", "trash"], fs_anchor={"from": "start", "along": 40.0,
                                                                                  "back": 14.0}), 0, 1).cfg
st, rec = recorded(cfg)
back = L.plan(REC.config(rec))
check(REC.good(rec) and not REC.good({"v": 99}) and not REC.good(None), "a record is told from what is not one")
check(L.legs_order(back.cfg) == L.legs_order(cfg) and back.L == st.L and back.cfg.gaps == cfg.gaps and
      [round(i.x, 3) for g in back.legs for i in g.items] == [round(i.x, 3) for g in st.legs for i in g.items],
      "a placed station opens again as it was designed: both runs, what was moved by the inch, the floor sink")
now = dict((v[0], tuple(v[1:])) for v in rec["items"].values())
check(all(c.ok for c in REC.compare(rec, back, now)) and len(REC.tags(rec)) == len(rec["items"]),
      "checked against a model nothing was changed in: all there, all in place")
a, b = back.machines[0], back.ret.fs if back.ret.fs is not None else back.machines[-1]
ia, ib = REC.tags(rec)[R.tag(a)], REC.tags(rec)[R.tag(b)]
now[ia] = (now[ia][0] + 0.25, now[ia][1], now[ia][2])
now[ib] = None
cs = REC.compare(rec, back, now)
check([c.ok for c in cs] == [False, False] and R.items_of(back, cs[0]) == [b] and R.items_of(back, cs[1]) == [a] and
      "3\"" in cs[1].text and all(c.severity == "warn" for c in cs),
      "an item taken out and one moved 3 in by hand are named, each on its run")
st, rec = recorded(L.Config())
longer = AR.add(REC.config(rec), "capp").cfg
o = REC.origin_for(rec, longer, L.plan(longer).L)
check(L.plan(longer).L > st.L and abs((o[0] + L.plan(longer).L / 12.0) - (rec["origin"][0] + st.L / 12.0)) < 1e-9,
      "a straight station that gets longer on Update keeps the customer's left end")
st, rec = recorded(L.Config(ell="in", ell_at="end"))
longer = AR.add(REC.config(rec), "capp").cfg
check(REC.origin_for(rec, longer, L.plan(longer).L) == rec["origin"], "an L with the return at the end keeps its corner")
st, rec = recorded(L.Config(ell="out", ell_at="start"))
longer = AR.add(REC.config(rec), "capp").cfg
o = REC.origin_for(rec, longer, L.plan(longer).L)
check(abs((o[0] + L.plan(longer).L / 12.0) - (rec["origin"][0] + st.L / 12.0)) < 1e-9,
      "an L with the return at the start keeps its corner too")
old = dict(rec)
old["cfg"] = dict(rec["cfg"], no_longer_known=1)
check(REC.config(old).ell == "out", "a record with a setting this version does not know still opens")

# ---------------------------------------------------------------------------------------------------------------------
# The wall behind the return: one that is there, or a new one
# ---------------------------------------------------------------------------------------------------------------------
for ell in ("in", "out"):
    base = L.plan(L.Config(ell=ell, backing="wall"))
    there = L.plan(L.Config(ell=ell, backing="wall", ret_backing="wall", ret_host_h=96.0))
    none = L.plan(L.Config(ell=ell, backing="wall", ret_backing="new", ret_near=5.0))
    both = L.plan(L.Config(ell=ell, backing="new", ret_backing="new"))
    half = L.plan(L.Config(ell=ell, backing="half", ret_backing="half"))
    texts = lambda st: u" | ".join(c.text for c in R.check(st) if c.group == u"Corner")
    check(there.ret.cfg.backing == "wall" and there.ret.cfg.wall_h == 96.0 and there.wall_ext == (0, 0) and
          there.ret.wall_ext == (0, 0) and "wall that is there, 8'-0\" high" in texts(there),
          ell + "side corner: a wall that is there behind the return takes the finish, to its own height")
    check(none.ret.cfg.backing == "new" and none.cfg.backing == "wall" and none.ret.wall_ext == (0, 0) and
          "a new wall is built" in texts(none) and "0'-5\" away" in texts(none) and
          any(c.severity == "warn" and "new wall" in c.text for c in R.check(none)),
          ell + "side corner: with no wall there the return gets a new one, not built into the wall that is there, "
                "and a wall just off its line is pointed out")
    check(both.ret.wall_ext != (0, 0) and half.ret.cfg.backing == "half" and "half wall" in texts(half) and
          base.ret.cfg.backing == "wall" and "looked for" in texts(base),
          ell + "side corner: two new walls meet at the corner; a half wall goes on round it; not looked for yet says so")
    check(not fails(there) and not fails(none) and not fails(both), ell + "side corner: none of this fails a check")

# ---------------------------------------------------------------------------------------------------------------------
# Check measures the room: the true clear width, and the clear floor spaces, from what stands in the model
# ---------------------------------------------------------------------------------------------------------------------
def rect(x0, x1, y0, y1):
    return [[x0, y0], [x1, y0], [x1, y1], [x0, y1]]


check(REC.strip_min_y(rect(10, 20, 50, 60), 0, 100) == (50, 10) and REC.strip_min_y(rect(10, 20, 50, 60), 30, 100) is None
      and abs(REC.strip_min_y([[0, 100], [100, 0], [110, 10], [10, 110]], 0, 50)[0] - 50.0) < EPS,
      "the nearest point of a footprint within a stretch of counter, also of a wall at an angle")
st = L.plan(L.Config())
D = st.D
check(REC.room_checks(st, None) == [], "a room that was not read gives no checks")
rc = REC.room_checks(st, {0: []})
check(len(rc) == 2 and all(c.ok for c in rc) and "nothing stands within" in rc[0].text,
      "an empty room: nothing in front, every clear floor space clear")
wall = {"name": "the wall (Generic)", "kind": "wall", "poly": rect(-50, 400, D + 40, D + 45), "id": 7}
rc = REC.room_checks(st, {0: [wall]})
check(not rc[0].ok and rc[0].severity == "warn" and "3'-4\" clear" in rc[0].text and "design was given 5'-0\"" in rc[0].text
      and rc[0].elements == [7] and rc[1].ok,
      "a wall 40 in in front: the measured width, against the design's; the clear floor spaces are still clear")
rc = REC.room_checks(st, {0: [dict(wall, poly=rect(-50, 400, D + 20, D + 25))]})
check(rc[0].severity == "fail" and "accessible route" in rc[0].text and not rc[1].ok and rc[1].severity == "fail" and
      rc[1].items and rc[1].elements, "20 in measured fails as the design's rule does, and the clear floor spaces with it")
shelf = {"name": "Casework (Shelf)", "kind": "object", "poly": rect(100, 130, D + 70, D + 90), "id": 9}
rc = REC.room_checks(st, {0: [shelf]})
check(rc[0].ok and "5'-10\" clear" in rc[0].text and rc[1].ok and
      abs(R.items_of(st, rc[0])[0].x - 100) < 20, "a shelf 70 in away: met, measured to it, marked at the item nearest")
side = {"name": "the wall (side)", "kind": "wall", "poly": rect(st.L, st.L + 5, -10, 200), "id": 3}
behind = {"name": "the wall (behind)", "kind": "wall", "poly": rect(-10, st.L + 10, -5, 0), "id": 4}
check(all(c.ok for c in REC.room_checks(st, {0: [side, behind]})),
      "the wall at the end of the counter and the wall behind it are not in front of it")
ell = L.plan(L.Config(ell="in"))
rc = REC.room_checks(ell, {"0": [], "1": [dict(shelf, poly=rect(20, 40, ell.ret.D + 20, ell.ret.D + 40))]})
check(len(rc) >= 3 and [c for c in rc if not c.ok and "the return" in c.text and all(i.leg == 1 for i in c.items)],
      "on an L each run is measured on its own, and what is in the way of the return is marked on the return")

check(REC.swing_side([0.1, -0.2, 3.1, 2.0], 0.33, 3.0) == [(1, 3.1)] and
      REC.swing_side([-0.1, -3.0], 0.33, 3.0) == [(-1, 3.0)] and
      REC.swing_side([2.5, -2.5], 0.33, 2.5) == [(1, 2.5), (-1, 2.5)] and
      REC.swing_side([], 0.33, 3.0) == [(1, 3.33), (-1, 3.33)] and REC.swing_side([0.3, -0.3], 0.33, 3.0)[0][1] == 3.33,
      "a door sweeps the side its plan lines reach to; both sides for a double-acting one, or when nothing is drawn")

# ---------------------------------------------------------------------------------------------------------------------
# A downloaded family's own power, water and drain values stand in for the catalog's
# ---------------------------------------------------------------------------------------------------------------------
from coffeestation import own as OWN  # noqa: E402

box = [-10.0, -24.0, 0.0, 10.0, 0.0, 30.0]
says = OWN.entry("C:/x/Vendor.rfa", box, 3, util={"kw": 5.2, "volts": 208.0, "cw": 0.5, "drain": 1.0})
quiet = OWN.entry("C:/x/Quiet.rfa", box, 0, util={"kw": 0.0, "volts": 0.0, "cw": 0.0, "drain": 0.0})
part = OWN.entry("C:/x/Part.rfa", box, 1, util={"kw": 0.0, "volts": 0.0, "cw": 0.5, "drain": 0.0})
cat = C.EQUIP["capp"]
st = L.plan(L.Config(order=["cup_tubes", "capp", "capp", "btc", "condiment"], own={"capp": says}))
cp = st.of("capp")
check(all((i.eq.kw, i.eq.volts, i.eq.cw, i.eq.drain) == (5.2, 208, 0.5, 1.0) for i in cp) and cat.kw == 1.8 and
      cat.volts == 120 and st.of("btc")[0].eq is C.EQUIP["btc"],
      "a family that says its kW, volts, water and drain sizes is laid out with them; the catalog is not changed")
cs = [c for c in R.circuits(st) if "Cappuccino" in c.label]
net = [n for n in st.drains() if n.of in cp]
check(len(cs) == 2 and all(c.va == 5200.0 and c.poles == 2 for c in cs) and all(n.dia == 1.0 for n in net) and
      "5.2 kW" in AR.describe(st, cp[0]) and not geometry(st, "own utilities"),
      "its circuits, its drain lines and its description follow the family's values")
check("util" not in quiet and L.plan(L.Config(own={"capp": quiet})).of("capp")[0].eq is cat,
      "a family that says nothing keeps the catalog's values")
pe = L.plan(L.Config(own={"capp": part})).of("capp")[0].eq
check((pe.kw, pe.volts, pe.cw, pe.drain) == (cat.kw, cat.volts, 0.5, cat.drain) and pe.from_family == ["cw"] and
      OWN.util_text(part, C.fmt_pipe) == u"water 1/2\"", "one that says only its water size changes only that")
volt = OWN.entry("C:/x/Volt.rfa", box, 1, util={"kw": 0.0, "volts": 208.0})
ve = L.plan(L.Config(own={"capp": volt})).of("capp")[0].eq
check((ve.kw, ve.volts) == (cat.kw, 208) and OWN.util_text(volt, C.fmt_pipe) == u"208 V" and
      [c for c in R.circuits(L.plan(L.Config(own={"capp": volt}))) if "Cappuccino" in c.label][0].volts == 208,
      "a family that gives its voltage but no load: its voltage, the catalog's load, and its circuit at that voltage")
import tempfile  # noqa: E402
tmp = tempfile.mkdtemp()
fp = os.path.join(tmp, "Prepared Brewer.rfa")
with open(fp, "w") as f:
    f.write("x")
reads = []


def fake_read(p):
    reads.append(p)
    return {"kw": 2.4, "volts": 208.0, "cw": 0.375, "drain": 0.0}


ents = {"capp": OWN.entry(fp, box), "btc": OWN.entry(os.path.join(tmp, "gone.rfa"), box), "iced": dict(says)}
cache = {}
ch = OWN.with_util(ents, cache, fake_read)
check(ch and reads == [fp] and ents["capp"]["util"] == {"kw": 2.4, "volts": 208.0, "cw": 0.375} and
      "util" not in ents["btc"] and ents["iced"]["util"] == says["util"] and cache[fp]["stamp"],
      "a prepared family's file is read for its power, water and drain; a missing file and a known entry are not")
ents2 = {"capp": OWN.entry(fp, box)}
check(not OWN.with_util(ents2, cache, fake_read) and reads == [fp] and ents2["capp"]["util"]["kw"] == 2.4,
      "the next time the cache answers while the file is unchanged")
cache[fp]["stamp"] = "old"
ents3 = {"capp": OWN.entry(fp, box)}
check(OWN.with_util(ents3, cache, lambda p: None) is False and "util" not in ents3["capp"] and
      OWN.with_util(ents3, cache, fake_read) and len(reads) == 2, "a changed file is read again; one that cannot be read gives nothing")
st3 = L.plan(L.Config(own={"capp": ents2["capp"]}))
check(st3.of("capp")[0].eq.kw == 2.4 and st3.of("capp")[0].eq.volts == 208, "and the station is laid out with them")

check(OWN.util({"util": {"kw": "x"}}) == {} and OWN.util({"util": {"cw": 40.0, "kw": -1}}) == {} and
      OWN.util(None) == {}, "values that make no sense are not taken")

# ---------------------------------------------------------------------------------------------------------------------
# At Place the corner of an L is at an end of the picked line, whatever the design's length
# ---------------------------------------------------------------------------------------------------------------------
o0, U0 = [10.0, 5.0, 0.0], [1.0, 0.0, 0.0]
ends = ([10.0, 5.0, 0.0], [30.0, 5.0, 0.0])               # the customer's right end, their left end
ce, cs0 = L.Config(ell="in", ell_at="end"), L.Config(ell="in", ell_at="start")
check(REC.corner_origin(o0, U0, 144.0, L.Config(), ends) == o0 and REC.corner_origin(o0, U0, 144.0, ce, None) == o0,
      "a straight run, and a line whose ends are not known, start where they did")
check(REC.corner_origin(o0, U0, 144.0, ce, ends) == ends[0] and REC.corner_origin(o0, U0, 200.0, ce, ends) == ends[0],
      "corner at the customer's right: it is the line's end there, at any length")
a, b = REC.corner_origin(o0, U0, 144.0, cs0, ends), REC.corner_origin(o0, U0, 168.0, cs0, ends)
check(a == [18.0, 5.0, 0.0] and b == [16.0, 5.0, 0.0] and
      [a[0] + 12.0, b[0] + 14.0] == [30.0, 30.0],
      "corner at the customer's left: the station ends at the line's left end, and a longer design grows away from it")
check(REC.corner_origin(o0, U0, 144.0, cs0, (ends[0], None)) == o0, "an end that is not known moves nothing")

# ---------------------------------------------------------------------------------------------------------------------
# A station placed before the record: its design read back from the parts it placed (record.adopt, record.pair)
# ---------------------------------------------------------------------------------------------------------------------
def placed_parts(st, origin, U, V):
    """The parts builder.build would leave in the model for st, as builder.parts_of reads them."""
    parts = []

    def add(**kw):
        kw.setdefault("level", 7)
        kw.setdefault("params", {})
        kw["id"] = 1000 + len(parts)
        parts.append(kw)
    cfg = st.cfg
    for g, fr in REC.frames2(st, origin, U, V):
        back = (-fr.V[0], -fr.V[1])
        add(key="countertop", fam=C.top_family(cfg.top_mat), p=fr.at(g.L / 2.0, 0.0), dir=back,
            params={"Counter Length": g.L, "Counter Depth": cfg.counter_d, "Counter Top": cfg.counter_h,
                    "Counter Thickness": cfg.top_t})
        if cfg.splash_h:
            add(key="backsplash", fam=C.splash_family(cfg.top_mat), p=fr.at(g.L / 2.0, 0.0), dir=back,
                params={"Splash Height": cfg.splash_h})
        if g.cfg.backing in ("new", "half"):
            add(key=None, fam="Basic Wall", p=fr.at(g.L / 2.0, -3.0), dir=(0.0, 1.0),
                comment=REC.COMMENT + ("wall" if g.cfg.backing == "new" else "half wall"))
        for i in g.items:
            if i.eq.family is None:
                continue
            x, y, _z, _f = REC.base_of(g, i)
            o = OWN.of(st.cfg, i.key) if i.eq.mount == C.COUNTER else None
            face, fam = fr.V, i.eq.family
            if o:
                dx, dy, _dz = OWN.offset(o)
                x, y, fam = x + dx, y + dy, o["name"]
                for _k in range(o.get("turn", 0)):
                    face = (-face[1], face[0])
            add(key=i.key, fam=fam, p=fr.at(x, y), dir=(-face[0], -face[1]), box=o["box"] if o else None)
    return parts


def read_back(cfg, origin=(10.0, 4.0), ang=30.0):
    a = math.radians(ang)
    U = (math.cos(a), math.sin(a))
    V = (-U[1], U[0])
    st = L.plan(cfg)
    parts = placed_parts(st, origin, U, V)
    got = REC.adopt(parts)
    st2 = L.plan(got["cfg"])
    items = REC.pair(st2, got["frames"], parts)
    byid = dict((p["id"], p) for p in parts)
    off = [t for t, (i, p) in items.items()
           if i < 0 or math.hypot(byid[i]["p"][0] - p[0], byid[i]["p"][1] - p[1]) / REC.IN > REC.MOVED]
    same = (abs(got["origin"][0] - origin[0]) < 1e-6 and abs(got["origin"][1] - origin[1]) < 1e-6 and st2.L == st.L and
            (st2.ret.L if st2.ret else None) == (st.ret.L if st.ret else None) and not off and
            [i.key for i in st2.counter] == [i.key for i in st.counter] and
            ([i.key for i in st2.ret.counter] if st2.ret else None) == ([i.key for i in st.ret.counter] if st.ret else None))
    return same, got


import math  # noqa: E402
vendor = dict(OWN.entry("x.rfa", [-9.0, -22.0, 0.0, 9.0, 1.0, 30.0], 2, 1), name="Vendor X")
for what, cfg in (("a straight run", L.Config()),
                  ("spacing moved by the inch, quartz, a 6 in splash", L.Config(
                      order=["cup_tubes", "btc", "capp", "iced", "condiment"], gaps=[0, 6, 0, 3, 0, 0], top_mat="quartz",
                      splash_h=6.0)),
                  ("a vendor family, turned", L.Config(own={"capp": vendor})),
                  ("a new wall behind", L.Config(backing="new")),
                  ("an L inside, at the start", L.Config(ell="in", ell_at="start", ell_len=96.0)),
                  ("an L inside, at the end", L.Config(ell="in", ell_at="end", ell_len=96.0)),
                  ("an L outside, at the start", L.Config(ell="out", ell_at="start", ell_len=96.0)),
                  ("an L outside, at the end", L.Config(ell="out", ell_at="end", ell_len=96.0)),
                  ("an L inside with new walls", L.Config(ell="in", ell_at="end", ell_len=108.0, backing="new"))):
    ok, got = read_back(cfg)
    check(ok, "read back from the model: " + what + ": the same line, length, order and places")
ok, got = read_back(L.Config(own={"capp": vendor}))
check(got["cfg"].own["capp"]["name"] == "Vendor X" and got["cfg"].own["capp"]["turn"] == 1 and
      [n for n in got["notes"] if "Vendor X" in n], "a vendor family is kept as your own family, turned as it stands")
ok, got = read_back(L.Config(backing="new", top_mat="quartz"))
check(got["cfg"].backing == "new" and got["cfg"].top_mat == "quartz", "the wall built behind and the top's material")
st = L.plan(L.Config())
parts = placed_parts(st, (0.0, 0.0), (1.0, 0.0), (0.0, 1.0))
gone = [p for p in parts if p["key"] == "capp"][0]
moved = [p for p in parts if p["key"] == "iced"][0]
moved["p"] = (moved["p"][0] - 0.5, moved["p"][1])       # 6 in toward the customer's right
rest = [p for p in parts if p is not gone]
got = REC.adopt(rest)
st2 = L.plan(got["cfg"])
items = REC.pair(st2, got["frames"], rest)
ic = [i for i in st2.counter if i.key == "iced"][0]
check("capp" not in [i.key for i in st2.counter] and st2.L == st.L and C.SPACE in got["cfg"].order and
      abs(ic.x - ([i for i in st.counter if i.key == "iced"][0].x + 6.0)) <= REC.NEAR and
      all(i >= 0 for i, _p in items.values()),
      "changed by hand: a machine taken out leaves clear counter, the run keeps its length, every part is in the record")
try:
    REC.adopt([p for p in parts if p["key"] != "countertop"])
    check(False, "a station with no countertop is not read")
except ValueError as ex:
    check("countertop" in str(ex), "a station with no countertop is not read, and says why")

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
