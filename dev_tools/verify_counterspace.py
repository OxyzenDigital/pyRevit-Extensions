# -*- coding: utf-8 -*-
"""CPython verification suite for the counter space engine (lib/counterspace).

Run:  python dev_tools/verify_counterspace.py
"""

import io
import itertools
import os
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from counterspace import arrange as AR  # noqa: E402
from counterspace import catalog as C  # noqa: E402
from counterspace import famspecs as F  # noqa: E402
from counterspace import layout as L  # noqa: E402
from counterspace import record as REC  # noqa: E402
from counterspace import rules as R  # noqa: E402

FAILS = []
EPS = 0.02


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
        print("FAIL  " + msg)
    else:
        print("ok    " + msg)


def fails(sp):
    return [c for c in R.check(sp) if c.severity == "fail"]


def warns(sp):
    return [c for c in R.check(sp) if c.severity == "warn"]


def overlap(a, b):
    return (a.x0 < b.x1 - EPS and b.x0 < a.x1 - EPS and a.y0 < b.y1 - EPS and b.y0 < a.y1 - EPS and
            a.z0 < b.z1 - EPS and b.z0 < a.z1 - EPS)


def geometry(sp):
    """What must hold for any space, whatever the options. Returns the faults."""
    cfg = sp.cfg
    bad = []
    if abs(sp.L / 6.0 - round(sp.L / 6.0)) > 1e-6:
        bad.append("length %g is not in whole 6 in" % sp.L)
    for row, name in ((sp.segs, "front counter"), (sp.bays, "back bar")):
        row = sorted(row, key=lambda s: s.x0)
        if abs(row[0].x0) > EPS or abs(row[-1].x1 - sp.L) > EPS:
            bad.append("%s does not run the length" % name)
        for a, b in zip(row, row[1:]):
            if abs(a.x1 - b.x0) > EPS:
                bad.append("gap or overlap in the %s at %.2f" % (name, a.x1))
    for row in ("front", "back"):
        bs = sorted([b for b in sp.bases if b.row == row], key=lambda b: b.x0)
        for a, b in zip(bs, bs[1:]):
            if a.x1 > b.x0 + EPS:
                bad.append("%s bases overlap at %.2f" % (row, b.x0))
    covered = sum(b.w for b in sp.bases if b.row == "front")
    if abs(covered - sp.counter_len) > EPS:
        bad.append("front bases cover %.1f of %.1f of counter" % (covered, sp.counter_len))
    if abs(sum(b.w for b in sp.bases if b.row == "back") - sp.L) > EPS:
        bad.append("back bases do not run the length")
    if abs(sum(t.x1 - t.x0 for t in sp.tops if t.row == "front") - sp.counter_len) > EPS:
        bad.append("front tops do not cover the counter")
    gates = sp.segs_of("gate")
    for g in gates:
        if any(b.row == "front" and b.x0 < g.x1 - EPS and g.x0 < b.x1 - EPS for b in sp.bases):
            bad.append("a base stands in the gate")
        if abs(g.x0) > EPS and abs(g.x1 - sp.L) > EPS:
            bad.append("the gate is not at an end")
    solid = [p for p in sp.parts if p.key not in ("recept", "dt_window")]
    for a, b in itertools.combinations(solid, 2):
        if overlap(a, b):
            bad.append("%s overlaps %s" % (a.key, b.key))
    for p in solid:
        if p.x0 < -EPS or p.x1 > sp.L + EPS:
            bad.append("%s is off the end" % p.key)
        if p.z0 >= C.OVERHEAD - EPS:              # over people's heads
            continue
        if cfg.ya + EPS < p.y1 and p.y0 < cfg.yc - EPS and p.key not in ("dt_shelf", "dt_pos", "end_panel", "switch"):
            bad.append("%s stands in the cashiers' aisle" % p.key)
        if p.y1 > cfg.yf + EPS:
            bad.append("%s stands on the customers' floor" % p.key)
    for p in sp.parts:                        # what stands on a top stands on one of that height
        if p.key in ("pos", "lotto_term", "lotto_bins", "impulse", "food_case"):
            if not any(t.row == "front" and t.x0 - EPS <= p.x0 and p.x1 <= t.x1 + EPS and abs(t.h - p.z0) < EPS
                       for t in sp.tops):
                bad.append("%s is not on a top" % p.key)
    for p in sp.powered:
        if len([r for r in sp.of("recept") if r.of is p]) != 1:
            bad.append("%s has no receptacle of its own" % p.key)
    for z in sp.zones:
        if z.x0 < -EPS or z.x1 > sp.L + EPS or z.x1 <= z.x0 or z.y1 <= z.y0:
            bad.append("zone %s is out of the run" % z.name)
    return bad


def boxes(w):
    """(key, x0, x1, y0, y1, z0, z1) in the main wing's frame of everything solid a wing places."""
    out = []
    sp = w.sp
    items = [(p.key, p.x0, p.x1, p.y0, p.y1, p.z0, p.z1) for p in sp.parts if p.key not in ("recept", "dt_window")]
    items += [(b.kind, b.x0, b.x1, b.y0, b.y0 + b.d, 0.0, b.h) for b in sp.bases]
    items += [("top", t.x0, t.x1, t.y0, t.y0 + t.d, t.h - sp.cfg.top_t, t.h) for t in sp.tops]
    for k, x0, x1, y0, y1, z0, z1 in items:
        a, b = w.to_main(x0, y0), w.to_main(x1, y1)
        out.append((k, min(a[0], b[0]), max(a[0], b[0]), min(a[1], b[1]), max(a[1], b[1]), z0, z1))
    return out


def between(ws):
    """Nothing of the second wing stands in the main wing, and the second wing's aisle meets the main one."""
    if len(ws) < 2:
        return []
    bad = []
    A, B = boxes(ws[0]), boxes(ws[1])
    for a in A:
        for b in B:
            if (a[1] < b[2] - EPS and b[1] < a[2] - EPS and a[3] < b[4] - EPS and b[3] < a[4] - EPS and
                    a[5] < b[6] - EPS and b[5] < a[6] - EPS):
                bad.append("%s of the main run overlaps %s of the second wing" % (a[0], b[0]))
    cfg = ws[0].sp.cfg
    for k, x0, x1, y0, y1, z0, z1 in A:     # the way from the main aisle into the second wing's is clear
        cx = (0.0, cfg.yc) if cfg.shape == "L" else (ws[0].sp.L - cfg.yc, ws[0].sp.L)
        if x0 < cx[1] - EPS and cx[0] < x1 - EPS and y0 < cfg.yc - EPS and cfg.ya < y1 - EPS and z0 < 80.0:
            bad.append("%s stands in the way into the second wing's aisle" % k)
    return bad


def families(sp):
    """Every base and part has a spec under the name the builder asks for; every box in it has a size."""
    bad = []
    specs = F.specs_for(sp)
    for n in [F.base_name(b) for b in sp.bases] + [F.part_name(p) for p in sp.parts] + [C.top_family(sp.cfg.top_mat)]:
        if n not in specs:
            bad.append("no spec for %s" % n)
    for n, s in specs.items():
        for prim in s.prims:
            if prim[0] == "box" and not (prim[1] < prim[2] and prim[3] < prim[4] and prim[5] < prim[6]):
                bad.append("%s: empty box %r" % (n, prim[1:7]))
            if prim[0] == "cylz" and not (prim[3] > 0 and prim[4] < prim[5]):
                bad.append("%s: empty cylinder" % n)
            if prim[0] in ("box", "cylz") and prim[-2] not in F.FS.MATS:
                bad.append("%s: no material %s" % (n, prim[-2]))
        for c in s.connectors:
            if not 0 <= c[2] < len(s.prims):
                bad.append("%s: connector on no primitive" % n)
    return bad


# ---------------------------------------------------------------------------------------------------------------------
# The format table
# ---------------------------------------------------------------------------------------------------------------------
check(all(a.hi == b.lo for a, b in zip(C.FORMATS, C.FORMATS[1:])) and C.FORMATS[0].lo == 0,
      "the formats cover every sales area without a gap")
check([C.format_for(a).key for a in (0, 799, 800, 1499, 1500, 2399, 2400, 2500, 2800, 3999, 4000, 5000, 20000)] ==
      ["kiosk", "kiosk", "mini", "mini", "limited", "limited", "traditional", "traditional", "expanded", "expanded",
       "hyper", "travel", "travel"], "a sales area finds its format, the lower bound inside")
for key in ("registers", "bins", "tobacco", "queue", "aisle"):
    vals = [getattr(f, key) for f in C.FORMATS]
    check(vals == sorted(vals), "a bigger format never has less: %s" % key)

print("")
print("%-18s %-22s %4s %5s %5s %8s %8s %7s %7s" % ("format", "sales area", "reg", "bins", "tob", "run", "counter", "aisle",
                                                   "front"))
lengths = []
for f in C.FORMATS:
    area = 600.0 if f.lo == 0 else 6000.0 if f.hi > 1e8 else (f.lo + f.hi) / 2.0
    cfg = L.sized(L.Config(store_sf=area))
    sp = L.plan(cfg)
    lengths.append(sp.L)
    print("%-18s %-22s %4d %5d %5d %8s %8s %7s %7s" % (
        f.name, f.range_text, f.registers, f.bins, f.tobacco, C.fmt_ft_in(sp.L), C.fmt_ft_in(sp.counter_len),
        C.fmt_ft_in(cfg.aisle), C.fmt_ft_in(cfg.queue)))
    bad0 = len(FAILS)
    for b in geometry(sp) + families(sp):
        check(False, "%s: %s" % (f.key, b))
    if len(FAILS) == bad0:
        check(not fails(sp) and not warns(sp), "%s: the suggested counter passes every check, none to look at" % f.key)
    check(len(sp.of("pos")) == f.registers and len(sp.bays_of("tobacco")) == f.tobacco,
          "%s: the suggested registers and tobacco sections are placed" % f.key)
print("")
check(lengths == sorted(lengths), "a bigger format never gets a shorter run")

# ---------------------------------------------------------------------------------------------------------------------
# The default counter (a 2,500 sq ft store)
# ---------------------------------------------------------------------------------------------------------------------
sp = L.plan(L.sized(L.Config()))
cfg = sp.cfg
check(sp.fmt.key == "traditional", "default: 2,500 sq ft is a traditional store")
ada = [s for s in sp.segs if s.ada]
check(len(ada) == 1 and ada[0].kind == "landing" and ada[0].w >= 36.0 and ada[0].h <= 36.0,
      "default: one accessible portion, 36 in long, 36 in high at most")
check([s.kind for s in sp.segs][-1] == "gate" and sp.segs[0].x0 == 0.0, "default: the gate is at the customers' right")
check(sp.segs_of("lottery") and sp.segs_of("lottery")[0].x0 == ada[0].x1, "default: the lottery is beside the first register")
bins = sp.of("lotto_bins")
check(all(b.face == "+y" and abs(b.y1 - (cfg.yf - 2.0)) < EPS and b.w in C.UNIT_WIDTHS for b in bins) and
      sum(C.UNIT_COLS[b.w] * C.BIN_TIERS for b in bins) >= cfg.lottery_bins,
      "default: the ticket cabinets face the customers at the counter's edge and hold every dispenser")
check(C.bin_units(8) == [12.0] and C.bin_units(12) == [14.0] and C.bin_units(16) == [24.0] and C.bin_units(24) == [24.0, 12.0]
      and C.bin_units(48) == [24.0, 24.0, 12.0] and C.bin_units(0) == [], "ticket cabinets: 12, 14 and 24 in units, the fewest that hold the dispensers")
check(C.fill_units(20.0) == [14.0] and C.fill_units(44.0) == [24.0, 14.0] and C.fill_units(11.0) == [], "merchandisers: 24, 14 and 12 in units, as many as fit")
check(all(p.w in C.UNIT_WIDTHS for p in sp.of("impulse")) and sp.of("impulse"), "default: acrylic merchandisers of standard widths on the display space")
led = sp.of("ledge")
check(len(led) == len(sp.of("pos")) and all(abs(p.z1 - 42.0) < EPS and abs(p.y1 - cfg.yf) < EPS for p in led), "default: a 42 in ledge on the customers' side of each register")
check(not any(g.ada and p.x0 < g.x1 - EPS and g.x0 < p.x1 - EPS for g in sp.segs for p in led), "default: no ledge at the accessible portion")
check(not L.plan(L.Config(ledge=False)).of("ledge") and not L.plan(L.Config(auto=False, counter_h=42.0)).of("ledge"), "no ledge when it is unticked, or when the top is at 42 in already")
check(C.DEPTHS == (24.0, 27.0, 30.0, 33.0, 36.0) and C.depth_for(28.0) == 27.0 and C.depth_for(None) == 30.0, "counter depths: 24 to 36 in, in 3 in steps")
for d_ in C.DEPTHS:
    spd = L.plan(L.sized(L.Config(counter_d=d_, store_sf=3400.0, food="service")))
    check(not geometry(spd) and not families(spd) and not fails(spd), "depth %g: plans without a fault or a failing check" % d_)
check(all(p.face == "-y" and p.y0 >= cfg.yc for p in sp.of("pos")), "default: the registers face the cashiers")
check(all(b.kind == "cabinet" for b in sp.bases if b.row == "front" and any(
    s.kind == "pos" and s.x0 <= b.x0 and b.x1 <= s.x1 for s in sp.segs)), "default: a closed cabinet under each register")
def under(sp_, kind):
    return set(b.kind for b in sp_.bases if b.row == "front" and any(
        s.kind == kind and b.x0 - EPS <= s.x <= b.x1 + EPS for s in sp_.segs))
check(under(sp, "landing") == set(["open"]) and under(sp, "lottery") == set(["showcase"]) and under(sp, "display") == set(["showcase"]),
      "default: open shelves under the set-down counters, glass under the lottery and the displays")
mix = L.plan(L.Config(under_set="showcase", under_lotto="cabinet", under_disp="open"))
check(under(mix, "landing") == set(["showcase"]) and under(mix, "lottery") == set(["cabinet"]) and under(mix, "display") == set(["open"]) and under(mix, "pos") == set(["cabinet"]),
      "below the top is chosen per kind of bay; a register keeps its cabinet")
safe = [b for b in sp.bases if b.kind == "back_safe"]
check(len(safe) == 1 and safe[0].x0 <= sp.segs_of("pos")[0].x <= safe[0].x1, "default: the drop safe is behind the first register")
# ---- overhead and security
ov = sp.overhead
check(sp.of("pendant") and all(abs(p.z0 - C.PENDANT_LOW) < EPS and abs(p.z1 - cfg.clg_h) < EPS and cfg.yc < p.y < cfg.yf for p in sp.of("pendant")),
      "default: pendants over the counter, hung to 7 ft from the ceiling")
check(len(sp.of("pendant")) == max(1, int(round(sp.counter_len / 48.0))), "default: about one pendant every 4 ft of counter")
check([p for p in sp.of("panel") if p.y0 >= cfg.yf], "default: a row of flat panels over the customers' floor")
cc = [c for c in R.circuits(sp) if c.kind == "light" and c.members[0].key in ("pendant", "panel")]
check(len(cc) == 1 and len(cc[0].members) == len(sp.of("pendant", "panel")) and
      abs(cc[0].va - 25.0 * len(sp.of("pendant")) - 40.0 * len(sp.of("panel"))) < 0.01, "the counter's and the customers' lights: one lighting circuit")
check(len(sp.of("camera")) == len(sp.of("pos")) + 1 and all(abs(p.z1 - cfg.clg_h) < EPS for p in sp.of("camera")),
      "default: a camera over each register and one on the back bar, on the ceiling")
sw = sp.of("switch")
check(len(sw) == 1 and C.SWITCH_Z[0] >= 15.0 and C.SWITCH_Z[1] <= 48.0 and abs(sw[0].y1 - cfg.yc) < EPS and
      abs(sw[0].x - (sp.segs_of("gate")[0].x0 - 8.0)) < EPS, "default: the switches inside the gate, on the cashiers' side, within reach")
check(not sp.of("glazing") and all(p.z0 >= C.OVERHEAD for p in ov), "default: no glazing; what is overhead is over 80 in")
check(sp.ceiling_box == (0.0, sp.L, 0.0, cfg.yf + cfg.queue), "the ceiling covers the counter space and the customers' floor")
gl = L.plan(L.Config(glazing=True))
glz = gl.of("glazing")
check(len(glz) == len([s for s in gl.segs if s.kind != "gate"]) and all(abs(p.y1 - gl.cfg.yf) < EPS and abs(p.z1 - gl.cfg.clg_h) < EPS for p in glz),
      "glazing: along the front, from the top to the ceiling, not at the gate")
check(all(any(abs(p.z0 - (C.LEDGE_H + C.PASS_H)) < EPS and abs(p.x - s.x) < EPS for p in glz) for s in gl.segs_of("pos")) and
      all(any(abs(p.z0 - (s.h + C.PASS_H)) < EPS and abs(p.x - s.x) < EPS for p in glz) for s in gl.segs if s.ada),
      "glazing: an opening above the ledge at each register and above the accessible portion")
check(any(u"904.6" in c.ref for c in R.check(gl)), "glazing: the speak-through check (ADA 904.6)")
check(not warns(gl) or not any(u"ceiling" in c.text for c in warns(gl)), "glazing up to the ceiling is not shelving that reaches it")
pn = L.plan(L.Config(lighting="panel"))
check(not pn.of("pendant") and [p for p in pn.of("panel") if p.y1 <= pn.cfg.yf], "flat panels over the counter, when chosen")
nl = L.plan(L.Config(lighting="none", cameras=False))
check(not nl.of("pendant", "panel", "camera") and len(warns(nl)) > len(warns(sp)), "no lights and no cameras: nothing overhead, and checks to look at")
low = L.plan(L.Config(clg_h=88.0))
check(any(u"1208.2" in c.ref for c in fails(low)), "a ceiling under 7 ft 6 in fails")
check(not geometry(L.plan(L.Config(clg_h=96.0, glazing=True, lighting="panel"))), "a low ceiling with panels and glazing still plans without a fault")
# ---- the hand sink: a fixture set in the back bar's top, its cabinet a cabinet
fs = L.plan(L.sized(L.Config(food="service", store_sf=3400.0)))
hs, sb = fs.of("hand_sink"), [b for b in fs.bases if b.kind == "back_sink"]
check(len(hs) == 1 and len(sb) == 1 and sb[0].x0 <= hs[0].x0 and hs[0].x1 <= sb[0].x1 and
      abs(hs[0].z0 - (fs.cfg.back_base_h - C.SINK_BOWL_DROP)) < EPS and abs(hs[0].z1 - (fs.cfg.back_base_h + C.FAUCET_H)) < EPS
      and hs[0].item.cat == "plumbing", "food service: a hand sink set in the back bar's top over its cabinet, a plumbing fixture")
spec = [s_ for n_, s_ in F.specs_for(fs).items() if n_ == F.base_name(sb[0])][0]
check(max(pr[6] for pr in spec.prims if pr[0] == "box") <= sb[0].h + EPS, "the hand sink's cabinet stands no higher than a cabinet")
check(not L.plan(L.Config()).of("hand_sink"), "no food service: no hand sink")

# ---- the record of a placed counter space (Check and Update)
import json  # noqa: E402


class _O(object):
    circuits, clearances, panel = True, True, 0


for shape in ("straight", "L", "Linv", "island"):
    cfg = L.sized(L.Config(shape=shape, food="service", store_sf=3400.0))
    ws = L.plan_all(cfg)
    its = REC.items_of(ws)
    n = sum(len(w.sp.bases) + len(w.sp.tops) + len(w.sp.parts) for w in ws)
    check(len(its) == n and len(set(t for t, _n in its)) == n, shape + ": every piece placed has a record tag of its own")
    items = dict((t, (100 + k, (k * 1.0, 0.0, 0.0))) for k, (t, _n) in enumerate(its))
    rec = json.loads(json.dumps(REC.pack(cfg, _O(), (1.0, 2.0, 0.0), (1.0, 0.0, 0.0), (0.0, 1.0, 0.0), 7, ws[0].sp.L,
                                         "CT-TEST", items)))
    back = REC.config(rec)
    check(REC.good(rec) and all(getattr(back, k) == getattr(cfg, k) or (isinstance(getattr(cfg, k), (list, tuple)) and
                                list(getattr(back, k)) == list(getattr(cfg, k))) for k in cfg.__dict__ if k != "wing"),
          shape + ": the design read back from its record is the one placed")
    check(len(L.plan_all(back)) == len(ws) and abs(L.plan_all(back)[0].sp.L - ws[0].sp.L) < EPS,
          shape + ": the record plans the same counter space again")
    now = dict((v[0], v[1]) for v in items.values())
    check(all(c.ok for c in REC.compare(rec, now)), shape + ": nothing changed in the model: the model checks pass")
    first = sorted(items.values())[0][0]
    now2 = dict(now)
    now2[first] = None
    now2[first + 1] = (now[first + 1][0] + 1.0, now[first + 1][1], 0.0)
    cs = REC.compare(rec, now2)
    check([c.ok for c in cs] == [False, False] and all(c.group == REC.G_MODEL for c in cs),
          shape + ": a piece taken out and one moved a foot are both said")
    o2 = REC.origin_for(rec, ws[0].sp.L - 24.0)
    if shape == "L":
        check(abs(o2[0] - (1.0 + 2.0)) < EPS, "L: a run 24 in shorter keeps its corner (the left end) where it was")
    else:
        check(abs(o2[0] - 1.0) < EPS and abs(o2[1] - 2.0) < EPS, shape + ": a shorter run keeps its right end")

bare = L.Config(store_sf=3400.0, auto=False, n_reg=1, n_tobacco=1, queue=24.0, aisle=30.0, safe=False, gate=False,
                ledge=False, ceiling=False, lighting="none", shelf_light=False, cameras=False)
ps = REC.proposals(bare)
check(set(p.key for p in ps) >= set(["ceiling", "lighting", "shelf_light", "cameras", "ledge", "safe", "gate", "n_reg",
                                     "n_tobacco", "queue", "aisle"]),
      "a counter space missing what one usually has: each is proposed")
for p in ps:
    c = p.check()
    after = REC.apply(bare, [p])
    check(c.group == REC.G_PROPOSE and not c.ok and p.key not in [q.key for q in REC.proposals(after)] and
          L.plan_all(after), "taking the proposal '%s' puts it in, and it is proposed no more" % p.key)
check(not REC.proposals(REC.apply(bare, ps)), "with every proposal taken nothing more is proposed")
check(not REC.proposals(L.sized(L.Config(store_sf=3400.0))), "the default design leaves nothing out")
gap = L.sized(L.Config(shape="L", offset=24.0))
check([p.key for p in REC.proposals(gap)] == ["offset"], "an opening under 36 in between the wings: joining them is proposed")

# ---- a counter space placed before records were kept: its design read back from its pieces
def _model_of(cfg):
    ex = REC.expected(L.plan_all(cfg))
    a = REC.anchor(ex)
    return [(k, n, x - a[0], y - a[1]) for _t, k, n, x, y, _z in ex]


def _same_pieces(c1, c2):
    e1 = sorted((k, n, round(x, 1), round(y, 1)) for _t, k, n, x, y, _z in REC.expected(L.plan_all(c1)))
    e2 = sorted((k, n, round(x, 1), round(y, 1)) for _t, k, n, x, y, _z in REC.expected(L.plan_all(c2)))
    a1, a2 = REC.anchor(REC.expected(L.plan_all(c1))), REC.anchor(REC.expected(L.plan_all(c2)))
    return [(k, n, round(x - a1[0], 1), round(y - a1[1], 1)) for k, n, x, y in e1] == \
        [(k, n, round(x - a2[0], 1), round(y - a2[1], 1)) for k, n, x, y in e2]


for cfg in (L.sized(L.Config()),
            L.sized(L.Config(food="service", store_sf=3400.0, gate_end="left", counter_d=27.0, under_set="cabinet",
                             lighting="panel", length=400.0)),
            L.sized(L.Config(shape="L", food="service", store_sf=3400.0, offset=42.0)),
            L.sized(L.Config(shape="L", wing2=180.0, counter_d=24.0, store_sf=2000.0)),
            L.sized(L.Config(shape="Linv", length=420.0, offset=36.0, food="case")),
            L.sized(L.Config(shape="island", safe=False, top_mat="quartz")),
            L.sized(L.Config(drive="back", store_sf=1200.0)),
            L.sized(L.Config(drive="end", store_sf=4500.0, glazing=True))):
    g, gw, cost, m = REC.guess(_model_of(cfg), cfg.shape, cfg.ceiling, cfg.clg_h)
    check(cost < 0.01 and len(m) == len(REC.expected(L.plan_all(cfg))) and _same_pieces(g, cfg),
          "read back from its pieces: %s, %s food, %s drive-through: the same pieces in the same places" % (
              cfg.shape, cfg.food, cfg.drive))
wrong = set()
for c in (L.Config(food="service", store_sf=3400.0, drive="back", glazing=True), L.Config(shape="island"),
          L.Config(shape="L", lighting="panel", top_mat="quartz")):
    for _t, k, n, _x, _y, _z in REC.expected(L.plan_all(L.sized(c))):
        if REC.key_of_family(n) != k:
            wrong.add((k, n))
check(not wrong and REC.key_of_family(u"ODI - Clearance Zone") is None,
      "a piece placed without its key is known by its family's name: %s" % sorted(wrong))
mo = _model_of(L.sized(L.Config(food="service", store_sf=3400.0)))
mo = mo[:3] + mo[4:]
mo[6] = (mo[6][0], mo[6][1], mo[6][2] + 10.0, mo[6][3])
g, gw, cost, m = REC.guess(mo, "straight")
check(g.food == "service" and len(m) == len(mo) and cost < 4.0,
      "a piece taken out and one moved by hand: the design is still found, every placed piece matched")
rec = REC.pack(g, _O(), (0, 0, 0), (1, 0, 0), (0, 1, 0), 1, gw[0].sp.L, "CT-OLD", {})
rec["adopted"] = {"matched": 10, "placed": 12, "design": 11}
cs = REC.compare(rec, {})
check(len(cs) == 3 and not cs[2].ok and "read back" in cs[2].text, "an adopted design says so, and what it does not explain")

# ---- shapes
for shape in ("L", "Linv"):
    for food in ("none", "case", "service"):
        ws = L.plan_all(L.sized(L.Config(shape=shape, food=food, store_sf=3400.0)))
        main, side = ws[0].sp, ws[1].sp
        check(len(ws) == 2 and not between(ws) and not geometry(main) and not geometry(side),
              "%s, food %s: two wings, nothing of one in the other, the way between the aisles clear" % (shape, food))
        check(not main.segs_of("food") and (bool(side.segs_of("food")) == (food != "none")) and
              (bool(side.bays_of("sink")) == (food == "service")) and not main.bays_of("sink"),
              "%s, food %s: the food counter and its hand sink on the second wing" % (shape, food))
        check(main.segs_of("pos") and not side.segs_of("pos") and not side.bays_of("tobacco") and
              not side.segs_of("gate") and main.segs_of("gate"), "%s: registers, tobacco and the gate on the main run" % shape)
        corner = main.segs_of("corner")[0]
        far = corner.x0 if shape == "L" else main.L - corner.x1
        check(abs(far - main.cfg.yc) < EPS and abs(corner.w - main.cfg.counter_d) < EPS,
              "%s: the corner top past the way through, one counter deep" % shape)
        a = ws[1].to_main(*((side.L, side.cfg.yf) if shape == "L" else (0.0, side.cfg.yf)))
        check(abs(a[0] - (main.cfg.yf if shape == "L" else main.L - main.cfg.yf)) < EPS and abs(a[1] - main.cfg.back_d) < EPS,
              "%s: the second wing starts at the main back bar, its counter in line with the corner top" % shape)
        cs = R.circuits_all(ws)
        check(len(set(tuple(c.slots) for c in cs)) == len(cs), "%s, food %s: one panel numbering for both wings" % (shape, food))
w2 = L.plan_all(L.sized(L.Config(shape="L", wing2=240.0)))
check(abs(w2[1].sp.L + w2[1].sp.cfg.back_d - 240.0) < EPS, "the second wing's length is measured from the inside corner")
og = L.plan_all(L.Config(shape="L", offset=40.0))
check(og[1].sp.segs_of("gap") and og[1].sp.segs_of("gap")[0].w == 42.0 and any(tuple(c.keys) == ("gap",) and c.severity == "ok" for c in R.check_all(og)),
      "an opening of 36 in or more between the wings: a second way in, with a check")
og = L.plan_all(L.Config(shape="L", offset=20.0))
check(any(tuple(c.keys) == ("gap",) and c.severity == "fail" for c in R.check_all(og)), "an opening under 36 in between the wings fails")
isl = L.plan_all(L.Config(shape="island", drive="back"))[0].sp
check(isl.of("back_panel") and not isl.bays_of("dt") and isl.ceiling_box[2] == -C.ROUTE_BEHIND and
      any(z.y1 <= 0.0 for z in isl.zones) and isl.of("end_panel"), "island: a finished back, a route behind, no drive-through, the end closed")
check(len(L.plan_all(L.Config())) == 1 and L.plan_all(L.Config())[0].sp.L == L.plan(L.Config()).L, "straight: one wing, as before")
sl = sp.of("slat")
check(sl and not sp.of("novelty") and all(abs(p.d - 12.75) < EPS for p in sl), "default: 12 in open shelves on slatwall beside the tobacco")
units_ = L.plan(L.Config(back_shelf="case"))
check(units_.of("novelty") and not units_.of("slat"), "shelving units instead of slatwall, when chosen")
lt = sp.of("shelf_light")
check(len(lt) == len(sp.of("tobacco", "slat")) and all(abs(p.z0 - cfg.back_h) < EPS for p in lt), "default: a light valance over each section of shelving")
lc = [c for c in R.circuits(sp) if c.kind == "light" and c.members[0].key == "shelf_light"]
check(len(lc) == 1 and len(lc[0].members) == len(lt) and abs(lc[0].va - sum(p.w for p in lt) / 12.0 * C.LIGHT_W_FT) < 0.01 and lc[0].breaker == 20,
      "shelf lights: one lighting circuit for all of them, 4 W a foot")
dark = L.plan(L.Config(shelf_light=False))
check(not dark.of("shelf_light") and not [c for c in R.circuits(dark) if c.kind == "light" and c.members[0].key == "shelf_light"] and any("shelf lighting" in c.text for c in warns(dark)),
      "no shelf lights: no lighting circuit, and a check to look at")
check(all(p.z1 <= cfg.back_h + EPS and p.z0 >= cfg.back_base_h for p in sp.of("tobacco", "novelty", "slat")),
      "default: the shelving stands on the back bar, up to the height asked")
check(R.tobacco_facings(sp) == 3 * 20 * 6, "default: 3 sections, 20 facings wide, 6 shelves under the header")
check(R.queue_people(sp) == 2, "default: 72 in in front holds 2 in line with a 36 in way past")
check(len([c for c in R.circuits(sp) if c.kind == "plug"]) == 3 and len(sp.of("recept")) == 3, "default: a circuit for each register and the lottery terminal")
check(R.report(sp) and R.schedule(sp), "default: report and schedule are produced")
zs = [z for z in sp.zones if z.kind == "ada"]
check(len(zs) == 1 and abs((zs[0].x1 - zs[0].x0) - 48.0) < EPS and abs((zs[0].y1 - zs[0].y0) - 30.0) < EPS and
      zs[0].x0 <= ada[0].x <= zs[0].x1 and abs(zs[0].y0 - cfg.yf) < EPS,
      "default: a 30 x 48 clear floor space alongside the accessible portion")

# ---------------------------------------------------------------------------------------------------------------------
# Choices
# ---------------------------------------------------------------------------------------------------------------------
a = L.plan(L.Config(auto=False))
b = L.plan(L.Config(auto=False, gate_end="left"))
check(a.L == b.L and [s.kind for s in a.segs] == [s.kind for s in sorted(b.segs, key=lambda s: -s.x0)] and
      all(abs(p.x - (a.L - q.x)) < EPS for p, q in zip(a.parts, b.parts)), "gate at the left: the mirror image")

hi = L.plan(L.Config(auto=False, counter_h=42.0, food="service"))
check(sorted(set(s.h for s in hi.segs if s.ada)) == [36.0] and len([s for s in hi.segs if s.ada]) == 2,
      "a 42 in counter: the sales and the pickup portions are lowered to 36 in")
check(len([t for t in hi.tops if t.row == "front"]) >= 3 and all(
    abs(b.h - (36.0 - 1.5)) < EPS for b in hi.bases if b.row == "front" and any(
        s.ada and s.x0 <= b.x0 and b.x1 <= s.x1 for s in hi.segs)), "a 42 in counter: lower tops on lower bases")
check(hi.bays_of("sink") and not [c for c in fails(hi)], "food service: a hand sink in the back bar, nothing fails")
case = L.plan(L.Config(auto=False, food="case"))
check(not case.bays_of("sink") and any(u"hand sink" in c.text for c in warns(case)),
      "a heated case alone: no hand sink, and a warning says so")
check(len(case.of("food_case")) == 1 and case.of("food_case")[0].x < case.of("pos")[0].x,
      "the food is at the closed end, before the registers")

dtb = L.plan(L.Config(auto=False, drive="back"))
bay = dtb.bays_of("dt")[0]
check(bay.x0 == 0.0 and not [p for p in dtb.of("tobacco", "novelty", "slat") if p.x0 < bay.x1 - EPS and bay.x0 < p.x1 - EPS],
      "drive-through behind: its bay is at the closed end, no shelving over it")
w = dtb.of("dt_window")[0]
check(bay.x0 <= w.x0 and w.x1 <= bay.x1 and w.y1 <= 0.0 and w.z0 == dtb.cfg.dt_sill, "drive-through behind: the window is in the wall, in its bay")
dte = L.plan(L.Config(auto=False, drive="end", closed_end="panel"))
w = dte.of("dt_window")[0]
check(w.face == "+x" and w.x1 <= 0.0 and dte.cfg.ya < w.y < dte.cfg.yc and not dte.of("end_panel"),
      "drive-through at the end: the window is in the end wall, at the aisle; no end panel")
check(len(dte.of("dt_pos")) == 1 and len(R.circuits(dte)) == len(R.circuits(a)) + 1, "drive-through: its own register and circuit")
cs_ = R.circuits(L.plan(L.sized(L.Config(store_sf=3400.0, food="service", drive="back"))))
check(all(c.volts == 120 and c.poles == 1 and c.breaker == 20 and len(c.members) == 1 and c.members[0].key == "recept" and c.members[0].of is c.item for c in cs_ if c.kind == "plug"), "circuits: each 120 V 1-pole on a 20 A breaker, from the receptacle of what it feeds")
check(sorted(s for c in cs_ for s in c.slots) == list(range(1, len(cs_) + 1)) and len([c for c in cs_ if c.kind == "plug"]) == 6, "circuits: numbered as they fill a panel, one space each")
check(all(c.amps * 1.25 <= 20.0 for c in cs_), "circuits: no load over 80 % of its breaker")
dtl = L.plan(L.Config(auto=False, drive="end", gate_end="left"))
check(dtl.of("dt_window")[0].face == "-x" and dtl.of("dt_window")[0].x0 >= dtl.L - EPS, "drive-through at the end, mirrored: at the right end")

panel = L.plan(L.Config(auto=False, closed_end="panel"))
check(len(panel.of("end_panel")) == 1 and panel.of("end_panel")[0].w == panel.cfg.aisle, "closed end: a panel across the aisle")
nogate = L.plan(L.Config(auto=False, gate=False))
check(not nogate.segs_of("gate") and nogate.counter_len == nogate.L and any(u"No gate" in c.text for c in warns(nogate)),
      "no gate: the counter runs the length, and a warning says how the staff get in")
nolot = L.plan(L.Config(auto=False, lottery_bins=0))
check(not nolot.of("lotto_term", "lotto_bins") and not R.r_lottery(nolot), "no lottery: no terminal, no check about it")
cab = L.plan(L.Config(auto=False, under_set="cabinet", under_lotto="cabinet", under_disp="cabinet"))
check(not [b for b in cab.bases if b.kind == "showcase"], "closed cabinets: no showcase")

long_ = L.plan(L.Config(auto=False, length=30 * 12.0))
check(long_.L == 360.0 and max(s.w for s in long_.segs_of("display")) > C.DISPLAY_W and not fails(long_),
      "a longer run: the counter fills it, the rest is display space")
check(len(long_.of("impulse")) > len(a.of("impulse")), "a longer run: more display racks on it")
short = L.plan(L.Config(auto=False, length=10 * 12.0))
check(short.L == short.need and any(u"takes" in c.text for c in fails(short)), "a run too short: a check fails and says what it takes")
many = L.plan(L.Config(auto=False, n_reg=1, lottery_bins=0, n_tobacco=6))
check(many.L >= 6 * 48.0 and any(u"back bar sets the length" in c.text for c in R.check(many)),
      "more tobacco than counter: the back bar sets the length")

check(any(c.severity == "fail" for c in R.r_staff(L.plan(L.Config(auto=False, aisle=30.0)))), "a 30 in aisle fails")
check(any(c.severity == "warn" for c in R.r_staff(L.plan(L.Config(auto=False, aisle=42.0)))), "two registers on a 42 in aisle: a warning")
check(not [c for c in R.r_staff(L.plan(L.Config(auto=False, aisle=48.0))) if c.severity in ("fail", "warn")], "two registers on a 48 in aisle pass")
check(any(c.severity == "fail" for c in R.r_customers(L.plan(L.Config(auto=False, queue=30.0)))), "30 in in front fails")
check(any(c.severity == "warn" for c in R.r_customers(L.plan(L.Config(auto=False, queue=48.0)))), "48 in in front: a warning")
check(any(c.severity == "fail" for c in R.r_staff(L.plan(L.Config(auto=False, gate_w=30.0)))), "a 30 in gate leaves under 32 in clear: fails")
check(any(c.severity == "warn" for c in R.r_size(L.plan(L.Config(auto=False, store_sf=4500.0)))), "2 registers in a 4,500 sq ft store: a warning")
check(any(c.severity == "warn" and u"stool" in c.text for c in R.r_staff(L.plan(L.Config(auto=False, back_h=96.0)))),
      "shelving to 96 in: a warning about reach")

s2 = L.sized(L.Config(store_sf=3400.0, n_reg=1, food="service", drive="back"))
check(s2.n_reg == 3 and s2.food == "service" and s2.drive == "back", "sizing sets the counts and keeps the choices")

# ---------------------------------------------------------------------------------------------------------------------
# Arranging the front counter by hand (arrange.py)
# ---------------------------------------------------------------------------------------------------------------------
base = L.sized(L.Config(store_sf=3400.0, food="service"))
auto_order = L.block_order(base)
check(auto_order == ["food", "reg1", "lottery", "reg2", "disp2", "reg3", "disp3"], "blocks: food, each register, the lottery, the displays")
sp0 = L.plan(base)
check(all(g.blk for g in sp0.segs if g.kind != "gate") and sp0.segs_of("gate")[0].blk is None, "every piece but the gate belongs to a block")
r = AR.move(base, "lottery", 1)
check(r.ok and L.block_order(r.cfg) == ["food", "reg1", "reg2", "lottery", "disp2", "reg3", "disp3"] and r.sel == "lottery", "a move changes places with the neighbour and keeps the selection")
check(base.order is None, "a move leaves the design it started from alone (Undo)")
spm = L.plan(r.cfg)
kinds = [g.kind for g in spm.segs]
check(kinds == ["food", "pickup", "pos", "landing", "pos", "landing", "lottery", "display", "pos", "landing", "display", "gate"], "tied pieces move as one: a register keeps its set-down counter, the food case its pickup")
check(not geometry(spm) and not families(spm) and not fails(spm), "the moved counter plans without a fault or a failing check")
check(abs(spm.L - sp0.L) < EPS, "a move does not change the length")
r = AR.move(base, "food", -1)
check(not r.ok and r.text, "a move past the closed end is refused, with the reason")
r = AR.move(base, "disp3", 1)
check(not r.ok and "gate" in r.text, "a move past the gate is refused: the gate keeps its end")
left = base.copy(gate_end="left")
r = AR.move(left, "lottery", -1)
check(r.ok and L.block_order(r.cfg).index("lottery") == 3, "with the gate on the left the arrows follow the drawing")
spl = L.plan(r.cfg)
xs = dict((g.blk, g.x0) for g in spl.segs if g.kind in ("lottery", "food"))
before = dict((g.blk, g.x0) for g in L.plan(left).segs if g.kind in ("lottery", "food"))
check(xs["lottery"] < before["lottery"], "... and the piece moved to the left in the drawing")
r = AR.remove(base, "disp2")
check(r.ok and "disp2" not in L.block_order(r.cfg) and r.cfg.auto, "Take out removes a display space")
spr = L.plan(r.cfg)
check(spr.L <= sp0.L + EPS and not geometry(spr) and not families(spr) and not fails(spr), "... and the counter is no longer than before, without a fault")
r = AR.remove(base, "lottery")
check(r.ok and r.cfg.lottery_bins == 0 and not r.cfg.auto and not L.plan(r.cfg).segs_of("lottery"), "Take out the lottery: no dispensers, and the counts are the designer's")
r = AR.remove(base, "food")
check(r.ok and r.cfg.food == "none" and not L.plan(r.cfg).segs_of("food", "pickup"), "Take out the food case takes the pickup counter with it")
r = AR.remove(base, "reg3")
check(r.ok and r.cfg.n_reg == 2 and not r.cfg.auto, "Take out a register: one fewer")
one = L.sized(L.Config(store_sf=600.0))
r = AR.remove(one, "reg1")
check(not r.ok and r.text, "the last register cannot be taken out, and it says why")
moved = AR.move(base, "lottery", 1).cfg
r = AR.auto(AR.remove(moved, "disp2").cfg)
check(r.ok and L.block_order(r.cfg) == auto_order, "Arrange for me: the automatic order, every display space back")
check(not AR.auto(base).ok, "Arrange for me on an automatic counter says it is already so")
stale = base.copy(order=["ghost", "lottery", "reg1"])
check(L.block_order(stale)[:2] == ["lottery", "reg1"] and len(L.block_order(stale)) == len(auto_order), "an order naming what is gone still plans: the rest follows in the automatic order")
n = 0
for area, food, gend in itertools.product((600.0, 2500.0, 3400.0, 6000.0), [k for k, _ in C.FOODS], [k for k, _ in C.GATE_ENDS]):
    c0 = L.sized(L.Config(store_sf=area, food=food, gate_end=gend))
    blocks = L.block_order(c0)
    for blk in blocks:
        for d in (-1, 1):
            c, k = c0, 0
            while k < len(blocks):                # walk it to the end, one step at a time
                r = AR.move(c, blk, d)
                if not r.ok:
                    break
                c, k = r.cfg, k + 1
                sp = L.plan(c)
                n += 1
                for b in geometry(sp) + families(sp) + [f.text for f in fails(sp)]:
                    check(False, "%s %s moved %d: %s" % ((area, food, gend), blk, d, b))
check(n > 100, "%d hand-arranged counters planned, each without a geometry fault or a failing check" % n)
check(AR.describe(sp0, "reg1") and AR.describe(sp0, "nothing") == u"", "the selected piece is described for the status bar")

# ---------------------------------------------------------------------------------------------------------------------
# Every combination of the main choices plans without a geometry fault
# ---------------------------------------------------------------------------------------------------------------------
n = 0
for area, food, drive, end, gate, gend, base, h in itertools.product(
        (600.0, 1200.0, 2000.0, 2500.0, 3400.0, 4500.0, 6000.0), [k for k, _ in C.FOODS], [k for k, _ in C.DRIVES],
        [k for k, _ in C.ENDS], (True, False), [k for k, _ in C.GATE_ENDS], [k for k, _ in C.BASES], (34.0, 36.0, 42.0)):
    cfg = L.sized(L.Config(store_sf=area, food=food, drive=drive, closed_end=end, gate=gate, gate_end=gend,
                           under_set=base, under_lotto=base, under_disp=base, ledge=h != 34.0,
                           counter_h=h, lighting=C.LIGHTINGS[n % 3][0], glazing=n % 2 == 0, cameras=n % 5 != 0,
                           ceiling=n % 7 != 0, shape=C.SHAPES[n % 4][0], offset=(0.0, 0.0, 42.0)[n % 3]))
    ws = L.plan_all(cfg)
    n += 1
    for b in [f for w in ws for f in geometry(w.sp) + families(w.sp)] + between(ws):
        check(False, "%s: %s" % ((area, food, drive, end, gate, gend, base, h, cfg.shape), b))
    bad_ = [c for c in R.check_all(ws) if c.severity == "fail"]
    if bad_:
        check(False, "%s: %s" % ((area, food, drive, end, gate, gend, base, h, cfg.shape), bad_[0].text))
check(n == 7 * 3 * 3 * 2 * 2 * 2 * len(C.BASES) * 3, "%d combinations planned, each without a geometry fault or a failing check" % n)

# ---------------------------------------------------------------------------------------------------------------------
# Source hygiene: IronPython 2.7 reads these files, keep them ASCII
# ---------------------------------------------------------------------------------------------------------------------
pkg = os.path.join(LIB_DIR, "counterspace")
for name in sorted(os.listdir(pkg)):
    if name.endswith(".py"):
        data = io.open(os.path.join(pkg, name), "rb").read()
        check(all(b < 128 for b in bytearray(data)), "%s is ASCII" % name)

print("")
print("%d failure(s)" % len(FAILS))
sys.exit(1 if FAILS else 0)
