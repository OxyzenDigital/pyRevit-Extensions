# -*- coding: utf-8 -*-
"""Drain-waste-vent (DWV) network planner for a row of restrooms. Pure Python (inches), CPython-testable.

Row coordinates: a along the row (the wet-wall line), p perpendicular (+p into the rooms), z up from
the finished floor (z = 0). The drain main runs under the slab directly below the wet wall at p_main.

Scheme (IPC 2024; section numbers unchanged from 2021):
  * Every fixture drain ends in its own riser in the wall chase. The fixture drain (trap arm) enters
    the riser through a sanitary tee - allowed for horizontal-to-vertical (Table 706.3). Above the tee
    the riser is the fixture's individual dry vent (909 / 910); below it the riser drops to the main.
  * A riser over the main joins it with a combination wye and 1/8 bend in the vertical plane; a riser
    in a side wall drops to a horizontal drain under the slab that joins the main with a wye and
    1/8 bend in plan. Wyes are required for vertical-to-horizontal and horizontal-to-horizontal
    changes of direction (Table 706.3).
  * Main sloped toward the building-sewer connection (Table 704.1), sized for the total DFU
    (Table 710.1(2)), never reduced in the direction of flow (704.2).
  * Cleanouts: upper end of the main (708.1), and near the building drain / building sewer junction.
  * Individual vents rise to a vent header above the ceiling, 6" min above the flood rim of the
    highest fixture (905.4), graded to drip back (905.2); one vent riser to the building vent / VTR,
    sized by Table 906.1.
"""

import math

C45 = math.cos(math.radians(45.0))

# IPC Table 704.1: minimum slope of horizontal drainage pipe (inch per foot)
SLOPE_MIN = [(2.5, 0.25), (6.0, 0.125), (99.0, 0.0625)]

# IPC Table 909.1: maximum distance of fixture trap from vent (trap arm), inches
TRAP_ARM = [(1.25, 60.0), (1.5, 72.0), (2.0, 96.0), (3.0, 144.0), (4.0, 192.0)]

# IPC Table 710.1(2): horizontal fixture branch, max DFU per size
BRANCH_DFU = [(1.5, 3), (2.0, 6), (2.5, 12), (3.0, 20), (4.0, 160), (5.0, 360), (6.0, 620)]
MAX_WC_ON_3IN = 2                   # design rule: not more than two water closets on a 3" branch

# IPC Table 906.1: (soil / waste stack size, max DFU, {vent size: max developed length ft})
VENT_TABLE = [
    (1.5, 8, {1.25: 50, 1.5: 150}),
    (1.5, 10, {1.25: 30, 1.5: 100}),
    (2.0, 12, {1.25: 30, 1.5: 75, 2.0: 200}),
    (2.0, 20, {1.25: 26, 1.5: 50, 2.0: 150}),
    (2.5, 42, {1.5: 30, 2.0: 100, 2.5: 300}),
    (3.0, 10, {1.5: 42, 2.0: 150, 2.5: 360, 3.0: 1040}),
    (3.0, 21, {1.5: 32, 2.0: 110, 2.5: 270, 3.0: 810}),
    (3.0, 53, {1.5: 27, 2.0: 94, 2.5: 230, 3.0: 680}),
    (3.0, 102, {1.5: 25, 2.0: 86, 2.5: 210, 3.0: 620}),
    (4.0, 43, {2.0: 35, 2.5: 85, 3.0: 250, 4.0: 980}),
    (4.0, 140, {2.0: 27, 2.5: 65, 3.0: 200, 4.0: 750}),
    (4.0, 320, {2.0: 23, 2.5: 55, 3.0: 170, 4.0: 640}),
    (4.0, 540, {2.0: 21, 2.5: 50, 3.0: 150, 4.0: 580}),
]
PIPE_SIZES = [1.25, 1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0]


class Check(object):
    def __init__(self, ok, ref, text, severity="fail"):
        self.ok = bool(ok)
        self.ref = ref
        self.text = text
        self.severity = "ok" if ok else severity


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------
def min_slope(size):
    for s, v in SLOPE_MIN:
        if size <= s + 1e-9:
            return v
    return SLOPE_MIN[-1][1]


def trap_arm_max(size):
    for s, v in TRAP_ARM:
        if size <= s + 1e-9:
            return v
    return TRAP_ARM[-1][1]


def main_size(dfu, wcs, min_size=2.0):
    size = None
    for s, cap in BRANCH_DFU:
        if s >= min_size - 1e-9 and dfu <= cap:
            size = s
            break
    size = size or BRANCH_DFU[-1][0]
    if wcs:
        size = max(size, 3.0)
    if wcs > MAX_WC_ON_3IN:
        size = max(size, 4.0)
    return size


def half_size(drain):
    """IPC 906.2: vent not less than one-half the drain served, 1-1/4" min."""
    for s in PIPE_SIZES:
        if s >= drain / 2.0 - 1e-9 and s >= 1.25:
            return s
    return PIPE_SIZES[-1]


def vent_size_906(drain, dfu, length_ft):
    """Smallest vent (Table 906.1) for a stack `drain` with `dfu` and developed length; None if beyond."""
    rows = [r for r in VENT_TABLE if r[0] >= drain - 1e-9 and dfu <= r[1]]
    rows.sort(key=lambda r: (r[0], r[1]))
    if not rows:
        return None
    lens = rows[0][2]
    for v in sorted(lens):
        if v >= half_size(drain) - 1e-9 and lens[v] >= length_ft - 1e-9:
            return v
    return None


# ---------------------------------------------------------------------------
# Fitting geometry (mirrors the generated ODI wye; Revit trims pipes at bends / tees itself)
# ---------------------------------------------------------------------------
def wye_l1(nd):
    return 1.1 * nd + 0.5


def wye_l2(nd):
    return 0.6 * nd + 0.5


def wye_l3(nd):
    return 1.3 * nd + 0.5


def branch_pipe(nd):
    """Straight pipe between the wye branch and the bend after it (Revit's DWV bends + a 1/2" stub)."""
    return _bend_room(nd) + 0.5


def tee_reach(nd):
    """Centre of a sanitary tee to the end of its branch hub (Revit's DWV tee families), inches."""
    return 1.25 * nd + 0.6


def min_arm(nd):
    """Shortest horizontal trap arm from the fixture outlet to the riser centre that still leaves a pipe."""
    return tee_reach(nd) + 1.0


def tee_gap(nd):
    """Vertical room a riser needs between the sanitary tee and the bend at its foot."""
    return 2.5 * nd + 1.0


# ---------------------------------------------------------------------------
# Small vector helpers on (a, p, z) tuples
# ---------------------------------------------------------------------------
def _add(u, v):
    return (u[0] + v[0], u[1] + v[1], u[2] + v[2])


def _mul(u, k):
    return (u[0] * k, u[1] * k, u[2] * k)


def _dot(u, v):
    return u[0] * v[0] + u[1] * v[1] + u[2] * v[2]


def _norm(u):
    n = math.sqrt(_dot(u, u))
    return (u[0] / n, u[1] / n, u[2] / n)


def _dist(u, v):
    return math.sqrt(_dot(_add(u, _mul(v, -1.0)), _add(u, _mul(v, -1.0))))


# ---------------------------------------------------------------------------
# Planner
# ---------------------------------------------------------------------------
class Options(object):
    def __init__(self, **kw):
        self.p_main = float(kw.get("p_main", -2.5))      # main / wet-wall chase line
        self.a_lo = float(kw.get("a_lo", 0.0))           # row extent along a (base-wall faces)
        self.a_hi = float(kw.get("a_hi", 100.0))
        self.outlet = kw.get("outlet", "hi")             # end of the row the drain leaves from
        self.invert = kw.get("invert", None)             # sewer invert below floor at the outlet (in); None: auto
        self.slope = float(kw.get("slope", 0.25))        # main slope, in/ft
        self.arm_slope = float(kw.get("arm_slope", 0.25))
        self.cover = float(kw.get("cover", 6.0))         # top of pipe below finished floor, min
        self.ceiling_h = float(kw.get("ceiling_h", 96.0))
        self.header_above = float(kw.get("header_above", 12.0))
        self.vent_slope = float(kw.get("vent_slope", 0.125))
        self.vent_run_ft = float(kw.get("vent_run_ft", 25.0))   # header end -> VTR / building vent
        self.ext = float(kw.get("ext", 18.0))            # main past the end of the row
        self.co_height = float(kw.get("co_height", 0.0)) # cleanout plug elevation (0 = floor)


def _sign(x):
    return 1.0 if x >= 0.0 else -1.0


def _bend_room(nd):
    """Run a 1/4 bend takes from its centre point (with a short stub), inches."""
    return 1.2 * nd + 1.0


def _bend45_room(nd):
    """Run a 1/8 bend takes from its centre point (with a short stub), inches."""
    return 0.6 * nd + 1.0


def plan(fixtures, opt):
    """fixtures: list of dicts
         key, room, kind ('floor' WC / 'wall' lav, urinal, wall-hung WC / 'fd' floor drain),
         side (True: riser in a side wall), out (a, p, z) fixture outlet, stack (a, p) riser line,
         drain, vent, dfu, rim (flood-level rim height), wc (bool)
    Returns a plan dict with sizes, every point the builder needs, and checks.

    Risers over the main ("vertical" joins) drop into it through a wye in the vertical plane. Risers in a
    side wall share a "line": one horizontal drain under the slab along the wall, leaving the main through
    a wye in plan; every riser but the farthest drops into the line through its own wye, the farthest ends
    the line with a bend. Their vents share a vent line back to the header the same way."""
    ch = []
    res = {"checks": ch, "fixtures": [], "lines": [], "main_wyes": [], "ok": True}
    if not fixtures:
        ch.append(Check(False, "IPC 7", u"No fixtures with a sanitary connector found", "warn"))
        return res
    f = 1.0 if opt.outlet == "hi" else -1.0
    sr = opt.slope / 12.0
    sl = opt.arm_slope / 12.0
    dfu = sum(x["dfu"] for x in fixtures)
    fixtures = [dict(x) for x in fixtures]
    # A wall-hung fixture's riser stands in the wall behind it; the tee's branch hub needs room. When the
    # wall centre is closer than that, the riser moves deeper into the wall (and the wall must take it).
    # back-to-back pairs (risers within 3"), decided on the risers as found, before any is moved
    paired = set()
    for i, x in enumerate(fixtures):
        for j in range(i + 1, len(fixtures)):
            y = fixtures[j]
            if j not in paired and i not in paired and                     math.hypot(x["stack"][0] - y["stack"][0], x["stack"][1] - y["stack"][1]) < 3.0:
                paired.update((i, j))
                break
    deep = []
    for i, x in enumerate(fixtures):
        if x["kind"] != "wall" or i in paired:
            continue
        out, st = x["out"], x["stack"]
        hl = math.hypot(st[0] - out[0], st[1] - out[1])
        need = min_arm(x["drain"])
        if 1e-6 < hl < need:
            k = need / hl
            x["stack"] = (out[0] + (st[0] - out[0]) * k, out[1] + (st[1] - out[1]) * k)
            deep.append(u'{0} {1:.1f}"'.format(x["key"], need - hl))
        x["side"] = abs(x["stack"][1] - opt.p_main) > 3.0
    # risers in one side wall line up (they share a drain line under the slab)
    sw = [x for x in fixtures if x["side"] and x["kind"] == "wall"]
    for x in sw:
        dx = _sign(x["stack"][0] - x["out"][0])
        mates = [y for y in sw if abs(y["stack"][0] - x["stack"][0]) < 4.0
                 and _sign(y["stack"][0] - y["out"][0]) == dx]
        a_deep = max(y["stack"][0] * dx for y in mates) * dx
        for y in mates:
            y["stack"] = (a_deep, y["stack"][1])
    if deep:
        ch.append(Check(False, "Layout", u"Riser set deeper than the wall centre for the trap arm and tee: " +
                        u", ".join(deep) + u" - check the wall cavity takes the pipe (2x6 or furred wet wall)",
                        "warn"))
    wcs = sum(1 for x in fixtures if x.get("wc"))
    m = main_size(dfu, wcs, max(2.0, max(x["drain"] for x in fixtures)))
    res.update({"main": m, "dfu": dfu, "wcs": wcs, "f": f})
    ch.append(Check(True, "IPC 710.1(2)", u'Drain main {0:g}": {1} DFU{2}'.format(
        m, dfu, u", {0} WC".format(wcs) if wcs else u"")))
    ms = min_slope(m)
    ch.append(Check(opt.slope >= ms - 1e-9, "IPC 704.1", u'Main slope {0:g}"/ft ({1:g}"/ft min for {2:g}")'.format(
        opt.slope, ms, m)))

    r = _norm((f, 0.0, -sr))
    up = (0.0, 0.0, 1.0)
    yv = _norm(_add(up, _mul(r, -_dot(up, r))))
    side = (0.0, 1.0, 0.0)
    d_up = _norm(_add(_mul(r, -C45), _mul(yv, C45)))
    d_side = _norm(_add(_mul(r, -C45), _mul(side, C45)))
    res.update({"r": r, "yv": yv, "side": side})

    a_out = (opt.a_hi + opt.ext) if f > 0 else (opt.a_lo - opt.ext)

    def dist_up(a):                 # distance upstream of the outlet along the row
        return (a_out - a) * f

    # Every elevation is z = off - invert, with off independent of the (unknown) invert. Collect
    # requirements "invert >= x", then place.
    reqs = []
    L3 = wye_l3(m)

    def off_main(a):
        return m / 2.0 + sr * dist_up(a)

    # Fixtures whose risers coincide (back-to-back across a partition) share one riser: their drains
    # meet it at one level through a double sanitary tee - a common vent (IPC 908.2). Not for two
    # water closets (Table 706.3 note).
    groups = []
    for fx in fixtures:
        for g in groups:
            sa, sp = g[0]["stack"]
            if math.hypot(fx["stack"][0] - sa, fx["stack"][1] - sp) < 3.0 and len(g) < 2:
                g.append(fx)
                break
        else:
            groups.append([fx])
    items = []
    for grp in groups:
        a_s = sum(x["stack"][0] for x in grp) / len(grp)
        p_s = sum(x["stack"][1] for x in grp) / len(grp)
        nd = max(x["drain"] for x in grp)
        arms = []
        for fx in grp:
            out = fx["out"]
            hl = math.hypot(a_s - out[0], p_s - out[1])
            if fx["kind"] in ("floor", "fd"):
                zk = -(opt.cover + fx["drain"] / 2.0)
                if fx["kind"] == "fd":
                    zk = min(zk, out[2] - 4.0)              # trap below the drain body
                arms.append({"fx": fx, "K": (out[0], out[1], zk), "top": zk, "hl": hl,
                             "vert": abs(out[2] - zk)})
            else:
                arms.append({"fx": fx, "K": None, "top": out[2], "hl": hl, "vert": 0.0})
        tz = min(a["top"] - sl * a["hl"] for a in arms)
        for a in arms:
            a["T"] = (a_s, p_s, tz)
            a["len"] = a["vert"] + a["hl"]
            a["fall"] = a["top"] - tz
        it = {"fx": grp[0], "members": grp, "arms": arms, "nd": nd, "T": (a_s, p_s, tz), "stack": (a_s, p_s),
              "side": bool(grp[0].get("side")), "shared": len(grp) > 1, "dfu": sum(x["dfu"] for x in grp),
              "wcs": sum(1 for x in grp if x.get("wc"))}
        if len(grp) > 1:
            short = [a for a in arms if a["fx"]["kind"] == "wall" and a["hl"] < min_arm(a["fx"]["drain"]) - 1e-6]
            if short:
                gap = sum(a["hl"] for a in arms)
                need_gap = sum(min_arm(a["fx"]["drain"]) for a in arms)
                it["tight"] = True
                ch.append(Check(False, "Layout", u'{0}: back to back with {1:.1f}" between the fixture outlets - the double '
                                                 u'fixture fitting needs {2:.1f}" (2x6 or wider chase / carrier wall)'.format(
                                                     u" + ".join(x["key"] for x in grp), gap, need_gap)))
            ch.append(Check(it["wcs"] < 2, "IPC 706.3 / 908.2",
                            u"{0}: back-to-back on one riser through a double sanitary tee (common vent){1}".format(
                                u" + ".join(x["key"] for x in grp),
                                u"" if it["wcs"] < 2 else u" - not allowed for water closets")))
        items.append(it)

    # ---- risers over the main: wye in the vertical plane ------------------------------------------
    mains = []
    for it in items:
        if it["side"]:
            continue
        nd = it["nd"]
        Lt = L3 + branch_pipe(nd)
        wa = it["stack"][0] - d_up[0] * Lt
        it.update({"d": d_up, "Lt": Lt, "wa": wa, "join": "vertical"})
        reqs.append(off_main(wa) + d_up[2] * Lt - it["T"][2] + tee_gap(nd))
        mains.append({"kind": "riser", "wa": wa, "d": d_up, "Lt": Lt, "nd": nd, "ref": it, "key": it["fx"]["key"]})

    # ---- risers in side walls: lines under the slab ------------------------------------------------
    lines = []
    for it in sorted([x for x in items if x["side"]], key=lambda x: abs(x["stack"][1] - opt.p_main)):
        s_ = _sign(it["stack"][1] - opt.p_main)
        for ln in lines:
            if abs(ln["a"] - it["stack"][0]) < 4.0 and ln["s"] == s_:
                ln["members"].append(it)
                break
        else:
            lines.append({"a": it["stack"][0], "s": s_, "members": [it]})
    for ln in lines:
        mem = ln["members"]
        a_L, s_ = ln["a"], ln["s"]
        mL = main_size(sum(x["dfu"] for x in mem), sum(x["wcs"] for x in mem), max(x["nd"] for x in mem))
        mL = min(mL, m)
        Lt0 = L3 + branch_pipe(mL)
        wa = a_L - d_side[0] * Lt0
        rL = _norm((0.0, -s_, -sl))
        yvL = _norm(_add(up, _mul(rL, -_dot(up, rL))))
        dL = _norm(_add(_mul(rL, -C45), _mul(yvL, C45)))
        p_B0 = opt.p_main + d_side[1] * Lt0
        off_B0 = off_main(wa) + d_side[2] * Lt0

        def off_line(p, off_B0=off_B0, p_B0=p_B0):
            return off_B0 + sl * abs(p - p_B0)
        ln.update({"m": mL, "Lt0": Lt0, "wa": wa, "d": d_side, "rL": rL, "yvL": yvL, "dL": dL, "p_B0": p_B0})
        L3L = wye_l3(mL)
        for k, it in enumerate(mem):
            it["a_line"] = a_L
            it["line"] = ln
            p_s = it["stack"][1]
            if k < len(mem) - 1:
                Lt = L3L + branch_pipe(it["nd"])
                p_w = p_s - dL[1] * Lt
                it.update({"join": "line", "Lt": Lt, "p_w": p_w, "d": dL})
                reqs.append(off_line(p_w) + dL[2] * Lt - it["T"][2] + tee_gap(it["nd"]))
            else:
                it.update({"join": "line_end"})
                reqs.append(off_line(p_s) - it["T"][2] + tee_gap(it["nd"]))
                reqs.append(off_line(p_s) + mL / 2.0 + opt.cover)
        mains.append({"kind": "line", "wa": wa, "d": d_side, "Lt": Lt0, "nd": mL, "ref": ln,
                      "key": u"+".join(x["fx"]["key"] for x in mem)})
    res["lines"] = lines

    # ---- wyes on the main in flow order, cleanout wye near the building sewer -----------------------
    mains.sort(key=lambda w: w["wa"] * f)
    end_face = opt.a_hi if f > 0 else opt.a_lo
    co_d = d_up
    co_lt = L3 + branch_pipe(m)
    last = mains[-1]["wa"] if mains else end_face
    co_wa = max((end_face + f * 6.0) * f, (last + f * (wye_l2(m) + wye_l1(m) + 2.0)) * f) * f
    a_out = (max(a_out * f, (co_wa + f * (wye_l2(m) + 6.0)) * f)) * f
    # upper end (cleanout riser): upstream of the first wye and 6" clear of every riser
    if mains:
        s_up = min(min(w["wa"] * f - (wye_l1(m) + 6.0) for w in mains),
                   min(it["stack"][0] * f - 6.0 - it["nd"] for it in items))
        a_up = s_up * f
    else:
        a_up = co_wa - f * 12.0
    res.update({"a_out": a_out, "a_up": a_up, "co_wa": co_wa, "co_d": co_d, "co_lt": co_lt})
    reqs.append(m + sr * dist_up(a_up) + opt.cover)
    need = math.ceil(max(reqs))
    res["invert_needed"] = need
    inv = float(opt.invert) if opt.invert else need
    res["invert"] = inv
    ok_inv = inv >= need - 1e-6
    ch.append(Check(ok_inv, "IPC 704 / 708",
                    u'Sewer invert at the connection {0:g}" below floor{1}'.format(
                        inv, u"" if ok_inv else u' - too shallow: the drain needs {0:g}" min'.format(need))))
    z_out = -inv + m / 2.0

    def zc(a):
        return z_out + sr * dist_up(a)
    res["z_out"] = z_out
    res["zc"] = zc

    # spacing of wyes on the main
    spacing_bad = []
    prev = None
    for w in mains + [{"wa": co_wa, "key": "cleanout"}]:
        if prev is not None and (w["wa"] - prev["wa"]) * f < wye_l2(m) + wye_l1(m) + 1.0 - 1e-6:
            spacing_bad.append(u"{0} / {1}".format(prev["key"], w["key"]))
        prev = w

    # points on the main
    for w in mains:
        w["W"] = (w["wa"], opt.p_main, zc(w["wa"]))
        w["B"] = _add(w["W"], _mul(w["d"], w["Lt"]))
        w["C3"] = _add(w["W"], _mul(w["d"], L3))
        if w["kind"] == "riser":
            it = w["ref"]
            it.update({"W": w["W"], "B": w["B"], "C3": w["C3"]})
    # points on the lines
    for ln in lines:
        w = [x for x in mains if x["ref"] is ln][0]
        B0 = w["B"]
        ln.update({"W": w["W"], "B0": B0})
        zB0 = B0[2]

        def zl(p, zB0=zB0, p_B0=ln["p_B0"]):
            return zB0 + sl * abs(p - p_B0)
        mL = ln["m"]
        pos = [ln["p_B0"]]
        room = [_bend45_room(mL)]
        for it in ln["members"]:
            p_s = it["stack"][1]
            if it["join"] == "line":
                LW = (ln["a"], it["p_w"], zl(it["p_w"]))
                it["LW"] = LW
                it["B"] = _add(LW, _mul(it["d"], it["Lt"]))
                it["C3"] = _add(LW, _mul(it["d"], wye_l3(mL)))
                pos.append(it["p_w"])
                room.append(None)
            else:
                it["R"] = (ln["a"], p_s, zl(p_s))
                pos.append(p_s)
                room.append(_bend_room(mL))
        # clearances along the line: bend / wye ends must not overlap
        for k in range(1, len(pos)):
            gap = abs(pos[k] - pos[k - 1])
            need_gap = (room[k - 1] if room[k - 1] is not None else wye_l1(mL)) + \
                (room[k] if room[k] is not None else wye_l2(mL)) + 0.5
            if gap < need_gap - 1e-6:
                spacing_bad.append(u"{0} line".format(u"+".join(x["fx"]["key"] for x in ln["members"])))
                break
    ch.append(Check(not spacing_bad, "Layout", u"Wyes and bends on the drains fit between each other" if not spacing_bad else
                    u"Fittings too close on the drain: " + u", ".join(spacing_bad) + u" - move a fixture or riser"))
    res["main_wyes"] = mains
    for it in items:
        res["fixtures"].append(it)
        for arm in it["arms"]:                       # trap arm (IPC 909.1 / 909.2)
            afx = arm["fx"]
            lim = trap_arm_max(afx["drain"])
            ok_len = arm["len"] <= lim + 1e-6
            ok_fall = afx["kind"] == "floor" or arm["fall"] <= afx["drain"] + 1e-6
            ch.append(Check(ok_len and ok_fall, "IPC 909.1 / 909.2",
                            u'{0}: trap arm {1:.0f}" to its vent ({2:.0f}" max){3}'.format(
                                afx["key"], arm["len"], lim, u"" if ok_fall else
                                u'; fall {0:.1f}" exceeds the pipe diameter'.format(arm["fall"]))))
    res["co_W"] = (co_wa, opt.p_main, zc(co_wa))
    res["co_B"] = _add(res["co_W"], _mul(co_d, co_lt))
    res["up_end"] = (a_up, opt.p_main, zc(a_up))
    res["out_end"] = (a_out, opt.p_main, zc(a_out))

    # ---- vents ------------------------------------------------------------------------------------
    rim = max(x.get("rim", 34.0) for x in fixtures)
    hz0 = max(opt.ceiling_h + opt.header_above, rim + 6.0)
    vas = [it["stack"][0] for it in items]
    a_r = (max(vas) + 12.0) if f > 0 else (min(vas) - 12.0)
    far = max(abs(a_r - a) for a in vas)
    vsr = opt.vent_slope / 12.0

    def zh(a):                       # header rises toward the riser end, drips back to the risers
        return hz0 + vsr * (far - abs(a_r - a))
    res.update({"vent_riser": (a_r, opt.p_main, zh(a_r)), "zh": zh, "header_z": hz0})
    dev_ft = (far + (zh(a_r) - min(it["T"][2] for it in items)) + 24.0) / 12.0 + opt.vent_run_ft
    vh = vent_size_906(m, dfu, dev_ft)
    ind = max(max(it["fx"]["vent"], half_size(it["nd"])) for it in items)
    res["vent_header"] = max(vh or 0.0, ind, half_size(m))
    ch.append(Check(vh is not None, "IPC 906.1",
                    u'Vent header / riser {0:g}" for {1} DFU, {2:.0f} ft developed length{3}'.format(
                        res["vent_header"], dfu, dev_ft, u"" if vh else u" - beyond Table 906.1: upsize")))
    ch.append(Check(hz0 >= rim + 6.0 - 1e-6, "IPC 905.4",
                    u'Horizontal vents {0:.0f}" AFF, 6" min above the highest flood rim ({1:.0f}")'.format(hz0, rim)))
    ch.append(Check(True, "IPC 905.2", u"Vents leave the drains vertically and are graded to drip back "
                                       u"({0:g}\"/ft)".format(opt.vent_slope)))
    headers = []                     # points where vents meet the header
    for it in items:
        it["vent"] = max(max(x["vent"] for x in it["members"]), half_size(it["nd"]))
        if not it["side"]:
            it["H"] = (it["stack"][0], opt.p_main, zh(it["stack"][0]))
            headers.append({"H": it["H"], "kind": "riser", "ref": it})
    for ln in lines:
        H = (ln["a"], opt.p_main, zh(ln["a"]))
        ln["H"] = H
        ln["vent"] = max(it["vent"] for it in ln["members"])
        for it in ln["members"]:
            p_s = it["stack"][1]
            it["Q"] = (ln["a"], p_s, H[2] - vsr * abs(p_s - opt.p_main))
            it["H"] = H
        headers.append({"H": H, "kind": "line", "ref": ln})
    res["headers"] = headers
    ch.append(Check(True, "IPC 909 / 910", u"Every trap is vented: {0} riser vent(s) for {1} fixture(s)".format(len(items), len(fixtures))))
    ch.append(Check(True, "IPC 708.1", u"Cleanouts: upper end of the main and near the building sewer connection"))
    ch.append(Check(True, "IPC 706.3", u"Wye + 1/8 bend where drains turn horizontal; sanitary tees only "
                                       u"horizontal-to-vertical"))
    res["ok"] = not any(not c.ok and c.severity == "fail" for c in ch)
    return res


def summary(res):
    out = []
    if "main" not in res:
        return [c.text for c in res["checks"]]
    out.append(u'Drain main {0:g}" at {1}, invert {2:g}" below floor at the building-sewer connection '
               u'(needs {3:g}" min)'.format(res["main"], u"the outlet", res["invert"], res["invert_needed"]))
    out.append(u'Vent header / riser {0:g}" at {1:.0f}" AFF'.format(res["vent_header"], res["header_z"]))
    return out
