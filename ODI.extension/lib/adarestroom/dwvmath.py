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

from adarestroom import mepbudget as MB
from odishared import piperoute as PR
from odishared.dfu import (  # noqa: F401  (IPC 710.1(2), 906.1, 906.2: odishared/dfu.py)
    BRANCH_DFU, VENT_TABLE, half_size, size_for, vent_size_906,
)

C45 = math.cos(math.radians(45.0))

# IPC Table 704.1: minimum slope of horizontal drainage pipe (inch per foot)
SLOPE_MIN = [(2.5, 0.25), (6.0, 0.125), (99.0, 0.0625)]

# IPC Table 909.1: maximum distance of fixture trap from vent (trap arm), inches
TRAP_ARM = [(1.25, 60.0), (1.5, 72.0), (2.0, 96.0), (3.0, 144.0), (4.0, 192.0)]

MAX_WC_ON_3IN = 2                   # design rule: not more than two water closets on a 3" branch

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
    size = size_for(BRANCH_DFU, dfu, min_size=min_size)
    if wcs:
        size = max(size, 3.0)
    if wcs > MAX_WC_ON_3IN:
        size = max(size, 4.0)
    return size


# ---------------------------------------------------------------------------
# Fitting geometry (mirrors the generated ODI wye; Revit trims pipes at bends / tees itself)
# ---------------------------------------------------------------------------
# Laying lengths of the wye family in use, measured from its connectors (dwv.measure_wye): {run size: (l1, l2, l3)},
# set by plan() from Options.wye. Empty: the ODI wye's own formulas.
_WYE = {}


def _wye(nd, k):
    for size, ls in _WYE.items():
        if abs(size - nd) < 0.01:
            return ls[k]
    return None


def wye_l1(nd):
    """Centre of the wye to the end of its inlet (run, upstream)."""
    v = _wye(nd, 0)
    return v if v is not None else 1.1 * nd + 0.5


def wye_l2(nd):
    """Centre of the wye to the end of its outlet (run, downstream)."""
    v = _wye(nd, 1)
    return v if v is not None else 0.6 * nd + 0.5


def wye_l3(nd):
    """Centre of the wye to the end of its 45 deg branch."""
    v = _wye(nd, 2)
    return v if v is not None else 1.3 * nd + 0.5


def branch_pipe(nd):
    """Straight pipe between the wye branch and the bend after it (Revit's DWV bends + a 1/2" stub)."""
    return _bend_room(nd) + 0.5


def tee_reach(nd):
    """Centre of a sanitary tee to the end of its branch hub (Revit's DWV tee families), inches."""
    return 1.25 * nd + 0.6


def min_arm(nd):
    """Shortest horizontal trap arm from the fixture outlet to the riser centre that still leaves a pipe."""
    return tee_reach(nd) + 1.0


def vent_fit(v):
    """Centre-to-end of a vent tee or bend of size v (in), with a margin."""
    return 1.6 * v + 0.5


def vent_gap(v):
    """Least distance between two junctions on a vent line (a tee or bend each, and a stub of pipe between)."""
    return 2.0 * vent_fit(v) + 0.5


def bend45(v):
    """Centre-to-end of a 1/8 bend of size v (in), PVC DWV with a margin."""
    return 1.2 * v + 0.6


def tee_branch(vh, v):
    """How far below a header (size vh) a vent of size v must stop to take the tee's branch and a stub of pipe."""
    return 1.75 * vh + 1.0 + 0.5 * v


def jog_min(v):
    """Least sideways move of a vent's 45 deg jog (two 1/8 bends and a stub of pipe between)."""
    return (2.0 * bend45(v) + 1.0) / math.sqrt(2.0)


def jog_top(z_into, vh, v):
    """Height of a jog's upper bend under a junction at z_into: the junction's branch, the bend, a stub of pipe."""
    return z_into - tee_branch(vh, v) - bend45(v) - 1.5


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
        self.header_above = float(kw.get("header_above", MB.VENT_HEADER_ABOVE))
        self.vent_slope = float(kw.get("vent_slope", 0.125))
        self.vent_run_ft = float(kw.get("vent_run_ft", 25.0))   # header end -> VTR / building vent
        self.ext = float(kw.get("ext", 18.0))            # main past the end of the row
        self.co_height = float(kw.get("co_height", 0.0)) # cleanout plug elevation (0 = floor)
        self.wye = dict(kw.get("wye") or {})             # {run size: (l1, l2, l3)} of the wye family in use


def _line_up_side_risers(fixtures):
    """Risers in one side wall within 4\" of each other, set off the same way, move to the deepest of them.
    (Plain loops in a function of its own: IronPython mis-handles comprehensions over plan()'s closure cells.)"""
    sw = []
    for f in fixtures:
        if f["side"] and f["kind"] == "wall":
            sw.append(f)
    for f in sw:
        dx = _sign(f["stack"][0] - f["out"][0])
        mates = []
        for g in sw:
            if abs(g["stack"][0] - f["stack"][0]) < 4.0 and _sign(g["stack"][0] - g["out"][0]) == dx:
                mates.append(g)
        if not mates:
            continue
        a_deep = max([g["stack"][0] * dx for g in mates]) * dx
        for g in mates:
            g["stack"] = (a_deep, g["stack"][1])


def _nearest_riser(fixtures, i, a):
    """a of the riser nearest a, other than fixture i's (a - 1 when there is none)."""
    best = None
    for j in range(len(fixtures)):
        if j != i:
            s = fixtures[j]["stack"][0]
            if best is None or abs(s - a) < abs(best - a):
                best = s
    return a - 1.0 if best is None else best


def _sign(x):
    return 1.0 if x >= 0.0 else -1.0


def _bend_room(nd):
    """Run a 1/4 bend takes from its centre point (with a short stub), inches."""
    return 1.2 * nd + 1.0


def _bend45_room(nd):
    """Run a 1/8 bend takes from its centre point (with a short stub), inches."""
    return 0.6 * nd + 1.0


def _vent_lines(lines, opt, zh, vsr, headers):
    """Each side line's header point H and its members' junctions Q, laid out from the header out a fitting apart
    (vent_gap); a riser whose junction had to move rises, jogs 45 deg out along the line and rises into it
    (it["jog"]). Appends the lines to headers; returns [(item, height of its jog)]."""
    jogs = []
    for ln in lines:
        H = (ln["a"], opt.p_main, zh(ln["a"]))
        ln["H"] = H
        ln["vent"] = max(it["vent"] for it in ln["members"])
        gap, jm = vent_gap(ln["vent"]), jog_min(ln["vent"])
        last = opt.p_main
        for it in ln["members"]:
            p_s = it["stack"][1]
            sg = ln["s"]
            q = p_s
            if sg * (q - last) < gap - 1e-6:          # too close to the junction before: move it out along the line
                q = last + sg * gap
                if 1e-6 < abs(q - p_s) < jm:
                    q = p_s + sg * max(jm, abs(q - p_s))
            last = q
            it["Q"] = (ln["a"], q, H[2] - vsr * abs(q - opt.p_main))
            it["H"] = H
            it["jog"] = None
            if abs(q - p_s) > 1e-6:
                dq = abs(q - p_s)
                z2 = jog_top(it["Q"][2], ln["vent"], it["vent"])
                z1 = z2 - dq
                it["jog"] = ((ln["a"], p_s, z1), (ln["a"], q, z2))
                jogs.append((it, z1))
        headers.append({"H": H, "kind": "line", "ref": ln})
    return jogs


def _free_spot(a0, placed, gap, jm, a_r, reach=120.0, step=0.25):
    """Nearest spot to a0 at least `gap` from every placed junction, either a0 itself or at least `jm` from it (room
    for a 45 deg jog); toward the vent riser first on a tie. a0 when none is found within `reach`."""
    def ok(q):
        return all(abs(q - x) >= gap - 1e-6 for x in placed)
    if ok(a0):
        return a0
    toward = 1.0 if a_r >= a0 else -1.0
    k = int(math.ceil(jm / step - 1e-9))
    while k * step <= reach:
        for sg in (toward, -toward):
            q = a0 + sg * k * step
            if ok(q):
                return q
        k += 1
    return a0


def _space_header(headers, a_r, vh, zh):
    """Header junctions a fitting apart along the row (vent_gap of the header size): a riser vent too close to
    another junction (or to the vent riser's bend) moves along the header, rising, jogging 45 deg and rising into
    it (it["jog"]). Lines' junctions and the vent riser stay. Returns [(item, height of its jog)]."""
    gap = vent_gap(vh)
    fixed = [a_r] + [h["H"][0] for h in headers if h["kind"] != "riser"]
    movers = sorted([h for h in headers if h["kind"] == "riser"], key=lambda h: abs(a_r - h["H"][0]))
    placed, jogs = list(fixed), []
    for h in movers:
        it = h["ref"]
        a0 = h["H"][0]
        jm = jog_min(it["vent"])
        q = _free_spot(a0, placed, gap, jm, a_r)
        placed.append(q)
        if abs(q - a0) > 1e-6:
            Hn = (q, h["H"][1], zh(q))
            h["H"] = Hn
            it["H"] = Hn
            dq = abs(q - a0)
            z2 = jog_top(Hn[2], vh, it["vent"])
            z1 = z2 - dq
            p_s = it["stack"][1]
            it["jog"] = ((a0, p_s, z1), (q, p_s, z2))
            jogs.append((it, z1))
    return jogs


def _space_floor_risers(fixtures, opt, m, d_up, d_side, L3, sl, ch):
    """Move colliding over-main floor-drain ("fd") risers along the wet wall so their main wyes clear
    adjacent wyes (the below-slab drain runs diagonally to the wet-wall riser), keeping WCs and wall
    risers fixed."""
    min_gap = wye_l2(m) + wye_l1(m) + 1.5
    placed_wa = []
    placed_stacks = []

    side_groups = []
    for x in sorted([fx for fx in fixtures if fx["side"]], key=lambda fx: abs(fx["stack"][1] - opt.p_main)):
        s_ = _sign(x["stack"][1] - opt.p_main)
        for g in side_groups:
            if abs(g["a"] - x["stack"][0]) < 4.0 and g["s"] == s_:
                g["members"].append(x)
                break
        else:
            side_groups.append({"a": x["stack"][0], "s": s_, "members": [x]})
    for g in side_groups:
        mem = g["members"]
        mL = min(main_size(sum(x["dfu"] for x in mem), sum(1 for x in mem if x.get("wc")),
                           max(x["drain"] for x in mem)), m)
        placed_wa.append(g["a"] - d_side[0] * (L3 + branch_pipe(mL)))

    for x in fixtures:
        if not x["side"] and x["kind"] != "fd":
            st = x["stack"]
            placed_stacks.append((st[0], st[1]))
            placed_wa.append(st[0] - d_up[0] * (L3 + branch_pipe(x["drain"])))

    movers = [x for x in fixtures if not x["side"] and x["kind"] == "fd"]
    for x in movers:
        a0, p0 = x["stack"]
        nd = x["drain"]
        lt = L3 + branch_pipe(nd)
        wa0 = a0 - d_up[0] * lt
        clear_wa = all(abs(wa0 - pw) >= min_gap - 1e-6 for pw in placed_wa)
        clear_st = all(math.hypot(a0 - ox, p0 - oy) >= 3.0 - 1e-6 for ox, oy in placed_stacks)
        if clear_wa and clear_st:
            placed_wa.append(wa0)
            placed_stacks.append((a0, p0))
            continue

        out = x["out"]
        lim = trap_arm_max(nd)
        arm_min = min_arm(nd)
        best_in = None
        best_any = None
        k = 1
        while k * 0.5 <= lim + 1e-9:
            for sg in (1.0, -1.0):
                a_cand = a0 + sg * k * 0.5
                wa_cand = a_cand - d_up[0] * lt
                if not all(abs(wa_cand - pw) >= min_gap - 1e-6 for pw in placed_wa):
                    continue
                if not all(math.hypot(a_cand - ox, opt.p_main - oy) >= 3.0 - 1e-6 for ox, oy in placed_stacks):
                    continue
                hl = math.hypot(a_cand - out[0], opt.p_main - out[1])
                if hl < arm_min - 1e-6 or hl > lim - 1.0:
                    continue
                if sl * hl > nd - 0.05:
                    continue
                if best_any is None:
                    best_any = (a_cand, wa_cand)
                if opt.a_lo + 4.0 - 1e-6 <= a_cand <= opt.a_hi - 4.0 + 1e-6:
                    best_in = (a_cand, wa_cand)
                    break
            if best_in is not None:
                break
            k += 1

        chosen = best_in if best_in is not None else best_any
        if chosen is None:
            placed_wa.append(wa0)
            placed_stacks.append((a0, p0))
            continue
        a_cand, wa_cand = chosen
        x["stack"] = (a_cand, opt.p_main)
        placed_wa.append(wa_cand)
        placed_stacks.append((a_cand, opt.p_main))
        ch.append(Check(True, "Layout",
                        u'{0}: below-slab drain routed diagonally to riser at {1:.1f}" along wet wall to clear adjacent wye'.format(
                            x["key"], a_cand)))


def plan(fixtures, opt):
    _WYE.clear()
    _WYE.update(getattr(opt, "wye", None) or {})
    return _plan(fixtures, opt)


def _plan(fixtures, opt):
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
            moved = (out[0] + (st[0] - out[0]) * k, out[1] + (st[1] - out[1]) * k)
            dp = opt.p_main - out[1]
            if abs(moved[1] - opt.p_main) <= 3.0 and abs(dp) < need:
                # over the main: a deeper riser would lean off the main below it. It moves along the wall
                # instead, still over the main, away from the nearest other riser; the arm runs on a slant.
                near = _nearest_riser(fixtures, i, out[0])
                da = math.sqrt(need * need - dp * dp)
                x["stack"] = (out[0] + (da if out[0] >= near else -da), opt.p_main)
                deep.append(u'{0} {1:.1f}" along the wall'.format(x["key"], da))
            else:
                x["stack"] = moved
                deep.append(u'{0} {1:.1f}"'.format(x["key"], need - hl))
        x["side"] = abs(x["stack"][1] - opt.p_main) > 3.0
    # risers in one side wall line up (they share a drain line under the slab)
    _line_up_side_risers(fixtures)
    if deep:
        ch.append(Check(False, "Layout", u"Riser set deeper than the wall centre (or along it) for the trap arm and tee: " +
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
    _space_floor_risers(fixtures, opt, m, d_up, d_side, L3, sl, ch)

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
        a_s = sum(x["stack"][0] for x in grp) / float(len(grp))
        p_s = sum(x["stack"][1] for x in grp) / float(len(grp))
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
    rim = float(max(x.get("rim", 34.0) for x in fixtures))      # IronPython refuses {0:.0f} for a whole number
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
    jogs = _vent_lines(lines, opt, zh, vsr, headers)
    jogs += _space_header(headers, a_r, res["vent_header"], zh)
    if jogs:
        low = min(z for _it, z in jogs)
        ch.append(Check(low >= rim + 6.0 - 1e-6, "IPC 905.4",
                        u"{0}: vent moved along its vent line / header to fit its tee, offset at {1:.0f}\" AFF ({2:.0f}\" min, 6\" "
                        u"above the flood rim)".format(u", ".join(it["fx"]["key"] for it, _z in jogs), low, rim + 6.0)))
    res["headers"] = headers
    ch.append(Check(True, "IPC 909 / 910", u"Every trap is vented: {0} riser vent(s) for {1} fixture(s)".format(len(items), len(fixtures))))
    ch.append(Check(True, "IPC 708.1", u"Cleanouts: upper end of the main and near the building sewer connection"))
    ch.append(Check(True, "IPC 706.3", u"Wye + 1/8 bend where drains turn horizontal; sanitary tees only "
                                       u"horizontal-to-vertical"))
    res["ok"] = not any(not c.ok and c.severity == "fail" for c in ch)
    return res


def missing_wye_sizes(res, measured):
    sizes = [res["main"]] + [ln["m"] for ln in res["lines"]
                              if any(it["join"] == "line" for it in ln["members"])]
    return sorted(set(size for size in sizes if size not in (measured or {})))


def build_errors(res):
    """Blocking plan failures; warnings remain available for review."""
    failures = [u"{0}: {1}".format(c.ref, c.text) for c in res["checks"]
                if not c.ok and c.severity == "fail"]
    if "main" not in res:
        failures.extend(c.text for c in res["checks"] if not c.ok and c.severity != "fail")
        if not failures:
            failures.append(u"No drain network was planned.")
    return failures


def dodge_below_slab(p0, p1, dia_in, slope_ipf, obstacles, zone):
    """Route a sloped below-slab DWV segment around obstacles using horizontal 45-degree dodges."""
    return PR.route_segment(
        p0, p1, dia_in, obstacles, zone=zone, service="dwv", slope_ipf=slope_ipf
    )


def summary(res):
    out = []
    if "main" not in res:
        return [c.text for c in res["checks"]]
    out.append(u'Drain main {0:g}" at {1}, invert {2:g}" below floor at the building-sewer connection '
               u'(needs {3:g}" min)'.format(res["main"], u"the outlet", res["invert"], res["invert_needed"]))
    out.append(u'Vent header / riser {0:g}" at {1:.0f}" AFF'.format(res["vent_header"], res["header_z"]))
    return out
