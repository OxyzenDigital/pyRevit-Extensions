# -*- coding: utf-8 -*-
"""Re-plan a kitchen that is already in the model around the equipment as it stands now.

The room is read (reader.py): equipment moved, added, swapped or deleted by hand. replan() returns a new Scene where

    your equipment          stays exactly where it is
    the hood                follows the cook line: the next stock size over it, centred on it
    the tool's own devices  stay when they still work where they are (also when you moved them); the others - beside
                            something that moved, the wrong count, the wrong size - are placed again
    what is missing         by code is added in a free spot (cfg.add_missing)
    outlets, floor sinks, ceiling, roof units, wall finish, interceptor follow

Every Inst of the result either carries the element it already has (elem_id) or is new (elem_id None);
Scene.removed lists the tool's elements that go. Nothing here touches the model: the window shows the result and
builder.update() makes it so. Pure Python.
"""

import math

from commkitchen import assembly as A
from commkitchen import catalog as C
from commkitchen import drainage as DR
from commkitchen import layout as L
from commkitchen import sprites as S

TOL = 0.25


def _new(it):
    return it.elem_id is None


def fit_hood(cfg, cook, old, W, D):
    """(wall, along, length, depth) of the hood over the appliances that need one."""
    wall = max([i.wall for i in cook], key=lambda w: sum([i.w for i in cook if i.wall == w]))
    on = [i for i in cook if i.wall == wall]
    s0, s1 = S.span(wall, W, D)
    lo, hi = min([i.lo for i in on]), max([i.hi for i in on])
    o = C.HOOD_OVERHANG
    need = (hi + o) - (lo - o)
    # an end standing against a side wall needs no overhang there (IMC 507.12 is for the open sides)
    at_lo, at_hi = lo - s0 < o - TOL, s1 - hi < o - TOL
    if at_lo or at_hi:
        need = min(hi + o, s1) - max(lo - o, s0)
    w = float(cfg.hood_len) if cfg.hood_len else L.stock_hood(need)
    w = min(w, s1 - s0)
    a = (lo + hi) / 2.0
    if old is not None and old.wall == wall and abs(old.w - w) < 0.5 and old.lo <= max(lo - o, s0) + TOL and \
            old.hi >= min(hi + o, s1) - TOL:
        a = old.along                                 # still covers the line: stays where it is
    a = min(max(a, s0 + w / 2.0), s1 - w / 2.0)
    d = max([C.HOOD_DEPTH] + [i.y0 + i.d + o for i in on])
    return wall, a, w, math.ceil(d - 0.01)


def baffles(P, cfg, W, D):
    """Steel baffle between each fryer and open flame closer than 16\" on the same wall."""
    out = []
    hot = [i for i in P.insts if i.eq.fryer or i.eq.open_flame]
    for f in [i for i in hot if i.eq.fryer]:
        for o in [i for i in hot if i.eq.open_flame and i.wall == f.wall]:
            if L.rect_dist(f.body, o.body) >= C.FRYER_FLAME_GAP - TOL:
                continue
            a = (f.hi + o.lo) / 2.0 if o.along > f.along else (o.hi + f.lo) / 2.0
            if not any([abs(b.along - a) < 1.0 and b.wall == f.wall for b in out + P.insts if b.key == "baffle"]):
                out.append(L.make("baffle", f.wall, a, W, D, cfg))
    P.insts.extend(out)
    return out


def _device_ok(P, it, cfg, W, D):
    """Does a device of the tool still do its job where it is?"""
    hood, d = P.hood(), P.door
    k = it.key
    if k == "k_ext" and it.z0 >= 37.0:
        it.zdefs, it.zones = [], {}                  # hung over a low counter: reached over it
    if it.source != "exterior" and it.eq.mount == C.WALLHIGH and not P.high_ok(it, True):
        return False
    if k in ("ansul", "pull_station", "k_ext", "fuel_shutoff", "hood_switch", "horn_strobe") and hood is None:
        return k in ("horn_strobe",)
    if k == "ansul":
        return L.rect_dist(it.body, hood.body) <= 72.0 + TOL
    if k == "pull_station":
        return C.PULL_MIN - 1.0 <= L.rect_dist(it.body, hood.body) <= C.PULL_MAX + 1.0
    if k == "k_ext":
        c = it.centre()
        return all([abs(c[0] - i.centre()[0]) + abs(c[1] - i.centre()[1]) <= C.K_EXT_MAX for i in P.insts
                    if i.eq.hood == "required"])
    if k in ("fuel_shutoff", "hood_switch"):
        over = [i for i in P.insts if i.eq.hood == "required" and i.wall == it.wall and i.lo < it.hi and it.lo < i.hi]
        return L.rect_dist(it.body, hood.body) <= 120.0 and not over
    if k == "horn_strobe":
        return not L.overlaps(it.body, hood.body)
    if k == "light_switch" and d is not None:
        p = S.wall_point(d.wall, d.along, 0.0, W, D)
        return math.hypot(it.centre()[0] - p[0], it.centre()[1] - p[1]) <= (240.0 if d.opening else 96.0)
    if k == "water_heater":
        mop = [i for i in P.insts if i.key == "mop_sink"]
        return not mop or any([m.wall == it.wall and it.lo >= m.lo - 4.0 and it.hi <= m.hi + 4.0 for m in mop]) or \
            any([L.rect_dist(m.body, it.body) <= 12.0 for m in mop])
    return True


def _moved_by_hand(o, W, D):
    """A buried item read from the model that is not where the tool puts it: turned, or another distance out."""
    nu, nv = S.wall_normal(o.wall)
    if abs(o.face[0] + nu) > 0.02 or abs(o.face[1] + nv) > 0.02:
        return True
    _a, y = S.wall_xy(o.wall, o.origin[0], o.origin[1], W, D)
    return abs(-y - C.GGI_GAP) > 1.0 if o.key == "grease_int" else True


def _sink_roles(P, cfg, W, D, sinks):
    """What each floor sink read from the model does: the indirect wastes within reach, the floor drain, the relief."""
    hood = P.hood()
    for fs in sinks:
        fs.serves, fs.role = [], None
    for it in [i for i in P.insts if i.eq.indirect]:
        for dp in DR.outlet_points(it, W, D):            # every outlet: the sink under it (a long sink has two)
            near = [f for f in sinks if math.hypot(f.centre()[0] - dp[0], f.centre()[1] - dp[1]) <= C.INDIRECT_MAX]
            if near:
                f = min(near, key=lambda f: math.hypot(f.centre()[0] - dp[0], f.centre()[1] - dp[1]))
                f.role = "indirect waste"
                if it.key not in f.serves:
                    f.serves.append(it.key)
    free = [f for f in sinks if f.role is None and not any([i.solid and L.overlaps(i.body, f.body, 1.0)
                                                            for i in P.insts])]
    if free:
        ref = hood.centre() if hood is not None else (W / 2.0, D / 2.0)
        f = min(free, key=lambda f: math.hypot(f.centre()[0] - ref[0], f.centre()[1] - ref[1]))
        f.role = "floor drain"
        f.serves = ["floor"]
    # what each did when the room was built, where all it served still stands: the lines stay as they were
    have = set([i.key for i in P.insts] + ["floor"])
    now = dict((id(f), list(f.serves)) for f in sinks)
    back = [f for f in sinks if getattr(f, "was", None) and f.was[1] and all([k in have for k in f.was[1]])]
    for f in back:
        f.role, f.serves = f.was[0], list(f.was[1])
    taken = set([k for f in sinks for k in f.serves])
    for f in back:                                      # what none of them serves now: where it was worked out above
        for k in now[id(f)]:
            if k not in taken:
                f.serves.append(k)
                taken.add(k)


def _wall_of(f, it, W, D):
    """it.wall when the floor sink stands where the build puts it for `it`: under one of its outlet groups
    (drainage.groups: centred on a short sink, spread under a long one), at its front edge."""
    c = f.centre()
    for g in DR.groups(it.eq, it.w):
        p = S.wall_point(it.wall, it.along + sum(g) / len(g), it.y0 + it.d, W, D)
        if math.hypot(c[0] - p[0], c[1] - p[1]) < 1.0:
            return it.wall
    return None


def _same(a, b):
    if a.key == "floor_sink" or a.eq.mount in (C.CEILING, C.ROOF):
        p, q = a.centre(), b.centre()
        return a.key == b.key and math.hypot(p[0] - q[0], p[1] - q[1]) < 0.6
    return a.key == b.key and a.wall == b.wall and a.family == b.family and abs(a.along - b.along) < 0.6 and \
        abs(a.y0 - b.y0) < 0.6 and abs(a.z0 - b.z0) < 1.0 and (a.key not in ("hood", "ss_panel") or abs(a.w - b.w) < 0.3)


def replan(sc, cfg=None, hold=False):
    """The kitchen of `sc` (read from the model) with everything that follows from the equipment worked out again.
    When the ducts cross from where the rooftop unit stands, it is placed again too. hold: a hood that stands there stays as it
    is, and nothing is added that was not planned (Create, in a room with equipment in it)."""
    from commkitchen import mep as M
    r = _replan(sc, cfg, hold=hold)
    bad = M.problems(M.get(r), kinds=(M.DUCT,))
    if bad and any([i.key == "rtu" and not _new(i) and getattr(i, "tool", False) for i in r.insts]):
        _restore(sc)
        r2 = _replan(sc, cfg, free=("rtu", "sup_diff", "ret_grille"), hold=hold)
        if len(M.problems(M.get(r2), kinds=(M.DUCT,))) < len(bad):
            return r2
        _restore(sc)
        r = _replan(sc, cfg, hold=hold)
        M.get(r)
    return r


def _restore(sc):
    for i in sc.insts:
        if i.key == "floor_sink":
            i.role, i.serves = None, []


def _replan(sc, cfg=None, free=(), hold=False):
    from commkitchen import rules as R
    cfg = cfg or sc.cfg
    W, D = sc.W, sc.D
    P = L.Packer(cfg, W, D)
    P.door = sc.door
    if P.door is not None:
        P.door_keep = [r for _n, r in P.door.zones(W, D, C.AISLE_MIN)]
    old = in_order(sc.insts, getattr(sc, "order", None))     # as they were when the room was built, not as Revit lists them
    mine = [i for i in old if getattr(i, "tool", False)]
    freed = [i for i in mine if i.key in free]
    mine = [i for i in mine if i.key not in free]
    yours = [i for i in old if not getattr(i, "tool", False)]
    changes = []

    # 1. the equipment as it stands, and everything that is not the tool's
    P.insts = [i for i in old if i.solid] + [i for i in yours if not i.solid and i.key not in ("hood", "floor_sink")]
    P._n = -1
    # 2. the hood over the cook line
    ohood = sc.hood
    cook = [i for i in P.insts if i.eq.hood == "required"]
    if cook:
        wall, a, w, d = fit_hood(cfg, cook, ohood, W, D)
        same = ohood is not None and ohood.wall == wall and abs(ohood.along - a) < 0.6 and abs(ohood.w - w) < 0.5
        if same or hold and ohood is not None:
            P.insts.append(ohood)
        elif ohood is not None and not getattr(ohood, "sizable", True):
            P.insts.append(ohood)
            P.notes.append(u"The hood is not an ODI family: set it to {0} over the cook line yourself.".format(
                C.fmt_ft_in(w)))
        else:
            h = L.make("hood", wall, a, W, D, cfg, w=w, d=d)
            if ohood is not None:
                h.elem_id, h.tool, h.source = ohood.elem_id, getattr(ohood, "tool", False), "model"
                h.changed = True
                h.label = ohood.label
                changes.append((u"resize", u"Hood {0} -> {1}, centred on the cook line".format(
                    C.fmt_ft_in(ohood.w), C.fmt_ft_in(w)) if abs(ohood.w - w) >= 0.5 else u"Hood moved over the cook line"))
            P.insts.append(h)
    elif ohood is not None and (hold or not getattr(ohood, "tool", False)):
        P.insts.append(ohood)
    hood = P.hood()
    if hood is not None and L.ours(hood):           # a collar per exhaust unit, sized for its cfm
        was = hood.family
        L.size_hood(P.insts, cfg, hood)
        if hood.family != was and hood.elem_id is not None:
            hood.changed = True
            dz = L.exhaust_design(P.insts, cfg, hood)
            changes.append((u"resize", u"Hood exhaust: {0} unit(s) of {1:,.0f} cfm, {2:.0f}\" collars".format(
                dz["units"], dz["unit_cfm"], dz["duct_round"])))
    P._n = -1
    if cfg.auto_baffle:
        baffles(P, cfg, W, D)
    # 3. what the room must have and does not
    if getattr(cfg, "add_missing", True) and not hold:
        want = [(k, ref) for k, ref, _w in A.BASE if not any([i.key == k for i in P.insts])]
        want += [(add, ref) for _n, grp, add, ref, _w in A.ANY_OF if not any([i.key in grp for i in P.insts])]
        for k, ref in want:
            walls = [w_ for w_ in [C.DEFAULT_WALL.get(k, "left")] + list(P.walls) if cfg.stands(w_)]
            gap = P.gap
            it = P.place_floor(k, walls)
            if it is None and gap:                    # no room for the 12" by a cleaning sink: a splash guard
                P.gap = 0.0
                it = P.place_floor(k, walls)
                P.gap = gap
            if it is None:
                P.failures.append((k, u"No free wall for the missing {0} ({1})".format(C.EQUIP[k].Label, ref)))
        L.cover_stations(P, cfg, W, D, move=False)
    P._n = -1
    # 4. the tool's wall devices that still work
    for it in [i for i in mine if i.eq.mount == C.WALLHIGH]:
        if getattr(cfg, SWITCH.get(it.key, "ceiling_h"), True) and not any([i.key == it.key for i in P.insts]) and \
                _device_ok(P, it, cfg, W, D):
            P.insts.append(it)
    # 5. floor sinks by what they do now; the interceptor, the ceiling and the roof when count and size still fit
    sinks = [i for i in old if i.key == "floor_sink"]
    _sink_roles(P, cfg, W, D, sinks)
    for f in sinks:
        if getattr(f, "tool", False) and f.role == "indirect waste" and not any(
                [i.key in f.serves and i.wall == _wall_of(f, i, W, D) for i in P.insts if i.eq.indirect]):
            continue                                  # the sink it served moved along: it follows (placed again below)
        if f.role is not None or not getattr(f, "tool", False):
            f.role = f.role or "floor drain"
            f.serves = f.serves or ["floor"]
            P.insts.append(f)
    _keep_ceiling(P, cfg, W, D, mine, R)
    hood = P.hood()
    kept = []                                       # collars that keep their fan
    for it in [i for i in mine if i.key in ("exh_fan", "mua_unit", "rtu")]:
        if not cfg.roof_units:
            continue
        if it.key == "exh_fan":
            hit = None
            for off, neck in (L.collars(hood) if hood is not None else []):
                at = S.wall_point(hood.wall, L.fan_spot(hood, off), 12.0, W, D)
                if math.hypot(it.centre()[0] - at[0], it.centre()[1] - at[1]) <= 1.5 and \
                        not any(abs(off - k) < 1.5 for k in kept):
                    got = C.parse_exhaust_family(it.family)
                    if got is None or abs(got[2] - neck) < 0.5:          # a fan of another size is replaced
                        hit = off
                    break
            if hit is None:
                continue
            kept.append(hit)
        elif not (cfg.mua and hood is not None if it.key == "mua_unit" else cfg.cooling):
            continue
        P.insts.append(it)
    if hood is not None and cfg.roof_units:          # the units stay 10 ft from where the fans go
        L.add_fans(P, cfg, W, D, hood, hood.wall, skip=kept)
    fans = [i for i in P.insts if i.key == "exh_fan"]
    if fans:
        P.insts = [i for i in P.insts if i.key not in ("mua_unit", "rtu") or not getattr(i, "tool", False) or
                   min(L.rect_dist(i.body, f.body) for f in fans) >= C.INTAKE_SEP - 1.0]
    P._n = -1
    # 6. the rest as the build places it
    ogi = next((i for i in old if i.key == "grease_int"), None)
    if ogi is not None and not getattr(ogi, "tool", False) and ogi not in P.insts:
        P.insts.append(ogi)
    L.add_companions(P, cfg, W, D)
    gi = next((i for i in P.insts if i.key == "grease_int"), None)
    if ogi is not None and gi is not None and gi is not ogi and ogi.wall == gi.wall and \
            ogi.family == gi.family:
        gi.along = ogi.along                          # the same tank stays where it is buried
        gi.relocate(gi.wall, ogi.along, W, D, cfg.aisle)
    for key in ("grease_int", "insp_chamber"):         # moved or turned by hand: stays so (a new size too)
        o = next((i for i in old if i.key == key), None)
        n = next((i for i in P.insts if i.key == key), None)
        if key == "insp_chamber" and o is None and n is not None:
            P.insts.remove(n)                         # a new chamber: past the interceptor as it now stands
            L.place_chamber(P, cfg, W, D)
            continue
        if o is not None and n is not None and n is not o and getattr(o, "origin", None) is not None and \
                getattr(o, "face", None) is not None and _moved_by_hand(o, W, D):
            L.set_buried(n, o.origin, o.face)
            n.wall, n.along = o.wall, o.along
    for h in [i for i in P.insts if i.key in C.CLEAN_KEYS + ("hand_sink",) and getattr(i, "tool", False)]:
        if cfg.auto_guard and set(h.guards) != set(h.guard_need):
            h.guards = list(h.guard_need)
            h.regard = True
    # 7. what comes out the same keeps its element
    pool = [i for i in mine + freed if i not in P.insts and not any([i.elem_id == j.elem_id for j in P.insts])]
    out = []
    for it in P.insts:
        if _new(it):
            m = next((o for o in pool if _same(it, o) or (it.eq.mount == C.BURIED and o.key == it.key and
                                                          o.family == it.family and o.wall == it.wall)), None)
            if m is not None:
                pool.remove(m)
                it.elem_id, it.tool, it.kept = m.elem_id, True, True
        out.append(it)
    res = S.Scene(cfg, W, D, sc.door, in_order(out, getattr(sc, "order", None)))
    res.order = getattr(sc, "order", None)
    res.failures, res.notes = P.failures, P.notes
    res.replan = True
    res.removed = [i.elem_id for i in pool if i.elem_id is not None]
    res.t_wall = getattr(sc, "t_wall", 6.0)
    res.routes = getattr(sc, "routes", None) or {}    # the routing choices it was built with
    res.ends_were = getattr(sc, "ends_were", None)   # its open pipe ends as built
    res.strays = []
    gone = {}
    for i in pool:
        gone[i.key] = gone.get(i.key, 0) + 1
    made = {}
    for i in out:
        if _new(i):
            made[i.key] = made.get(i.key, 0) + 1
    for k in sorted(set(list(gone) + list(made))):
        n, g = made.get(k, 0), gone.get(k, 0)
        lbl = C.EQUIP[k].Label.split(u",")[0].split(u" (")[0]
        if n and g:
            changes.append((u"replace", u"{0}: {1} placed again".format(lbl, n) + (
                u" ({0} before)".format(g) if n != g else u"")))
        elif n:
            changes.append((u"add", u"{0}{1} added".format(lbl, u" x{0}".format(n) if n > 1 else u"")))
        else:
            changes.append((u"remove", u"{0}{1} removed".format(lbl, u" x{0}".format(g) if g > 1 else u"")))
    res.changes = changes
    return res


def order_of(sc):
    """[(key, u, v)] of the items in the order the routing took them: stored with the room."""
    return [[i.key, round(i.centre()[0], 3), round(i.centre()[1], 3)] +
            ([i.role, list(i.serves)] if i.key == "floor_sink" else []) for i in sc.insts]


def in_order(insts, order):
    """The items in the stored order (each matched by kind and place, within an inch), what is new after them: the
    routing takes them as it did when the room was built, not in the order Revit lists them."""
    if not order:
        return list(insts)
    left, out = list(insts), []
    for e in order:
        key, u, v = e[:3]
        best = None
        for i in left:
            if i.key == key:
                c = i.centre()
                d = abs(c[0] - u) + abs(c[1] - v)
                if d < 1.0 and (best is None or d < best[0]):
                    best = (d, i)
        if best is not None:
            out.append(best[1])
            left.remove(best[1])
            if len(e) > 4:
                best[1].was = (e[3], list(e[4]))     # a floor sink: what it did
    return out + left


SWITCH = {"ansul": "suppression", "pull_station": "pull_station", "k_ext": "k_ext", "horn_strobe": "horn_strobe",
          "fuel_shutoff": "fuel_shutoff", "hood_switch": "switches", "light_switch": "switches",
          "water_heater": "water_heater"}


def _keep_ceiling(P, cfg, W, D, mine, R):
    """Ceiling items of one kind stay when none is over the hood and there are as many as the calculation asks for."""
    hood = P.hood()
    need = {"heat_det": 1 if cfg.heat_det else 0, "light": R.light_calc(cfg, W, D)["n"] if cfg.lights else 0}
    if cfg.cooling:
        c = R.cooling_calc(cfg, P.insts, W, D)
        need["sup_diff"], need["ret_grille"] = c["supplies"], c["returns"]
    if cfg.mua and cfg.mua_mode == "ceiling" and hood is not None:
        need["mua"] = R.hood_calc_len(cfg, hood.w)["diffusers"]
    got = {}
    for it in [i for i in mine if i.eq.mount == C.CEILING]:
        got.setdefault(it.key, []).append(it)
    out = {}
    for k, items in got.items():
        clash = hood is not None and any([L.overlaps(i.body, hood.body) for i in items])
        if not clash and need.get(k) and abs(len(items) - need[k]) <= (1 if k in ("sup_diff", "light") and
                                                                       len(items) < need[k] + 1 else 0):
            out[k] = items
    if ("sup_diff" in out) != ("ret_grille" in out):     # the cooling terminals are laid out together
        out.pop("sup_diff", None)
        out.pop("ret_grille", None)
    for items in out.values():
        P.insts.extend(items)
