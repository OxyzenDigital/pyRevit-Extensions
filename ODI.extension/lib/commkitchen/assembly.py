# -*- coding: utf-8 -*-
"""Assemblies: what goes with what, the order things are placed in, and what a room still needs.

A kitchen is built first, then people move and swap things. Kitchen Check reads the room back as sprites (where
everything really stands) and this module says:

    which items the room needs  - by code (a hand sink, a 3-compartment sink, a service sink) and by what is
                                  in it (a hood needs its suppression cabinet, pull station and Class K
                                  extinguisher; what drains indirectly needs a floor sink; a mop sink its water
                                  heater; grease-producing cooking a Type I hood)
    which of them are missing   - and, for each, a spot that follows the same layout rules the build used
    what belongs to what        - parent_of(): the suppression cabinet's hood, a floor sink's sink. The build
                                  writes it on each companion (ODI Item Parent / ODI Item Offset) so Kitchen
                                  Check can bring a companion back beside a parent that was moved.

Equipment on stands (griddles, the conveyor oven, the ventless oven) are one family with their stand, so the
stand always moves with it.

Pure Python, inches, room frame as in sprites.py.
"""

import math

from commkitchen import catalog as C
from commkitchen import layout as L
from commkitchen import sprites as S

# Order of placement (layout.pack): the door, the hood and its cooking line, the floor items, then each
# companion beside what it serves, then the ceiling, the receptacles and the roof.
ORDER = [
    ("door", u"Door: sets the egress path and the keep-clear swing"),
    ("hood", u"Hood and the cooking line under it"),
    ("line", u"Floor items: sinks, refrigeration, prep, storage"),
    ("water_heater", u"Water heater above the mop sink"),
    ("floor_sink", u"Floor sinks under what drains indirectly, the floor drain, the relief receptor"),
    ("grease_int", u"Grease interceptor outside, on the sewer side"),
    ("insp_chamber", u"Inspection / sampling chamber past the interceptor's outlet"),
    ("ansul", u"Suppression cabinet within 6 ft of the hood"),
    ("pull_station", u"Pull station in the egress path, 10-20 ft from the hood"),
    ("k_ext", u"Class K extinguisher on the way out, within 30 ft of the cooking"),
    ("ceiling", u"Makeup air, heat detectors, cooling, lights"),
    ("recept", u"Receptacles"),
    ("roof", u"Exhaust fan, makeup air unit, rooftop unit"),
]

# Companions: (companion, parent, Config switch, code, why). The parent is a key, or "indirect" (anything that
# drains indirectly) or "cooking" (grease-producing appliances).
COMPANIONS = [
    ("hood", "cooking", None, "IMC 507.2", u"Type I hood over grease-producing cooking"),
    ("ansul", "hood", "suppression", "IMC 507.2.1 / NFPA 96 10.1", u"wet-chemical suppression for the hood"),
    ("pull_station", "hood", "pull_station", "NFPA 96 10.5.1", u"manual pull station in the egress path, "
                                                               u"10-20 ft from the hood"),
    ("k_ext", "hood", "k_ext", "NFPA 10 / IFC 906.4", u"Class K extinguisher within 30 ft of the cooking"),
    ("water_heater", "mop_sink", "water_heater", "IPC 607.1", u"hot water (tankless heater above the mop sink)"),
    ("fuel_shutoff", "hood", "fuel_shutoff", "NFPA 96 10.4", u"fuel / power cut-off with manual reset by the hood"),
    ("horn_strobe", "hood", "horn_strobe", "NFPA 72 / IFC 907", u"horn / strobe by the hood"),
    ("heat_det", "hood", "heat_det", "NFPA 72 17.6", u"heat detector by the cook line"),
    ("hood_switch", "hood", "switches", "IMC 508.1.1", u"hood fan / light switch"),
    ("exh_fan", "hood", "roof_units", "IMC 506.5", u"exhaust fan for the hood"),
    ("mua_unit", "hood", "mua", "IMC 508.1", u"makeup air for the hood"),
    ("ss_panel", "hood", "ss_finish", "FDA 6-201.11", u"stainless wall finish behind the hood, 18\" past each end"),
    ("dry_shelf", "three_comp", "dry_shelf", "FDA 4-901.11", u"wall shelf for utensil drying"),
    ("grease_int", "three_comp", "grease_int", "IPC 1003.3", u"grease interceptor"),
    ("insp_chamber", "grease_int", "insp_chamber", "AHJ / IPC 708.1", u"sampling / inspection chamber after the interceptor"),
    ("floor_sink", "indirect", "floor_sinks", "IPC 802.1", u"indirect waste receptor (air gap)"),
]

# Always required in a food kitchen (FDA Food Code)
BASE = [
    ("hand_sink", "FDA 5-203.11", u"hand sink"),
    ("three_comp", "FDA 4-301.12", u"3-compartment sink for manual warewashing"),
    ("mop_sink", "FDA 5-203.13", u"service (mop) sink"),
]

# one of each group: (group name, keys that count, what to add, switch, code, why)
ANY_OF = [
    (u"refrigerator", ("reachin_ref1", "reachin_ref2"), "reachin_ref1", "FDA 4-301.11", u"refrigerated storage (41 F)"),
    (u"freezer", ("reachin_frz1", "reachin_frz2"), "reachin_frz1", "FDA 4-301.11 / 3-501.11", u"frozen storage"),
]
SOFT = ("hood_switch", "ss_panel", "heat_det", "horn_strobe", "dry_shelf", "mua_unit", "exh_fan", "grease_int", "insp_chamber", "light_switch", "reachin_frz1",
        "recept", "disconnect", "light")     # reported as warnings: may be there under another name or outside the room

# companion -> parent key, for the ODI Item Parent link the build writes
PARENT_KEY = {"ansul": "hood", "pull_station": "hood", "k_ext": "hood", "mua": "hood", "heat_det": "hood",
              "fuel_shutoff": "hood", "hood_switch": "hood", "horn_strobe": "hood", "ss_panel": "hood", "dry_shelf": "three_comp",
              "water_heater": "mop_sink", "baffle": "fryer"}


def _d(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])


def parent_of(sc, it):
    """The Inst `it` belongs with, or None."""
    if it.key == "floor_sink":
        role = it.role or "indirect waste"
        if role == "relief receptor":
            return _nearest(sc, it, ("water_heater",))
        if role == "floor drain":
            return _nearest(sc, it, ("hood",))
        keys = [k for k in it.serves if k in C.EQUIP] or [i.key for i in sc.insts if i.eq.indirect]
        return _nearest(sc, it, keys)
    pk = PARENT_KEY.get(it.key)
    return _nearest(sc, it, (pk,)) if pk else None


def _nearest(sc, it, keys):
    cands = [i for i in sc.insts if i.key in keys and i is not it]
    if not cands:
        return None
    c = it.centre()
    return min(cands, key=lambda i: L.rect_dist(i.body, it.body) + 0.001 * _d(i.centre(), c))


class Need(object):
    """A required item that is not in the room."""

    def __init__(self, key, ref, why, parent=None, required=True, count=1):
        self.key, self.ref, self.why, self.parent = key, ref, why, parent
        self.required = required            # by code (fail) - else only in the design (warn)
        self.count = count
        self.spot = None                    # a suggested Inst
        self.label = C.EQUIP[key].Label if key in C.EQUIP else key

    def __repr__(self):
        return "<Need {0} {1}>".format(self.key, "code" if self.required else "design")


def _present(sc, key):
    return [i for i in sc.insts if i.key == key]


def needs(sc):
    """What the room should have and does not: by code, by what is in it, and by its design (cfg)."""
    cfg = sc.cfg
    out = []
    keys = set(i.key for i in sc.insts)
    for key, ref, why in BASE:
        if key not in keys:
            out.append(Need(key, ref, why))
    for comp, parent, switch, ref, why in COMPANIONS:
        if switch is not None and not getattr(cfg, switch, True):
            continue
        if parent == "cooking":
            cook = [i for i in sc.insts if i.eq.hood == "required"]
            if cook and comp not in keys:
                out.append(Need(comp, ref, u"{0} ({1})".format(why, u", ".join(sorted(set(
                    i.label or i.eq.Label for i in cook))))))
            continue
        if parent == "indirect":
            for it in [i for i in sc.insts if i.eq.indirect]:
                dp = S.wall_point(it.wall, it.along, it.d, sc.W, sc.D)
                ok = any(_d(fs.centre(), dp) <= C.INDIRECT_MAX for fs in _present(sc, "floor_sink"))
                if not ok:
                    out.append(Need(comp, ref, u"{0} for the {1}".format(why, it.label or it.eq.Label), parent=it))
            continue
        par = _present(sc, parent)
        if comp == "mua_unit" and "mua" in keys:
            continue
        if comp in ("exh_fan", "mua_unit") and not getattr(cfg, "roof_units", True):
            continue
        if par and comp not in keys:
            out.append(Need(comp, ref, why, parent=par[0], required=comp not in SOFT))
    for _name, group, add, ref, why in ANY_OF:
        if not keys.intersection(group):
            out.append(Need(add, ref, why, required=add not in SOFT))
    if getattr(cfg, "switches", True) and "light_switch" not in keys:
        out.append(Need("light_switch", "IECC C405.2", u"light switch at the way in", required=False))
    if getattr(cfg, "lights", True) and "light" not in keys:
        out.append(Need("light", "FDA 6-303.11", u"50 fc where food is prepared", required=False))
    # power at every item that needs it
    if getattr(cfg, "receptacles", True):
        from commkitchen import elec as E
        power = [i for i in sc.insts if i.key in ("recept", "disconnect")]
        used = set()
        for it in sc.insts:
            if it.eq.mount not in (C.FLOOR, C.WALL) or not it.eq.kw:
                continue
            dev = E.outlet_of(sc, it, power, used)
            if dev is not None:
                used.add(id(dev))
                continue
            hard = L.hard_wired(cfg, it.key)
            out.append(Need("disconnect" if hard else "recept", "NEC 422.31" if hard else "NEC 210.8(B)",
                            u"{0} for the {1} ({2})".format(u"disconnect" if hard else u"GFCI receptacle",
                                                            it.label or it.eq.Label, E.rating(cfg, it.eq.kw)),
                            parent=it, required=False))
    # the design: items in the line / hot line the room no longer has
    want = {}
    for k in L.hot_keys(cfg):
        want[k] = want.get(k, 0) + 1
    for row in cfg.line or []:
        k, n = row[0], (row[1] if len(row) > 1 else 1)
        want[k] = want.get(k, 0) + int(n)
    have = {}
    for i in sc.insts:
        have[i.key] = have.get(i.key, 0) + 1
    listed = set(n.key for n in out)
    for k, n in sorted(want.items()):
        if k not in C.EQUIP or k in listed:
            continue
        short = n - have.get(k, 0)
        if short > 0:
            out.append(Need(k, u"Design", u"in the kitchen's design ({0} of {1} found)".format(have.get(k, 0), n),
                            required=False, count=short))
    return out


def packer_for(sc, floor_stage=False):
    """A layout Packer holding what is in the room, to try spots against the build's rules. floor_stage: only
    what the build has placed by the time it places floor items (the order of placement) - wall devices come
    later and fit around them."""
    P = L.Packer(sc.cfg, sc.W, sc.D)
    P.insts = [i for i in sc.insts if not (floor_stage and i.eq.mount in (C.WALLHIGH, C.CEILING, C.INFLOOR))]
    P.door = sc.door
    if sc.door is not None:
        P.door_keep = [r for _n, r in sc.door.zones(sc.W, sc.D, C.AISLE_MIN)]
    return P


def suggest(sc, needs_):
    """A spot (Need.spot, an Inst not in the scene) for each need, placed as the build would place it, one after
    another so two suggestions do not take the same wall. Returns the needs."""
    cfg, W, D = sc.cfg, sc.W, sc.D
    # floor items first, as the build places them, then everything else around them
    floor = [n for n in needs_ if n.key in C.EQUIP and C.EQUIP[n.key].mount in (C.FLOOR, C.WALL)]
    PF = packer_for(sc, floor_stage=True)
    for nd in floor:
        before = len(PF.insts)
        for _n in range(nd.count):
            PF.place_floor(nd.key, list(PF.walls))
        mine = [i for i in PF.insts[before:] if i.key == nd.key]
        nd.spot = mine[0] if mine else None
        nd.spots = mine
    P = packer_for(sc)
    for nd in floor:
        P.insts.extend(getattr(nd, "spots", []))
    # what the suggested items bring with them (a floor sink under a new 3-compartment sink)
    if floor:
        sc2 = S.Scene(cfg, W, D, sc.door, P.insts)
        have = set((n.key, id(n.parent)) for n in needs_)
        for n in needs(sc2):
            of = [f for f in floor if n.parent is not None and n.parent in getattr(f, "spots", [])]
            if of and (n.key, id(n.parent)) not in have:
                n.required = n.required and of[0].required     # only as needed as the item it is for
                needs_.append(n)
    sunk = []
    for nd in needs_:
        if nd in floor:
            continue
        before = len(P.insts)
        k = nd.key
        try:
            if k == "ansul":
                L.add_suppression(P, cfg, W, D)
            elif k == "pull_station":
                L.add_pull_station(P, cfg, W, D)
            elif k == "k_ext":
                L.add_k_ext(P, cfg, W, D)
            elif k == "water_heater":
                L.add_water_heater(P, cfg, W, D)
            elif k in ("fuel_shutoff", "hood_switch"):
                L.add_by_hood(P, cfg, W, D, k)
            elif k == "dry_shelf":
                L.add_dry_shelf(P, cfg, W, D)
            elif k == "light_switch":
                L.add_light_switch(P, cfg, W, D)
            elif k == "horn_strobe":
                L.add_strobe(P, cfg, W, D)
            elif k == "ss_panel":
                L.add_ss_panels(P, cfg, W, D)
            elif k == "grease_int":
                L.place_ggi(P, cfg, W, D)
            elif k == "insp_chamber":
                L.place_chamber(P, cfg, W, D)
            elif k in ("recept", "disconnect"):
                a = nd.parent.along
                P.insts.append(L.make(k, nd.parent.wall, a, W, D, cfg))
            elif k == "floor_sink":
                L.add_floor_sinks(P, cfg, W, D, drain=False, relief=False)
            elif k == "hood":
                cook = [i for i in P.insts if i.eq.hood == "required"]
                if cook:
                    wall = max(P.walls, key=lambda w: sum(1 for i in cook if i.wall == w))
                    on = [i for i in cook if i.wall == wall]
                    s0, s1 = S.span(wall, W, D)
                    lo = max(min(i.lo for i in on) - C.HOOD_OVERHANG, s0)
                    hi = min(max(i.hi for i in on) + C.HOOD_OVERHANG, s1)
                    w = min(L.stock_hood(hi - lo), s1 - s0)
                    a = min(max((lo + hi) / 2.0, s0 + w / 2.0), s1 - w / 2.0)
                    P.insts.append(L.make("hood", wall, a, W, D, cfg, w=w))
            elif k in C.EQUIP and C.EQUIP[k].mount == C.WALLHIGH:
                P.place_high(k, P.wall_spots(C.EQUIP[k].w))
        except Exception:
            pass
        new = P.insts[before:]
        mine = [i for i in new if i.key == k]
        if k == "floor_sink":                       # one call sets them all: each need takes the one it drains to
            sunk = sunk + mine
            p = nd.parent
            if sunk and p is not None:
                best = min(sunk, key=lambda i: _d(i.centre(), p.centre()))
                mine = [best] if _d(best.centre(), p.centre()) <= C.INDIRECT_MAX + p.w / 2.0 else []
            else:
                mine = sunk
        nd.spot = mine[0] if mine else None
    return needs_


def where(it, W, D):
    """'left wall, 3'-2" from the back corner' for a suggested Inst."""
    if it is None:
        return u"no free spot found - make room for it"
    wall = it.wall
    if it.source == "exterior":
        return u"outside the kitchen, on the {0} wall by the door".format(wall)
    s0, s1 = S.span(wall, W, D)
    lo, hi, Lw = it.lo - s0, it.hi - s0, s1 - s0
    names = (u"left", u"right") if S.horiz(wall) else (u"back", u"front")
    wall = {"end": u"hood wing end", "end2": u"side wing end"}.get(wall, wall)
    if lo <= Lw - hi:
        ref = u"{0} from the {1} corner".format(C.fmt_ft_in(max(lo, 0.0)), names[0])
    else:
        ref = u"{0} from the {1} corner".format(C.fmt_ft_in(max(Lw - hi, 0.0)), names[1])
    if it.eq.mount == C.BURIED:
        return u"outside, beyond the {0} wall".format(wall)
    if it.eq.mount in (C.CEILING, C.ROOF):
        return u"on the ceiling" if it.eq.mount == C.CEILING else u"on the roof"
    if it.eq.mount == C.INFLOOR:
        return u"in the floor in front of the {0} wall, {1}".format(wall, ref)
    return u"{0} wall, {1}".format(wall, ref)
