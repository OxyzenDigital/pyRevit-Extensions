# -*- coding: utf-8 -*-
"""Family specs of the ODI coffee station families, as data for the kitchen's family generator (commkitchen.famgen):
same primitives, same materials table, same version stamp. Pure Python.

Conventions (as the kitchen families):
    a machine: its back on y = 0, projecting toward -Y, centred on x = 0, standing on z = 0 (the counter). Its
               service stubs stick out behind it (+Y), into the gap it keeps from the wall: the drain and the water
               connection face down, where their pipes come up through the top
    a cabinet: its back on y = 0 (the chase side), standing on the floor
    in the floor, hanging above: centred on the origin
"""

from commkitchen import famspecs as FS
from commkitchen.famspecs import ELEC_PARAMS, FAMILY_VERSION, POWER, VERSION_PARAM, FamSpec
from coffeestation import catalog as C
from coffeestation import layout as L

FS.MATS.update({
    "cs_lam": ("ODI - CS Laminate Warm Grey", (176, 170, 160), 0),
    "cs_front": ("ODI - CS Laminate Walnut", (120, 84, 60), 0),
    "cs_solid": ("ODI - CS Solid Surface White", (236, 234, 228), 0),
    "cs_quartz": ("ODI - CS Quartz Grey", (150, 152, 156), 0),
    "cs_topl": ("ODI - CS Laminate Top", (205, 196, 180), 0),
    "cs_black": ("ODI - CS Black Plastic", (40, 40, 44), 0),
    "cs_lens": ("ODI - CS Light Lens", (255, 250, 225), 10),
    "cs_cup": ("ODI - CS Paper Cup", (250, 246, 236), 0),
})
TOP_MAT = {"solid": "cs_solid", "quartz": "cs_quartz", "steel": "steel", "laminate": "cs_topl"}
STD_CAB = (24.0, 32.5)                # depth, height of the cabinets the plain family names stand for


def _info(eq, key=None):
    p = [("ODI Code Reference", "text", False, eq.ref, None)]
    if eq.kw:
        p.append(("ODI Electric kW", "text", False, "{0:g}".format(eq.kw), None))
    for name, v in (("ODI Drain Size", eq.drain), ("ODI CW Size", eq.cw)):
        if v:
            p.append((name, "text", False, C.fmt_pipe(v), None))
    if eq.drain and eq.mount == C.COUNTER:
        p.append(("ODI Indirect Waste", "text", False, "Indirect to floor sink, air gap 2x pipe dia (IPC 802)", None))
    return p


def _done(sp):
    if any(c[0] == POWER for c in sp.connectors):
        sp.params += ELEC_PARAMS
    sp.params.append((VERSION_PARAM, "text", False, FAMILY_VERSION, None))
    return sp


def _machine(eq, body="steel", face="cs_black", top=None):
    """A counter machine: body, a dark dispensing recess with its drip tray, what stands on top, the stubs behind."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    p = [("box", -w, w, -d + 2.0, 0.0, 0.0, h, body, None)]
    if eq.controls:                                                       # the recess and the tray in front of it
        p.append(("box", -w + 1.0, w - 1.0, -d + 1.0, -d + 2.0, 2.0, min(eq.controls + 8.0, h - 2.0), face, None))
        p.append(("box", -w + 1.0, w - 1.0, -d, -d + 2.0, 0.0, 1.5, "steel", None))
    if top == "hopper":
        p.append(("box", -w + 2.0, w - 2.0, -d + 5.0, -3.0, h, h + 0.01 + 6.0, "glass", None))
    conns = []
    if eq.powered:
        n = len(p)
        p.append(("box", w - 5.0, w - 3.0, 0.0, 1.0, 9.0, 11.0, "cs_black", None))
        conns.append((POWER, None, n, (0, 1, 0)))
    if eq.drain:
        x = -min(3.0, eq.w / 4.0)
        n = len(p)
        p.append(("box", x - 0.75, x + 0.75, 0.0, 2.0 * L.DRAIN_STUB, L.STUB_Z, L.STUB_Z + 1.5, "cs_black", None))
        conns.append(("Sanitary", eq.drain, n, (0, 0, -1)))
    if eq.cw:
        x = min(3.0, eq.w / 4.0)
        p.append(("box", x - 0.5, x + 0.5, 0.0, L.CW_STUB - 0.75, L.STUB_Z, L.STUB_Z + 1.0, "steel", None))
        n = len(p)
        p.append(("box", x - 0.5, x + 0.5, L.CW_STUB - 0.75, L.CW_STUB + 0.75, L.STUB_Z, L.STUB_Z + 1.0, "steel", None))
        conns.append(("DomesticColdWater", eq.cw, n, (0, 0, -1)))
    return _done(FamSpec(eq.family, eq.cat, p, params=_info(eq), connectors=conns, desc=eq.label))


def _simple(eq, prims, conns=()):
    return _done(FamSpec(eq.family, eq.cat, prims, params=_info(eq), connectors=list(conns), desc=eq.label))


def _power_stub(eq, p, conns, z=5.0):
    if eq.powered:
        w = eq.w / 2.0
        n = len(p)
        p.append(("box", w - 5.0, w - 3.0, 0.0, 1.0, z, z + 2.0, "cs_black", None))
        conns.append((POWER, None, n, (0, 1, 0)))


def _case(eq):
    """A display case: a base, glass above it."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    base = min(6.0, h / 3.0)
    p = [("box", -w, w, -d, 0.0, 0.0, base, "steel", None),
         ("box", -w + 0.5, w - 0.5, -d + 0.5, -0.5, base, h - 1.0, "glass", None),
         ("box", -w, w, -d, 0.0, h - 1.0, h, "steel", None)]
    conns = []
    _power_stub(eq, p, conns, 2.0)
    return _simple(eq, p, conns)


def _rack(eq):
    """An organizer: a tray, a back, two shelves."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    return _simple(eq, [("box", -w, w, -d, 0.0, 0.0, 1.0, "cs_black", None),
                        ("box", -w, w, -1.0, 0.0, 1.0, h, "cs_black", None),
                        ("box", -w + 0.5, w - 0.5, -d + 1.0, -1.0, h / 2.0, h / 2.0 + 0.5, "cs_black", None),
                        ("box", -w + 1.0, w - 1.0, -d + 1.5, -1.5, 1.0, h / 2.0 - 1.0, "cs_cup", None)])


def _bowls(eq):
    """A base with clear bowls on it."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    n = max(1, int(round(eq.w / 7.5)))
    bw = (eq.w - 1.0) / n
    p = [("box", -w, w, -d + 2.0, 0.0, 0.0, h * 0.45, "steel", None),
         ("box", -w + 1.0, w - 1.0, -d, -d + 2.0, 0.0, 1.5, "steel", None)]
    p += [("box", -w + 0.5 + k * bw + 0.5, -w + 0.5 + (k + 1) * bw - 0.5, -d + 2.5, -1.0, h * 0.45, h, "glass", None)
          for k in range(n)]
    conns = []
    _power_stub(eq, p, conns)
    return _simple(eq, p, conns)


def _well(eq):
    """A drop-in well with a grate, its drain stub behind as a machine's."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    x = -min(3.0, eq.w / 4.0)
    p = [("box", -w, w, -d, 0.0, 0.0, 0.5, "steel", None),
         ("box", -w + 1.0, w - 1.0, -d + 1.0, -1.0, 0.5, h, "steel", None),
         ("box", x - 0.75, x + 0.75, 0.0, 2.0 * L.DRAIN_STUB, L.STUB_Z, L.STUB_Z + 1.5, "cs_black", None),
         ("box", x - 0.5, x + 0.5, -1.0, 0.0, 0.5, L.STUB_Z + 1.5, "cs_black", None)]
    return _simple(eq, p, [("Sanitary", eq.drain, 2, (0, 0, -1))])


LOOKS = {"case": _case, "rack": _rack, "bowls": _bowls, "well": _well}
STYLE = {"btc": {"top": "hopper", "body": "dark"}, "capp": {"body": "dark"}, "frozen": {"body": "dark"},
         "frozen_2": {"body": "dark"}, "creamer": {"body": "white"}, "nitro": {"body": "dark"},
         "soft_serve": {"body": "white"}, "shake": {"body": "dark"}}
OWN = ("microwave", "cup_rack", "cup_tubes", "lid_rack", "condiment", "trash")       # drawn one by one below


def equipment_specs():
    E = C.EQUIP
    s = {}
    for k, eq in E.items():
        if eq.mount != C.COUNTER or k in OWN or eq.family is None:
            continue
        s[eq.family] = LOOKS[eq.look](eq) if eq.look in LOOKS else _machine(eq, **STYLE.get(k, {}))
    eq = E["microwave"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d, 0.0, 0.5, eq.h, "steel", None),
                                ("box", -w + 1.0, w - 6.0, -eq.d - 0.5, -eq.d, 1.5, eq.h - 1.0, "cs_black", None),
                                ("box", w - 5.0, w - 3.0, 0.0, 1.0, 5.0, 7.0, "cs_black", None)],
                           [(POWER, None, 2, (0, 1, 0))])
    eq = E["cup_rack"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d, 0.0, 0.0, 1.0, "cs_black", None),
                                ("box", -w, w, -1.0, 0.0, 1.0, eq.h, "cs_black", None)] +
                           [("cylz", -w + 2.0 + 4.0 * k, -eq.d + 3.0 + 3.5 * r, 1.75, 1.0, 14.0 - 2.0 * r, "cs_cup", None)
                            for k in range(4) for r in range(3)])
    eq = E["cup_tubes"]
    s[eq.family] = _simple(eq, [("box", -eq.w / 2.0, eq.w / 2.0, -eq.d, 0.0, 0.0, 0.25, "steel", None)] +
                           [("cylz", (k - 1) * 7.125, -eq.d / 2.0, 2.875, -23.25, 0.5, "steel", None) for k in range(3)] +
                           [("cylz", (k - 1) * 7.125, -eq.d / 2.0, 2.0, 0.5, 1.5, "cs_cup", None) for k in range(3)])
    eq = E["lid_rack"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d, 0.0, 0.0, 1.0, "cs_black", None),
                                ("box", -w, w, -1.0, 0.0, 1.0, eq.h, "cs_black", None),
                                ("box", -w, -w + 0.5, -eq.d, -1.0, 1.0, eq.h, "cs_black", None),
                                ("box", w - 0.5, w, -eq.d, -1.0, 1.0, eq.h, "cs_black", None)] +
                           [("box", -w + 0.5, w - 0.5, -eq.d + 1.0, -1.0, 5.0 * k, 5.0 * k + 0.5, "cs_black", None)
                            for k in (1, 2)])
    eq = E["condiment"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d, 0.0, 0.0, 4.0, "cs_black", None),
                                ("box", -w + 1.0, w - 1.0, -eq.d + 1.0, -1.0, 4.0, eq.h, "cs_cup", None)])
    eq = E["trash"]
    s[eq.family] = _simple(eq, [("cylz", 0.0, -eq.d / 2.0, 4.0, 0.0, 0.25, "steel", None),
                                ("cylz", 0.0, -eq.d / 2.0, 3.0, -8.0, 0.3, "cs_black", None)])
    eq = E["filter"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d, 0.0, eq.h - 4.0, eq.h - 1.0, "steel", None),
                                ("cylz", -4.0, -eq.d / 2.0, 2.25, 0.0, eq.h - 4.0, "white", None),
                                ("cylz", 4.0, -eq.d / 2.0, 2.25, 0.0, eq.h - 4.0, "white", None),
                                ("box", -0.75, 0.75, -eq.d / 2.0 - 0.75, -eq.d / 2.0 + 0.75, eq.h - 1.0, eq.h, "steel", None)],
                           [("DomesticColdWater", eq.cw, 3, (0, 0, 1))])
    eq = E["pendant"]
    w = eq.w / 2.0
    s[eq.family] = _simple(eq, [("box", -w, w, -eq.d / 2.0, eq.d / 2.0, 0.0, 0.5, "cs_lens", None),
                                ("box", -w, w, -eq.d / 2.0, eq.d / 2.0, 0.5, eq.h, "cs_black", None),
                                ("box", -1.0, 1.0, -1.0, 1.0, eq.h, eq.h + 1.0, "cs_black", None)],
                           [(POWER, None, 2, (0, 0, 1))])
    eq = E["downlight"]
    s[eq.family] = _simple(eq, [("cylz", 0.0, 0.0, 3.5, 0.0, 0.25, "cs_lens", None),
                                ("cylz", 0.0, 0.0, 3.25, 0.25, eq.h, "steel", None)],
                           [(POWER, None, 1, (0, 0, 1))])
    return s


# ---------------------------------------------------------------------------------------------------------------------
# Casework
# ---------------------------------------------------------------------------------------------------------------------
def cabinet_name(kind, w, mat, d, h):
    n = C.cabinet_family(kind, w, mat)
    if abs(d - STD_CAB[0]) > 0.01 or abs(h - STD_CAB[1]) > 0.01:
        n += u" D{0:g} H{1:g}".format(d, h)
    return n


def cab_depth(cfg, c):
    """A cabinet's depth: the corner cabinet of an outside corner has no chase behind it and fills the square."""
    return cfg.cab_d + (cfg.chase if getattr(c, "deep", False) else 0.0)


def cabinet_spec(kind, w, mat, d, h):
    """A base cabinet w wide, d deep, h high (to the underside of the top), its back on y = 0."""
    box, front = ("steel", "steel") if mat == "steel" else ("cs_lam", "cs_front")
    x, T, F = w / 2.0, C.TOE_H, 0.75
    name = cabinet_name(kind, w, mat, d, h)
    d = d - F                                     # the fronts are within the depth
    p = []
    if kind == "filler":
        p = [("box", -x, x, -d - F, -d, 0.0, h, front, None)]
    elif kind == "corner":                        # closed: a toe kick, a box, a plain panel on its face
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "cs_black", None),
             ("box", -x, x, -d, 0.0, T, h, box, None),
             ("box", -x + 0.125, x - 0.125, -d - F, -d, T + 0.125, h - 0.125, front, None)]
    elif kind == "utility":                       # open to the front and the back: the floor sink and the filter
        p = [("box", -x, -x + F, -d, 0.0, 0.0, h, box, None),
             ("box", x - F, x, -d, 0.0, 0.0, h, box, None),
             ("box", -x + F, x - F, -d, -d + F, h - 4.0, h, box, None)]
    else:
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "cs_black", None),
             ("box", -x, x, -d, 0.0, T, h, box, None)]
        if kind == "drawers":
            n = 4
            dh = (h - T - 0.25) / n
            for k in range(n):
                z = T + 0.125 + k * dh
                p.append(("box", -x + 0.125, x - 0.125, -d - F, -d, z, z + dh - 0.125, front, None))
                p.append(("box", -3.0, 3.0, -d - F - 1.0, -d - F, z + dh - 2.0, z + dh - 1.5, "steel", None))
        else:
            n = 1 if w <= 21.0 else 2
            dw = w / n
            for k in range(n):
                a = -x + k * dw
                p.append(("box", a + 0.125, a + dw - 0.125, -d - F, -d, T + 0.125, h - 0.125, front, None))
                hx = a + dw - 2.0 if (n == 2 and k == 0) else a + 1.5
                p.append(("box", hx, hx + 0.5, -d - F - 1.0, -d - F, h - 9.0, h - 3.0, "steel", None))
            if kind == "trash":
                p.append(("box", -5.0, 5.0, -d - F - 0.25, -d - F, h - 12.0, h - 5.0, "steel", None))
    return _done(FamSpec(name, "casework", p, params=[
        ("ODI Code Reference", "text", False, {
            "utility": u"Open bay: floor sink readily accessible (IPC 802.4); water filter, shutoff",
            "corner": u"Corner of an L: closed, nothing stored that needs reaching",
            "trash": u"Bin under the counter chute"}.get(kind, u"NSF/ANSI 2 or equal: smooth, sealed, cleanable"),
         None)], desc=C.CAB_KINDS[kind]))


def top_spec(mat, cfg):
    return _done(FamSpec(C.top_family(mat), "casework", [
        ("pbox", "wall", 96.0, cfg.counter_d, cfg.cab_h, cfg.counter_h, TOP_MAT[mat],
         "Counter Length", "Counter Depth", "Counter Underside", "Counter Top"),
    ], params=[
        ("Counter Length", "length", True, 96.0, None),
        ("Counter Depth", "length", True, cfg.counter_d, None),
        ("Counter Thickness", "length", True, cfg.top_t, None),
        ("Counter Top", "length", True, cfg.counter_h, None),
        ("Counter Underside", "length", True, cfg.cab_h, "Counter Top - Counter Thickness"),
        ("ODI Code Reference", "text", False, C.TOP_NOTES[mat], None),
    ], desc=u"Countertop, " + C.TOP_NAMES[mat]))


def splash_spec(mat, cfg):
    return _done(FamSpec(C.splash_family(mat), "casework", [
        ("pbox", "wall", 96.0, 0.75, cfg.counter_h, cfg.counter_h + cfg.splash_h, TOP_MAT[mat],
         "Splash Length", "Splash Depth", "Splash Bottom", "Splash Top"),
    ], params=[
        ("Splash Length", "length", True, 96.0, None),
        ("Splash Depth", "length", False, 0.75, None),
        ("Splash Height", "length", True, cfg.splash_h, None),
        ("Splash Bottom", "length", True, cfg.counter_h, None),
        ("Splash Top", "length", True, cfg.counter_h + cfg.splash_h, "Splash Bottom + Splash Height"),
        ("ODI Code Reference", "text", False, u"Sealed to the top and the wall finish (FDA 4-402.12)", None),
    ], desc=u"Backsplash, " + C.TOP_NAMES[mat]))


def specs_for(st, skip=(), skip_cabs=()):
    """{family name: spec} of everything the station places. The floor sink and the receptacle are the kitchen's.
    skip: kinds placed as your own family, which need none."""
    cfg = st.cfg
    eqs = equipment_specs()
    ck = FS.cached_specs()
    out = {}
    for i in st.items:
        n = i.eq.family
        if i.key in skip:
            continue
        if n in eqs:
            out[n] = eqs[n]
        elif n in ck:
            out[n] = ck[n]
    for c in st.cabs:
        if c.kind in skip_cabs:                   # a prepared vendor cabinet stands there
            continue
        sp = cabinet_spec(c.kind, c.w, cfg.cab_mat, cab_depth(cfg, c), cfg.cab_h)
        out[sp.name] = sp
    out[C.top_family(cfg.top_mat)] = top_spec(cfg.top_mat, cfg)
    if cfg.splash_h > 0.0:
        out[C.splash_family(cfg.top_mat)] = splash_spec(cfg.top_mat, cfg)
    if st.ret is not None:                        # the return of an L
        out.update(specs_for(st.ret, skip, skip_cabs))
    return out
