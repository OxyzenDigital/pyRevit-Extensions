# -*- coding: utf-8 -*-
"""Family specs of the ODI commercial kitchen families - pure Python (no Revit), so the MEP planner and the
tests read the same connector positions Revit builds.

Conventions (all families):
    against a wall: wall face on y = 0, the item projects toward -Y, centred on x = 0
    in the floor / on the ceiling / on the roof: centred on the origin
    heights are modelled above the placement level (ceiling items: above their own origin)

Primitive tuples (inches):
    ("box", x0, x1, y0, y1, z0, z1, mat, vis_param)      ("cylz", cx, cy, r, z0, z1, mat, vis_param)
    ("pbox", "wall", w, d, z0, z1, mat, w_param, d_param, start_param, end_param)
Connectors: (system, dia_in, prim_index, face_normal)
"""

from commkitchen import catalog as C

FAMILY_VERSION = "8"
VERSION_PARAM = "ODI Family Version"
GENERATED_MAKER = "ODI Generic"
DUCT_SYSTEMS = ("SupplyAir", "ReturnAir", "ExhaustAir")
POWER = "Power"
GAS = "OtherPipe"            # Revit has no gas pipe system class: Other

MATS = {
    "steel": ("ODI - CK Stainless Steel", (192, 196, 200), 0),
    "dark": ("ODI - CK Black Steel", (55, 58, 62), 0),
    "white": ("ODI - CK White Enamel", (240, 240, 236), 0),
    "red": ("ODI - CK Fire Red", (200, 30, 30), 0),
    "blue": ("ODI - CK Cold Blue", (90, 140, 210), 0),
    "water": ("ODI - CK Water", (120, 180, 220), 40),
    "wood": ("ODI - CK Shelf Wire", (170, 170, 170), 0),
    "glass": ("ODI - CK Glass", (200, 220, 230), 30),
}


class FamSpec(object):
    def __init__(self, name, cat, prims, params=None, connectors=None, subcat=None, desc=""):
        self.name = name
        self.cat = cat
        self.prims = prims
        self.params = params or []
        self.connectors = connectors or []
        self.subcat = subcat
        self.desc = desc





# ---------------------------------------------------------------------------
# Kitchen family specs (inches). Primitive tuples:
#   ("box", x0, x1, y0, y1, z0, z1, mat, vis_param)      ("cylz", cx, cy, r, z0, z1, mat, vis_param)
#   ("pbox", "wall", w, d, z0, z1, mat, w_param, d_param, start_param, end_param)
# Connectors: (system, dia_in, prim_index, face_normal)
# ---------------------------------------------------------------------------
def _info(eq):
    p = [("ODI Code Reference", "text", False, eq.ref, None),
         ("ODI Kitchen Item", "text", False, eq.key, None)]
    if eq.gas:
        p.append(("ODI Gas Input Btuh", "text", False, "{0:,.0f}".format(eq.gas), None))
        p.append(("ODI Gas Regulator", "text", False, "Own appliance regulator, shutoff valve and sediment trap "
                                                      "(IFGC 410, 409.5, 408.4)", None))
    if eq.kw:
        p.append(("ODI Electric kW", "text", False, "{0:g}".format(eq.kw), None))
    for name, v in (("ODI Drain Size", eq.drain), ("ODI CW Size", eq.cw), ("ODI HW Size", eq.hw)):
        if v:
            p.append((name, "text", False, C.fmt_pipe(v), None))
    if eq.indirect:
        p.append(("ODI Indirect Waste", "text", False, "Indirect to floor sink, air gap 2x pipe dia (IPC 802)", None))
    if eq.dfu:
        # what the kitchen tool sizes the floor sinks, drains, vents and interceptor from: edit it to the fixture's own
        p.append(("ODI DFU", "text", False, "{0:g}".format(eq.dfu), None))
        if eq.drain and not eq.indirect:
            from commkitchen import drainage as DR
            p.append(("ODI Vent Size", "text", False, C.fmt_pipe(DR.vent_size(eq.drain)) +
                      " min. (IPC 906.2: half the drain, not under 1-1/4\")", None))
    return p


def _legs(w, d, h=6.0, inset=1.5, r=0.75, mat="steel"):
    x, y = w / 2.0 - inset, d - inset
    return [("cylz", sx * x, -yy, r, 0.0, h, mat, None) for sx in (-1, 1) for yy in (inset, y)]


def _stub(x, z, y=-1.0, s=1.0, mat="steel"):
    """Small service stub on the back face (connector host): face +Y at y = 0."""
    return ("box", x - s, x + s, y, 0.0, z - s, z + s, mat, None)


def _spec(eq, prims, conns=(), extra=()):
    return FamSpec(eq.family, eq.cat, prims, params=_info(eq) + list(extra), connectors=list(conns), desc=eq.Label)


def _cook(eq, top_mat="dark", stand=0.0, flue=False):
    """Hood appliance: legs / stand, cabinet, cooking top, backsplash or flue; gas or power stub at the back."""
    w, d, h = eq.w / 2.0, eq.d, eq.h
    p = _legs(eq.w, d, 6.0)
    top = 36.0
    if stand:
        p.append(("box", -w, w, -d, 0.0, stand - 1.5, stand, "steel", None))   # stand top
        p.append(("box", -w, w, -d + 2.0, -2.0, 8.0, 9.0, "steel", None))      # undershelf
        p.append(("box", -w + 0.5, w - 0.5, -d + 0.5, -1.0, stand, top - 1.0, "steel", None))
    else:
        p.append(("box", -w, w, -d, 0.0, 6.0, top - 1.0, "steel", None))
    p.append(("box", -w + 0.5, w - 0.5, -d + 1.0, -4.0, top - 1.0, top, top_mat, None))
    p.append(("box", -w, w, -4.0, 0.0, top - 1.0, h, "steel", None))           # backsplash / flue riser
    n = len(p)
    if eq.gas:
        p.append(_stub(-w + 3.0, 10.0))
        conns = [(GAS, 0.75, n, (0, 1, 0))]
        p.append(("box", -w + 2.4, -w + 3.6, -3.0, -1.0, 9.4, 10.6, "red", None))      # appliance shutoff valve
        p.append(("cylz", -w + 3.0, -5.0, 2.0, 8.5, 11.5, "dark", None))               # its own gas regulator
        p.append(("cylz", -w + 3.0, -5.0, 1.0, 11.5, 13.0, "steel", None))             # regulator vent / cap
    else:
        p.append(_stub(-w + 3.0, 14.0))
        conns = [(POWER, None, n, (0, 1, 0))]
    return _spec(eq, p, conns)


def _counter(eq, top=36.0, rail=0.0, mat="steel", cabinet=False, cold=False):
    w, d = eq.w / 2.0, eq.d
    p = _legs(eq.w, d, 6.0)
    if cabinet:
        p.append(("box", -w, w, -d, 0.0, 6.0, top - 1.5, "steel", None))
        p.append(("box", -w + 1.0, w - 1.0, -d - 0.25, -d, 10.0, top - 4.0, "blue" if cold else "steel", None))
    else:
        p.append(("box", -w + 1.0, w - 1.0, -d + 1.0, -1.0, 8.0, 9.0, mat, None))     # undershelf
        p += [("cylz", sx * (w - 1.5), -yy, 0.8, 6.0, top - 1.5, "steel", None)
              for sx in (-1, 1) for yy in (1.5, d - 1.5)]
    p.append(("box", -w, w, -d, 0.0, top - 1.5, top, mat, None))
    if rail:
        p.append(("box", -w, w, -12.0, 0.0, top, rail, "glass" if cold else "steel", None))
    else:
        p.append(("box", -w, w, -1.0, 0.0, top, top + 4.0, "steel", None))
    n = len(p)
    p.append(_stub(w - 3.0, 14.0))
    return _spec(eq, p, [(POWER, None, n, (0, 1, 0))] if eq.kw else [])


def _cabinet(eq, mat="steel", door_mat="blue", doors=1):
    w, d, h = eq.w / 2.0, eq.d, eq.h
    p = _legs(eq.w, d, 5.0)
    p.append(("box", -w, w, -d + 1.0, 0.0, 5.0, h, mat, None))
    dw = eq.w / doors
    for i in range(doors):
        x0 = -w + i * dw
        p.append(("box", x0 + 0.5, x0 + dw - 0.5, -d, -d + 1.0, 6.0, h - 8.0, door_mat, None))
    n = len(p)
    p.append(_stub(w - 3.0, h - 4.0))
    return _spec(eq, p, [(POWER, None, n, (0, 1, 0))])


GUARDS = [("Splash Guard Left", "yesno", True, 0, None), ("Splash Guard Right", "yesno", True, 0, None)]


def _guards(w, d, z0, z1):
    """Splash guards at both ends, shown when ticked."""
    return [("box", -w, -w + 0.25, -d, 0.0, z0, z1, "steel", "Splash Guard Left"),
            ("box", w - 0.25, w, -d, 0.0, z0, z1, "steel", "Splash Guard Right")]


def _sink(eq):
    """Sink on legs: bowls (lowered boxes), drainboards, 8\" backsplash; drain under the first bowl."""
    w, d = eq.w / 2.0, eq.d
    p = _legs(eq.w, d, 6.0)
    bowl, n_b, db = C.bowl_width(eq, eq.w), eq.bowls, eq.drainboard
    span = n_b * bowl
    x0 = -span / 2.0 if eq.key != "prep_sink" else -w
    if eq.key == "three_comp":
        p.append(("box", -w, -w + db, -d, 0.0, 33.0, 35.0, "steel", None))
        p.append(("box", w - db, w, -d, 0.0, 33.0, 35.0, "steel", None))
    elif db:
        p.append(("box", x0 + span, w, -d, 0.0, 33.0, 35.0, "steel", None))
    for i in range(n_b):
        a = x0 + i * bowl
        p.append(("box", a + 0.5, a + bowl - 0.5, -d + 2.0, -3.0, 36.0 - eq.bowl_depth, 36.0, "steel", None))
        p.append(("box", a + 1.5, a + bowl - 1.5, -d + 3.0, -4.0, 35.0, 35.5, "water", None))
    p.append(("box", -w, w, -2.0, 0.0, 33.0, eq.h, "steel", None))
    bowls = [i for i, pr in enumerate(p) if pr[0] == "box" and pr[5] == 36.0 - eq.bowl_depth]
    p.append(_stub(-2.0, 40.0, y=-1.0, s=0.5))       # HW
    p.append(_stub(2.0, 40.0, y=-1.0, s=0.5))        # CW
    n = len(p)
    p += _guards(w, d, 36.0, 36.0 + C.SPLASH_HEIGHT)
    if eq.key == "three_comp":                        # every bowl drains on its own to the floor sink
        drains = [("Sanitary", eq.bowl_drain, i, (0, 0, -1)) for i in bowls]
    else:
        drains = [("Sanitary", eq.drain, bowls[0], (0, 0, -1))]
    return _spec(eq, p, drains + [("DomesticHotWater", eq.hw, n - 2, (0, 1, 0)),
                                  ("DomesticColdWater", eq.cw, n - 1, (0, 1, 0))], GUARDS)


# duct connector sizes (in): a duct joins a connector of the same size
EXH_NECK = 20.0          # hood collar and exhaust fan inlet
MAU_NECK = 20.0          # makeup air unit discharge (main sized for ~1,000 fpm at 2,000 cfm)
RTU_SUP, RTU_RET = 14.0, 16.0
SUP_NECK, RET_NECK = RTU_SUP, RTU_RET   # terminal necks match their mains: no transitions
GGI_INLET_BELOW_TOP = 18.0


def ggi_spec(gal):
    """Precast gravity grease interceptor: top at grade (z = 0), toward -Y away from the building wall;
    inlet on the face toward the building (+Y), outlet on the far face, two 24\" manholes."""
    W, L, H = C.GGI_DIMS[gal]
    w = W / 2.0
    zi = -GGI_INLET_BELOW_TOP
    zo = zi - C.GGI_INLET_DROP
    p = [("box", -w, w, -L, 0.0, -H, 0.0, "dark", None),
         ("cylz", 0.0, -14.0, 12.0, 0.0, 2.0, "steel", None),
         ("cylz", 0.0, -L + 14.0, 12.0, 0.0, 2.0, "steel", None),
         ("box", -2.5, 2.5, 0.0, 2.0, zi - 2.5, zi + 2.5, "dark", None),         # inlet stub
         ("box", -2.5, 2.5, -L - 2.0, -L, zo - 2.5, zo + 2.5, "dark", None)]     # outlet stub
    return FamSpec(C.ggi_family(gal), "plumbing", p, params=[
        ("ODI Code Reference", "text", False, C.EQUIP["grease_int"].ref, None),
        ("ODI Kitchen Item", "text", False, "grease_int", None),
        ("ODI Capacity Gal", "text", False, str(gal), None),
    ], connectors=[("Sanitary", 4.0, 3, (0, 1, 0)), ("Sanitary", 4.0, 4, (0, -1, 0))],
        desc=u"Gravity grease interceptor {0} gal, precast concrete (buried)".format(gal))


def chamber_spec():
    """Precast inspection / sampling chamber: top at grade (z = 0), toward -Y away from the building; inlet on the
    face toward the interceptor (+Y), outlet on the far face at the same invert (a sample tee between), 24\" lid."""
    eq = C.EQUIP["insp_chamber"]
    w, L, H = eq.w / 2.0, eq.d, eq.h
    zi = -GGI_INLET_BELOW_TOP
    p = [("box", -w, w, -L, 0.0, -H, 0.0, "dark", None),
         ("cylz", 0.0, -L / 2.0, 12.0, 0.0, 2.0, "steel", None),
         ("box", -2.5, 2.5, 0.0, 2.0, zi - 2.5, zi + 2.5, "dark", None),          # inlet stub
         ("box", -2.5, 2.5, -L - 2.0, -L, zi - 2.5, zi + 2.5, "dark", None)]      # outlet stub
    return FamSpec(eq.family, "plumbing", p, params=_info(eq),
                   connectors=[("Sanitary", 4.0, 2, (0, 1, 0)), ("Sanitary", 4.0, 3, (0, -1, 0))], desc=eq.Label)


TRAP_FAMILY = "ODI - CK P-Trap 3in"
TRAP_SEAL = 3.0          # IPC 1002.4: 2"-4" liquid seal
TRAP_REACH = 9.0         # inlet centre to outlet face, horizontal
TRAP_DROP = 3.0          # outlet centreline below the inlet face


def trap_spec(dia=3.0):
    """P-trap (pipe accessory): inlet face on top at the origin (+Z), U below, outlet face toward -Y,
    TRAP_DROP below the inlet. Placed with local -Y turned to the trap arm direction."""
    r = dia / 2.0 + 0.25
    dip = -(TRAP_DROP + TRAP_SEAL + dia)
    p = [("cylz", 0.0, 0.0, r, dip + r, 0.0, "dark", None),                          # inlet leg
         ("box", -r, r, -TRAP_REACH + 3.0 - r, r, dip - r, dip + r, "dark", None),   # U bend
         ("cylz", 0.0, -TRAP_REACH + 3.0, r, dip, -TRAP_DROP + r, "dark", None),     # outlet leg (weir)
         ("box", -r, r, -TRAP_REACH, -TRAP_REACH + 3.0, -TRAP_DROP - r, -TRAP_DROP + r, "dark", None)]
    return FamSpec(TRAP_FAMILY, "pipeacc", p, params=[
        ("ODI Code Reference", "text", False, u"IPC 1002.1 / 1002.4: P-trap, {0:g}\" seal".format(TRAP_SEAL), None),
        ("ODI Kitchen Item", "text", False, "p_trap", None),
    ], connectors=[("Sanitary", dia, 0, (0, 0, 1)), ("Sanitary", dia, 3, (0, -1, 0))],
        desc=u"P-trap {0:g}\"".format(dia))


# instance parameters the power connector is tied to (one circuit: its volts, poles and load), and the circuit texts
P_VOLT, P_POLES, P_VA, P_CIRCUIT, P_BREAKER = ("ODI Voltage", "ODI Poles", "ODI Load", "ODI Circuit", "ODI Breaker")
ELEC_PARAMS = [(P_VOLT, "volt", True, 120.0, None), (P_POLES, "poles", True, 1, None), (P_VA, "va", True, 0.0, None),
               (P_CIRCUIT, "text", True, "", None), (P_BREAKER, "text", True, "", None)]

_CACHE = []


def cached_specs():
    """build_specs() once per session (read only)."""
    if not _CACHE:
        _CACHE.append(build_specs())
    return _CACHE[0]


def build_specs():
    E = C.EQUIP
    specs = {}
    for k in ("fryer", "griddle24", "griddle36", "charbroil24", "hotplate12", "range36"):
        eq = E[k]
        stand = 24.0 if k in ("griddle24", "griddle36", "charbroil24", "hotplate12") else 0.0
        specs[eq.family] = _cook(eq, "dark", stand)
    eq = E["pizza_conv"]
    w = eq.w / 2.0
    specs[eq.family] = _spec(eq, _legs(eq.w, eq.d, 6.0) + [
        ("box", -w, w, -eq.d, 0.0, 22.5, 24.0, "steel", None),
        ("box", -w + 4.0, w - 4.0, -eq.d + 2.0, -2.0, 24.0, 42.0, "steel", None),
        ("box", -w, w, -eq.d + 6.0, -6.0, 30.0, 31.0, "dark", None),        # conveyor belt
        ("box", -w + 4.0, w - 4.0, -6.0, 0.0, 42.0, eq.h, "steel", None),
        _stub(w - 3.0, 30.0)], [(POWER, None, 8, (0, 1, 0))])
    eq = E["fry_dump"]
    specs[eq.family] = _counter(eq, 36.0, 40.0, cabinet=True)
    eq = E["baffle"]
    specs[eq.family] = _spec(eq, [("box", -0.125, 0.125, -eq.d, 0.0, 30.0, eq.h, "steel", None)])

    # Hood: parametric length (instance), fixed depth / height; filters, ANSUL nozzle bar, exhaust collar(s)
    eq = E["hood"]
    specs[eq.family] = hood_spec(1, EXH_NECK, 0.0, eq.family)

    # Stainless wall finish: parametric width, 4" to 80" AFF
    eq = E["ss_panel"]
    specs[eq.family] = FamSpec(eq.family, eq.cat, [
        ("pbox", "wall", eq.w, eq.d, eq.z0, eq.h, "steel", "Panel Width", "Panel Depth", "Panel Bottom", "Panel Top"),
    ], params=[
        ("Panel Width", "length", True, eq.w, None),
        ("Panel Depth", "length", False, eq.d, None),
        ("Panel Bottom", "length", True, eq.z0, None),
        ("Panel Top", "length", True, eq.h, None),
        ("ODI Code Reference", "text", False, eq.ref, None),
        ("ODI Kitchen Item", "text", False, eq.key, None),
    ], desc=eq.Label)

    def wallbox(eq, mat, conns_kind=None, extra_prims=()):
        w = eq.w / 2.0
        p = [("box", -w, w, -eq.d, 0.0, eq.z0, eq.h, mat, None)] + list(extra_prims)
        conns = []
        if conns_kind == POWER:
            conns = [(POWER, None, 0, (0, 1, 0))]
        return _spec(eq, p, conns)

    specs[E["ansul"].family] = wallbox(E["ansul"], "red")
    specs[E["pull_station"].family] = wallbox(E["pull_station"], "red")
    for k in ("fuel_shutoff", "hood_switch", "light_switch"):
        eq = E[k]
        w = eq.w / 2.0
        specs[eq.family] = wallbox(eq, "red" if k == "fuel_shutoff" else "white", None, [
            ("box", -0.5, 0.5, -eq.d - 0.5, -eq.d, (eq.z0 + eq.h) / 2.0 - 1.0, (eq.z0 + eq.h) / 2.0 + 1.0, "dark", None)])
    eq = E["disconnect"]
    specs[eq.family] = wallbox(eq, "steel", None, [("box", eq.w / 2.0, eq.w / 2.0 + 1.0, -3.0, -1.0, 59.0, 63.0, "red",
                                                    None)])
    specs[E["horn_strobe"].family] = wallbox(E["horn_strobe"], "red", POWER)
    eq = E["k_ext"]
    specs[eq.family] = _spec(eq, [("cylz", 0.0, -4.0, 3.5, eq.z0, eq.h - 4.0, "red", None),
                                  ("box", -1.0, 1.0, -5.0, -3.0, eq.h - 4.0, eq.h, "dark", None),
                                  ("box", -2.0, 2.0, -1.0, 0.0, eq.z0 + 8.0, eq.z0 + 12.0, "dark", None)])

    specs[E["prep_table48"].family] = _counter(E["prep_table48"], 36.0, 43.0, cabinet=True, cold=True)
    specs[E["food_display48"].family] = _counter(E["food_display48"], 36.0, 52.0, cabinet=True, cold=True)
    specs[E["worktable48"].family] = _counter(E["worktable48"], 36.0)
    eq = E["ventless"]
    w = eq.w / 2.0
    specs[eq.family] = _spec(eq, _legs(eq.w, eq.d, 6.0) + [
        ("box", -w, w, -eq.d, 0.0, 22.5, 24.0, "steel", None),
        ("box", -w + 1.0, w - 1.0, -eq.d + 1.0, -1.0, 8.0, 9.0, "steel", None),
        ("box", -9.0, 9.0, -27.0, -1.0, 24.0, eq.h - 12.0, "dark", None),
        _stub(w - 3.0, 30.0)], [(POWER, None, 7, (0, 1, 0))])
    specs[E["hot_hold"].family] = _cabinet(E["hot_hold"], "steel", "glass")
    specs[E["reachin_ref1"].family] = _cabinet(E["reachin_ref1"], "steel", "steel", 1)
    specs[E["reachin_ref2"].family] = _cabinet(E["reachin_ref2"], "steel", "steel", 2)
    specs[E["reachin_frz1"].family] = _cabinet(E["reachin_frz1"], "steel", "blue", 1)
    specs[E["reachin_frz2"].family] = _cabinet(E["reachin_frz2"], "steel", "blue", 2)
    eq = E["ice"]
    w = eq.w / 2.0
    specs[eq.family] = _spec(eq, _legs(eq.w, eq.d, 8.0) + [
        ("box", -w, w, -eq.d, 0.0, 8.0, 50.0, "steel", None),               # bin on 8" legs
        ("box", -w, w, -eq.d + 6.0, 0.0, 50.0, eq.h, "steel", None),        # ice maker head
        ("box", -w + 2.0, w - 2.0, -eq.d - 0.25, -eq.d, 36.0, 46.0, "dark", None),
        ("box", -w + 2.5, -w + 3.5, -6.0, -4.0, 6.0, 8.0, "steel", None),     # bin drain, down under the bin
        _stub(w - 3.0, 8.0, s=0.5), _stub(0.0, 70.0)],
        [("Sanitary", eq.drain, 7, (0, 0, -1)), ("DomesticColdWater", eq.cw, 8, (0, 1, 0)),
         (POWER, None, 9, (0, 1, 0))])
    eq = E["shelving"]
    w = eq.w / 2.0
    p = [("cylz", sx * (w - 0.6), -yy, 0.6, 0.0, eq.h, "steel", None) for sx in (-1, 1) for yy in (0.6, eq.d - 0.6)]
    p += [("box", -w, w, -eq.d, 0.0, z, z + 1.0, "wood", None) for z in (6.0, 24.0, 42.0, 60.0, 73.0)]
    specs[eq.family] = _spec(eq, p)

    eq = E["dry_shelf"]                                  # slatted shelf on three brackets
    w = eq.w / 2.0
    p = [("box", -w, w, -eq.d + 2.0 * i, -eq.d + 2.0 * i + 1.25, 60.0, 61.0, "steel", None) for i in range(7)]
    p += [("box", x - 0.5, x + 0.5, -eq.d, 0.0, 58.5, 60.0, "steel", None) for x in (-w + 4.0, 0.0, w - 4.0)]
    p += [("box", x - 0.5, x + 0.5, -1.0, 0.0, eq.z0, 58.5, "steel", None) for x in (-w + 4.0, 0.0, w - 4.0)]
    p.append(("box", -w, w, -0.5, 0.0, 61.0, eq.h, "steel", None))
    specs[eq.family] = _spec(eq, p)

    for k in ("three_comp", "prep_sink", "dump_sink"):
        specs[E[k].family] = _sink(E[k])

    eq = E["hand_sink"]
    w = eq.w / 2.0
    gh = C.SPLASH_HEIGHT
    p = [("box", -w, w, -eq.d, 0.0, 28.0, 34.0, "steel", None),               # bowl
         ("box", -w, w, -2.0, 0.0, 34.0, 44.0, "steel", None),                # backsplash
         ("box", -1.0, 1.0, -7.0, -2.0, 38.0, 40.0, "steel", None),           # faucet spout
         ("box", -5.0, 5.0, -4.0, 0.0, 46.0, 56.0, "white", None),            # soap dispenser
         ("box", -6.0, 6.0, -5.0, 0.0, 58.0, 72.0, "white", None),            # towel dispenser
         ("box", -w, -w + 0.25, -eq.d, 0.0, 34.0, 34.0 + gh, "steel", "Splash Guard Left"),
         ("box", w - 0.25, w, -eq.d, 0.0, 34.0, 34.0 + gh, "steel", "Splash Guard Right"),
         ("box", -0.75, 0.75, -4.5, -3.5, 17.25, 18.75, "steel", None),       # trap outlet: 3.5" off the wall, so
         # the trap arm is long enough for the sanitary tee inside a thin wall
         _stub(-4.0, 22.0, s=0.5), _stub(4.0, 22.0, s=0.5),
         ("cylz", 0.0, -8.0, 0.75, 16.0, 28.0, "steel", None),                # tailpiece
         ("box", -0.75, 0.75, -8.75, -4.5, 14.5, 16.0, "steel", None),        # trap bend
         ("box", -0.75, 0.75, -6.0, -4.5, 14.5, 18.75, "steel", None)]        # trap outlet leg (2" seal)
    specs[eq.family] = _spec(eq, p, [("Sanitary", eq.drain, 7, (0, 1, 0)), ("DomesticHotWater", eq.hw, 8, (0, 1, 0)),
                                     ("DomesticColdWater", eq.cw, 9, (0, 1, 0))],
                             GUARDS)

    eq = E["mop_sink"]
    w = eq.w / 2.0
    p = [("box", -w, w, -eq.d, 0.0, 0.0, eq.h, "white", None),
         ("box", -w + 2.0, w - 2.0, -eq.d + 2.0, -2.0, eq.h, eq.h + 0.25, "water", None),
         ("box", -4.0, 4.0, -4.0, 0.0, 36.0, 48.0, "steel", None),             # service faucet + vacuum breaker
         ("cylz", 0.0, -eq.d / 2.0, 1.5, -0.5, 0.0, "steel", None),
         _stub(-2.0, 42.0, s=0.5), _stub(2.0, 42.0, s=0.5)] + _guards(w, eq.d, eq.h, 36.0 + C.SPLASH_HEIGHT)
    specs[eq.family] = _spec(eq, p, [("Sanitary", eq.drain, 3, (0, 0, -1)), ("DomesticHotWater", eq.hw, 4, (0, 1, 0)),
                                     ("DomesticColdWater", eq.cw, 5, (0, 1, 0))], GUARDS)

    eq = E["water_heater"]
    w = eq.w / 2.0
    p = [("box", -w, w, -eq.d, 0.0, eq.z0, eq.h, "white", None),
         ("cylz", 0.0, -5.0, 2.0, eq.h, eq.h + 6.0, "steel", None),            # vent collar
         _stub(-6.0, eq.z0 - 1.0, y=-6.0, s=0.5), _stub(-2.0, eq.z0 - 1.0, y=-6.0, s=0.5),
         _stub(2.0, eq.z0 - 1.0, y=-6.0, s=0.5), _stub(6.0, eq.z0 - 1.0, y=-6.0, s=0.5),
         _stub(0.0, eq.z0 - 1.0, y=-6.0, s=0.4)]
    # gas, cold in, hot out, relief (to the mop sink), condensate (to the mop sink)
    specs[eq.family] = _spec(eq, p, [(GAS, 0.75, 2, (0, 0, -1)), ("DomesticColdWater", 0.75, 3, (0, 0, -1)),
                                     ("DomesticHotWater", 0.75, 4, (0, 0, -1)), ("Sanitary", 0.75, 5, (0, 0, -1)),
                                     ("Sanitary", 0.5, 6, (0, 0, -1)), (POWER, None, 0, (0, 1, 0))])

    eq = E["grease_int"]
    for gal in sorted(C.GGI_DIMS):
        specs[C.ggi_family(gal)] = ggi_spec(gal)

    specs[E["insp_chamber"].family] = chamber_spec()

    eq = E["floor_sink"]
    specs[eq.family] = _spec(eq, [("box", -6.0, 6.0, -6.0, 6.0, -0.25, 0.0, "steel", None),
                                  ("box", -5.0, 5.0, -5.0, 5.0, -8.0, -0.25, "steel", None),
                                  ("cylz", 0.0, 0.0, 1.5, -12.0, -8.0, "steel", None)],
                             [("Sanitary", eq.drain, 2, (0, 0, -1))])

    eq = E["heat_det"]
    specs[eq.family] = _spec(eq, [("cylz", 0.0, 0.0, 3.0, -2.0, 0.0, "white", None)], [(POWER, None, 0, (0, 0, 1))])
    eq = E["mua"]
    specs[eq.family] = _spec(eq, [("box", -12.0, 12.0, -12.0, 12.0, -1.0, 0.0, "white", None),
                                  ("cylz", 0.0, 0.0, 6.0, 0.0, 6.0, "steel", None)],
                             [("SupplyAir", 12.0, 1, (0, 0, 1))])
    eq = E["sup_diff"]
    specs[eq.family] = _spec(eq, [("box", -12.0, 12.0, -12.0, 12.0, -1.0, 0.0, "white", None),
                                  ("box", -8.0, 8.0, -8.0, 8.0, 0.0, 4.0, "steel", None),
                                  ("cylz", 0.0, 0.0, SUP_NECK / 2.0, 4.0, 8.0, "steel", None)],
                             [("SupplyAir", SUP_NECK, 2, (0, 0, 1))])
    eq = E["ret_grille"]
    specs[eq.family] = _spec(eq, [("box", -12.0, 12.0, -12.0, 12.0, -1.0, 0.0, "dark", None),
                                  ("box", -10.0, 10.0, -10.0, 10.0, 0.0, 6.0, "steel", None),
                                  ("cylz", 0.0, 0.0, RET_NECK / 2.0, 6.0, 10.0, "steel", None)],
                             [("ReturnAir", RET_NECK, 2, (0, 0, 1))])
    eq = E["light"]
    specs[eq.family] = _spec(eq, [("box", -24.0, 24.0, -12.0, 12.0, -0.5, 0.0, "glass", None),
                                  ("box", -23.5, 23.5, -11.5, 11.5, 0.0, 4.5, "white", None),
                                  ("box", -2.0, 2.0, -2.0, 2.0, 4.5, 6.0, "steel", None)],
                             [(POWER, None, 2, (0, 0, 1))])
    eq = E["recept"]
    specs[eq.family] = _spec(eq, [("box", -1.5, 1.5, -0.5, 0.0, 0.0, 4.5, "white", None),
                                  ("box", -1.0, 1.0, -0.75, -0.5, 0.75, 3.75, "white", None)],
                             [(POWER, None, 0, (0, 1, 0))])
    # roof units: centred on the origin, standing on the roof (z = 0 at the roof deck)
    eq = E["exh_fan"]
    specs[eq.family] = fan_spec(EXH_NECK, eq.family)
    eq = E["mua_unit"]
    hw, hd = eq.w / 2.0, eq.d / 2.0
    specs[eq.family] = _spec(eq, [("box", -hw, hw, -hd, hd, 14.0, eq.h, "white", None),
                                  ("box", -hw, hw, -hd, -hd + 20.0, 14.0, eq.h, "steel", None),    # intake hood
                                  ("box", -hw + 2.0, hw - 2.0, -hd + 2.0, hd - 2.0, 0.0, 14.0, "steel", None),  # curb
                                  ("cylz", 0.0, hd - 18.0, MAU_NECK / 2.0, -2.0, 0.0, "steel", None)],
                             [("SupplyAir", MAU_NECK, 3, (0, 0, -1)), (POWER, None, 0, (0, 1, 0))])
    eq = E["rtu"]
    hw, hd = eq.w / 2.0, eq.d / 2.0
    specs[eq.family] = _spec(eq, [("box", -hw, hw, -hd, hd, 14.0, eq.h, "white", None),
                                  ("box", -hw + 2.0, hw - 2.0, -hd + 2.0, hd - 2.0, 0.0, 14.0, "steel", None),
                                  ("cylz", -12.0, hd - 16.0, RTU_SUP / 2.0, -2.0, 0.0, "steel", None),
                                  ("cylz", 12.0, hd - 16.0, RTU_RET / 2.0, -2.0, 0.0, "steel", None)],
                             [("SupplyAir", RTU_SUP, 2, (0, 0, -1)), ("ReturnAir", RTU_RET, 3, (0, 0, -1)),
                              (POWER, None, 0, (0, 1, 0))])

    specs[TRAP_FAMILY] = trap_spec(3.0)
    out = _Specs()
    for name, sp in specs.items():
        out[name] = _finish(sp)
    return out


def _finish(sp):
    """The parameters every generated family carries: its version, and power's volts / poles / load."""
    if any(c[0] == POWER for c in sp.connectors):     # the connector takes its volts, poles and load from these
        sp.params += ELEC_PARAMS
    sp.params.append((VERSION_PARAM, "text", False, FAMILY_VERSION, None))
    return sp


def hood_spec(n=1, neck=EXH_NECK, spacing=0.0, name=None):
    """Type I hood: parametric length (instance), fixed depth / height; a collar of `neck` inches per exhaust unit,
    `spacing` apart about the middle (catalog.collar_offsets); the makeup air plenum on the front face."""
    eq = C.EQUIP["hood"]
    top = C.HOOD_BOTTOM + C.HOOD_HEIGHT
    collars = [("cylz", off, -12.0, neck / 2.0, top, top + 6.0, "steel", None) for off in C.collar_offsets(n, spacing)]
    length = n * spacing if n > 1 else eq.w          # drawn at its length: the collars are not tied to its ends
    prims = [("pbox", "wall", length, eq.d, C.HOOD_BOTTOM, top, "steel",
              "Hood Length", "Hood Depth", "Hood Bottom", "Hood Top")] + collars + [
        ("cylz", 0.0, -36.0, MAU_NECK / 2.0, top, top + 6.0, "steel", None),           # front-face supply plenum
        ("box", -22.0, -18.0, -26.0, -22.0, top, top + 4.0, "steel", None),            # junction box: lights, controls
    ]
    units = u"" if n < 2 else u"; {0} exhaust collars {1:.0f}\" apart".format(n, spacing)
    return FamSpec(name or C.hood_family(n, neck, spacing), eq.cat, prims, params=[
        ("Hood Length", "length", True, length, None),
        ("Hood Depth", "length", True, eq.d, None),
        ("Hood Height", "length", False, C.HOOD_HEIGHT, None),
        ("Hood Bottom", "length", True, C.HOOD_BOTTOM, None),
        ("Hood Top", "length", True, top, "Hood Bottom + Hood Height"),
        ("ODI Exhaust CFM", "text", True, "", None),
        ("ODI Makeup Air CFM", "text", True, "", None),
        ("ODI Duty", "text", True, "", None),
        ("ODI Code Reference", "text", False, eq.ref + "; 6\" overhang (IMC 507.12); 18\" to combustibles "
                                                     "(IMC 507.9)" + units, None),
        ("ODI Kitchen Item", "text", False, eq.key, None),
    ], connectors=[("ExhaustAir", neck, 1 + k, (0, 0, 1)) for k in range(n)] + [
        ("SupplyAir", MAU_NECK, n + 1, (0, 0, 1)), (POWER, None, n + 2, (0, 0, 1))], desc=eq.Label)


def fan_spec(neck=EXH_NECK, name=None):
    """Upblast grease exhaust fan on its curb, a `neck`-inch inlet below (one per exhaust unit)."""
    eq = C.EQUIP["exh_fan"]
    sp = _spec(eq, [("box", -15.0, 15.0, -15.0, 15.0, 0.0, C.FAN_CURB, "steel", None),
                    ("box", -18.0, 18.0, -18.0, 18.0, C.FAN_CURB, C.FAN_CURB + 2.0, "steel", None),
                    ("cylz", 0.0, 0.0, 15.0, C.FAN_CURB + 2.0, C.FAN_CURB + 18.0, "dark", None),
                    ("cylz", 0.0, 0.0, 10.0, C.FAN_CURB + 18.0, C.FAN_CURB + 22.0, "steel", None),
                    ("cylz", 0.0, 0.0, neck / 2.0, -2.0, 0.0, "steel", None)],
               [("ExhaustAir", neck, 4, (0, 0, -1)), (POWER, None, 0, (0, 1, 0))])
    if name or neck != EXH_NECK:
        sp.name = name or C.fan_family(neck)
    return sp


def variant_spec(name):
    """The spec of a sized hood or fan (catalog.hood_family / fan_family), finished; None for any other name."""
    got = C.parse_exhaust_family(name)
    if got is None:
        return None
    kind, n, neck, spacing = got
    return _finish(hood_spec(n, neck, spacing, name) if kind == "hood" else fan_spec(neck, name))


class _Specs(dict):
    """The specs by family name; a sized hood or fan is made the first time it is asked for."""

    def get(self, name, default=None):
        if dict.__contains__(self, name):
            return dict.__getitem__(self, name)
        sp = variant_spec(name)
        if sp is None:
            return default
        self[name] = sp
        return sp

    def __missing__(self, name):
        sp = self.get(name)
        if sp is None:
            raise KeyError(name)
        return sp

    def __contains__(self, name):
        return self.get(name) is not None




# ---------------------------------------------------------------------------
# Connector positions (family-local) - what the MEP planner routes to
# ---------------------------------------------------------------------------
def _prim_face_centre(pr, normal):
    """Centre of the face of a primitive with the given outward normal (family-local inches)."""
    nx, ny, nz = normal
    if pr[0] == "box":
        _k, x0, x1, y0, y1, z0, z1 = pr[:7]
        x = x1 if nx > 0 else (x0 if nx < 0 else (x0 + x1) / 2.0)
        y = y1 if ny > 0 else (y0 if ny < 0 else (y0 + y1) / 2.0)
        z = z1 if nz > 0 else (z0 if nz < 0 else (z0 + z1) / 2.0)
        return (x, y, z)
    if pr[0] == "cylz":
        _k, cx, cy, r, z0, z1 = pr[:6]
        z = z1 if nz > 0 else (z0 if nz < 0 else (z0 + z1) / 2.0)
        return (cx + r * nx, cy + r * ny, z)
    # pbox (hood): wall-anchored, nominal size
    _k, _a, w, d, z0, z1 = pr[:6]
    return (0.0, -d / 2.0, z1 if nz > 0 else z0)


def spec_ports(spec):
    """[(system, dia, (x, y, z), (nx, ny, nz))] - every connector of the family, family-local."""
    out = []
    for (system, dia, idx, normal) in spec.connectors:
        out.append((system, dia, _prim_face_centre(spec.prims[idx], normal), tuple(float(n) for n in normal)))
    return out
