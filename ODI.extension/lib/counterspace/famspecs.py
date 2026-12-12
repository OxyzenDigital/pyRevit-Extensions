# -*- coding: utf-8 -*-
"""Family specs of the ODI counter space families, as data for the kitchen's family generator (commkitchen.famgen):
same primitives, same materials table, same version stamp. Pure Python.

Conventions (as the kitchen and coffee station families): the back on y = 0, projecting toward -Y (its front),
centred on x = 0, standing on z = 0. A front counter's base has its back to the cashiers and its glass to the
customers. Sized families carry their size in the name; the tops are one parametric family per material.
"""

from commkitchen import famspecs as FS
from commkitchen.famspecs import ELEC_PARAMS, FAMILY_VERSION, POWER, VERSION_PARAM, FamSpec
from counterspace import catalog as C

FS.MATS.update({
    "ct_lam": ("ODI - CT Laminate Warm Grey", (176, 170, 160), 0),
    "ct_front": ("ODI - CT Laminate Walnut", (120, 84, 60), 0),
    "ct_solid": ("ODI - CT Solid Surface White", (236, 234, 228), 0),
    "ct_quartz": ("ODI - CT Quartz Grey", (150, 152, 156), 0),
    "ct_topl": ("ODI - CT Laminate Top", (205, 196, 180), 0),
    "ct_black": ("ODI - CT Black Plastic", (40, 40, 44), 0),
    "ct_pack": ("ODI - CT Pack Facings", (226, 222, 210), 0),
    "ct_header": ("ODI - CT Fixture Header", (150, 40, 40), 0),
    "ct_goods": ("ODI - CT Merchandise", (90, 140, 190), 0),
    "ct_ticket": ("ODI - CT Lottery Tickets", (230, 180, 40), 0),
    "ct_snack": ("ODI - CT Snack Packs", (214, 120, 50), 0),
})
TOP_MAT = {"solid": "ct_solid", "quartz": "ct_quartz", "steel": "steel", "laminate": "ct_topl"}


def _g(v):
    return u"{0:g}".format(round(v, 2))


def _done(sp):
    if any(c[0] == POWER for c in sp.connectors):
        sp.params += ELEC_PARAMS
    sp.params.append((VERSION_PARAM, "text", False, FAMILY_VERSION, None))
    return sp


def _spec(name, cat, prims, ref, desc, conns=(), kw=0.0):
    params = [("ODI Code Reference", "text", False, ref, None)]
    if kw:
        params.append(("ODI Electric kW", "text", False, _g(kw), None))
    return _done(FamSpec(name, cat, prims, params=params, connectors=list(conns), desc=desc))


def _power(p, conns, w, z=2.0):
    """A cord stub at the back, with the power connector."""
    n = len(p)
    p.append(("box", w / 2.0 - 5.0, w / 2.0 - 3.0, 0.0, 1.0, z, z + 2.0, "ct_black", None))
    conns.append((POWER, None, n, (0, 1, 0)))


# ---------------------------------------------------------------------------------------------------------------------
# Tops
# ---------------------------------------------------------------------------------------------------------------------
def top_spec(mat):
    return _done(FamSpec(C.top_family(mat), "casework", [
        ("pbox", "wall", 96.0, 30.0, 34.5, 36.0, TOP_MAT[mat],
         "Counter Length", "Counter Depth", "Counter Underside", "Counter Top"),
    ], params=[
        ("Counter Length", "length", True, 96.0, None),
        ("Counter Depth", "length", True, 30.0, None),
        ("Counter Thickness", "length", True, 1.5, None),
        ("Counter Top", "length", True, 36.0, None),
        ("Counter Underside", "length", True, 34.5, "Counter Top - Counter Thickness"),
        ("ODI Code Reference", "text", False, u"Sales counter: a portion 36 in long at 36 in high or less (ADA 904.4.1)",
         None),
    ], desc=u"Countertop, " + C.TOP_NAMES[mat]))


# ---------------------------------------------------------------------------------------------------------------------
# Bases
# ---------------------------------------------------------------------------------------------------------------------
BASE_FAMILY = {"showcase": u"ODI - CT Showcase Base", "open": u"ODI - CT Open Shelf Base", "cabinet": u"ODI - CT Counter Cabinet",
               "filler": u"ODI - CT Counter Filler", "back_base": u"ODI - CT Back Bar Base",
               "back_safe": u"ODI - CT Back Bar Base Safe", "back_sink": u"ODI - CT Back Bar Base Hand Sink",
               "back_filler": u"ODI - CT Back Bar Filler"}
BASE_REF = {
    "showcase": u"Tempered glass to the customers, sliding doors and a lock on the cashiers' side",
    "cabinet": u"Open to the cashiers: cash drawer, bags, supplies",
    "open": u"Open shelves to the customers for goods they pick up themselves (chips, candy); a closed back to the "
            u"cashiers",
    "back_safe": u"Drop safe bolted to the slab; a time-delay lock where the insurer asks",
    "back_sink": u"Hand sink with soap, towels and a sign (FDA 5-203.11, 6-301); water, waste and vent by the plumber",
}


def base_name(b):
    return u"{0} {1} D{2} H{3}".format(BASE_FAMILY[b.kind], _g(b.w), _g(b.d), _g(b.h))


def base_spec(b):
    x, d, h, T = b.w / 2.0, b.d, b.h, C.TOE_H
    k = b.kind
    if k in ("filler", "back_filler"):
        p = [("box", -x, x, -d, -d + 0.75, 0.0, h, "ct_front", None)]
    elif k == "showcase":
        s = min(10.0, d / 3.0)                       # the cashiers' side: doors and a track
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "ct_black", None),
             ("box", -x, x, -d, 0.0, T, T + 4.0, "ct_lam", None),
             ("box", -x, x, -s, 0.0, T + 4.0, h, "ct_lam", None),
             ("box", -x + 0.5, x - 0.5, -d + 0.25, -s, T + 4.0, h - 1.0, "glass", None),
             ("box", -x, x, -d, -s, h - 1.0, h, "steel", None)]
        for z in (T + 4.0 + (h - T - 5.0) / 3.0, T + 4.0 + 2.0 * (h - T - 5.0) / 3.0):
            p.append(("box", -x + 1.0, x - 1.0, -d + 2.0, -s, z, z + 0.25, "steel", None))
    elif k == "open":
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "ct_black", None),
             ("box", -x, x, -0.75, 0.0, T, h, "ct_lam", None),
             ("box", -x, -x + 0.75, -d, -0.75, T, h, "ct_front", None),
             ("box", x - 0.75, x, -d, -0.75, T, h, "ct_front", None),
             ("box", -x, x, -d, -0.75, T, T + 0.75, "ct_lam", None)]
        n = 3
        pitch = (h - T - 0.75) / n
        for i in range(n):
            z = T + 0.75 + i * pitch
            if i:
                p.append(("box", -x + 0.75, x - 0.75, -d, -0.75, z - 0.75, z, "steel", None))
            p.append(("box", -x + 0.75, x - 0.75, -d, -d + 0.5, z, z + 1.5, "steel", None))
            p.append(("box", -x + 1.5, x - 1.5, -d + 1.0, -1.5, z, z + pitch - 3.0, "ct_snack", None))
    elif k == "cabinet":
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "ct_black", None),
             ("box", -x, x, -d + 0.75, 0.0, T, h, "ct_lam", None),
             ("box", -x, x, -d, -d + 0.75, T, h, "ct_front", None)]
    else:                                             # the back bar: doors to the cashiers
        p = [("box", -x, x, -d + C.TOE_SET, 0.0, 0.0, T, "ct_black", None),
             ("box", -x, x, -d + 0.75, 0.0, T, h, "ct_lam", None)]
        n = 1 if b.w <= 21.0 else 2
        dw = b.w / n
        for i in range(n):
            a = -x + i * dw
            p.append(("box", a + 0.125, a + dw - 0.125, -d, -d + 0.75, T + 0.125, h - 0.125, "ct_front", None))
        if k == "back_safe":
            p.append(("box", -9.0, 9.0, -d - 0.5, -d, T + 2.0, T + 22.0, "dark", None))
            p.append(("box", -2.0, 2.0, -d - 1.0, -d - 0.5, T + 14.0, T + 16.0, "steel", None))
    return _spec(base_name(b), "casework", p, BASE_REF.get(k, u"Smooth, sealed, cleanable surfaces"), C.BASE_NAMES[k])


# ---------------------------------------------------------------------------------------------------------------------
# Parts
# ---------------------------------------------------------------------------------------------------------------------
SIZED = {"tobacco": u"ODI - CT Tobacco Shelving", "novelty": u"ODI - CT Novelty Shelving",
         "lotto_bins": u"ODI - CT Ticket Dispensers", "gate": u"ODI - CT Staff Gate",
         "end_panel": u"ODI - CT End Panel", "dt_shelf": u"ODI - CT Pass Shelf",
         "dt_window": u"ODI - CT Drive-Through Window", "ledge": u"ODI - CT Transaction Ledge",
         "impulse": u"ODI - CT Counter Merchandiser", "slat": u"ODI - CT Slatwall Shelving",
         "shelf_light": u"ODI - CT Shelf Light", "pendant": u"ODI - CT Pendant Light",
         "glazing": u"ODI - CT Security Glazing", "back_panel": u"ODI - CT Finished Back",
         "hand_sink": u"ODI - CT Hand Sink"}


def part_name(p):
    if p.key in SIZED:
        return u"{0} {1} D{2} H{3}".format(SIZED[p.key], _g(p.w), _g(p.d), _g(p.h))
    return p.item.family


def _shelving(p, pitch, goods, header, ref, desc):
    x, d, h = p.w / 2.0, p.d, p.h
    q = [("box", -x, x, -0.75, 0.0, 0.0, h, "ct_lam", None),
         ("box", -x, -x + 0.75, -d, -0.75, 0.0, h, "ct_lam", None),
         ("box", x - 0.75, x, -d, -0.75, 0.0, h, "ct_lam", None)]
    top = h - (6.0 if header else 0.0)
    z = 0.0
    while z + pitch <= top + 0.01:
        q.append(("box", -x + 0.75, x - 0.75, -d, -0.75, z, z + 0.5, "steel", None))
        q.append(("box", -x + 1.5, x - 1.5, -d + 1.0, -1.0, z + 0.5, z + pitch - 1.5, goods, None))
        z += pitch
    if header:
        q.append(("box", -x, x, -d, -0.75, top, h, header, None))
    return _spec(part_name(p), "casework", q, ref, desc)


def part_spec(p):
    k, it = p.key, p.item
    w, d, h = p.w, p.d, p.h
    x = w / 2.0
    if k == "tobacco":
        return _shelving(p, C.SHELF_PITCH, "ct_pack", "ct_header",
                         u"Behind the counter: cigarettes and smokeless tobacco are sold face to face "
                         u"(21 CFR 1140.16(c)); spring pusher shelves", u"Tobacco back bar shelving")
    if k == "novelty":
        return _shelving(p, 12.0, "ct_goods", None, u"Adjustable shelves; high-value goods behind the counter",
                         u"Novelty back bar shelving")
    if k == "lotto_bins":
        q = []
        for t in range(C.BIN_TIERS):
            y0 = -d + t * C.BIN_TIER_D
            q.append(("box", -x, x, y0, y0 + C.BIN_TIER_D, 0.0, (t + 1) * C.BIN_TIER_H, "glass", None))
            q.append(("box", -x + 0.5, x - 0.5, y0 + 0.25, y0 + 0.75, t * C.BIN_TIER_H + 0.5, (t + 1) * C.BIN_TIER_H - 0.5,
                      "ct_ticket", None))
        return _spec(part_name(p), "specialty", q, it.ref, it.label)
    if k == "slat":
        q = [("box", -x, x, -0.75, 0.0, 0.0, h, "ct_lam", None)]
        z = 1.0
        while z <= h - 1.0:                            # the slats' grooves, as thin shadow lines
            q.append(("box", -x, x, -0.85, -0.75, z, z + 0.25, "ct_black", None))
            z += 3.0
        z = 0.0
        while z + C.SLAT_PITCH <= h + 0.01:
            q.append(("box", -x + 0.5, x - 0.5, -d, -0.85, z, z + 0.75, "ct_lam", None))
            q.append(("box", -x + 1.5, x - 1.5, -d + 1.0, -1.5, z + 0.75, z + C.SLAT_PITCH - 3.0, "ct_goods", None))
            z += C.SLAT_PITCH
        return _spec(part_name(p), "casework", q, u"12 in shelves on slatwall: they lift out and move in 3 in steps; "
                     u"goods behind the counter, out of the customers' reach", u"Slatwall with open shelving")
    if k == "shelf_light":
        q = [("box", -x, x, -d, 0.0, 0.0, h, "steel", None),
             ("box", -x + 0.5, x - 0.5, -d + 0.25, -0.25, -0.1, 0.0, "white", None)]
        return _spec(part_name(p), it.cat, q, it.ref, it.label, [(POWER, None, 0, (0, 0, 1))],
                     kw=round(w / 12.0 * C.LIGHT_W_FT / 1000.0, 4))
    if k == "hand_sink":                               # the bowl set in the top, the faucet at its back
        bowl = C.SINK_BOWL_DROP + 0.25
        q = [("box", -x, x, -d, -1.2, 0.0, bowl, "steel", None),
             ("cylz", 0.0, -0.6, 0.6, bowl - 0.25, h, "steel", None)]
        return _spec(part_name(p), it.cat, q, it.ref, it.label)
    if k == "back_panel":
        return _spec(part_name(p), "casework", [("box", -x, x, -d, 0.0, 0.0, h, "ct_front", None)],
                     u"The back bar's back where it stands free: finished, to the customers walking round",
                     u"Finished back panel")
    if k == "pendant":                                  # shade at the bottom, the cord up to the ceiling, a canopy
        q = [("cylz", 0.0, -d / 2.0, 6.0, 0.0, 7.0, "ct_black", None),
             ("cylz", 0.0, -d / 2.0, 4.5, -0.25, 0.0, "white", None),
             ("cylz", 0.0, -d / 2.0, 0.2, 7.0, h - 0.75, "steel", None),
             ("cylz", 0.0, -d / 2.0, 2.5, h - 0.75, h, "steel", None)]
        return _spec(part_name(p), it.cat, q, it.ref, it.label, [(POWER, None, 3, (0, 0, 1))],
                     kw=C.LIGHT_VA["pendant"] / 1000.0)
    if k == "panel":
        q = [("box", -x, x, -d, 0.0, 0.5, h, "steel", None), ("box", -x + 0.5, x - 0.5, -d + 0.5, -0.5, 0.0, 0.5,
                                                               "white", None)]
        return _spec(it.family, it.cat, q, it.ref, it.label, [(POWER, None, 0, (0, 0, 1))],
                     kw=C.LIGHT_VA["panel"] / 1000.0)
    if k == "camera":
        q = [("cylz", 0.0, -d / 2.0, 3.0, h - 1.0, h, "white", None),
             ("cylz", 0.0, -d / 2.0, 2.4, 1.0, h - 1.0, "ct_black", None),
             ("cylz", 0.0, -d / 2.0, 1.2, 0.0, 1.0, "ct_black", None)]
        return _spec(it.family, it.cat, q, it.ref, it.label)
    if k == "switch":
        q = [("box", -x, x, -d, 0.0, 0.0, h, "white", None),
             ("box", -0.4, 0.4, -d - 0.3, -d, h / 2.0 - 0.6, h / 2.0 + 0.6, "ct_black", None)]
        return _spec(it.family, it.cat, q, it.ref, it.label)
    if k == "glazing":
        f = 1.0
        q = [("box", -x, x, -d, 0.0, 0.0, f, "steel", None), ("box", -x, x, -d, 0.0, h - f, h, "steel", None),
             ("box", -x, -x + f, -d, 0.0, f, h - f, "steel", None), ("box", x - f, x, -d, 0.0, f, h - f, "steel", None),
             ("box", -x + f, x - f, -d / 2.0 - 0.3, -d / 2.0 + 0.3, f, h - f, "glass", None)]
        return _spec(part_name(p), it.cat, q, it.ref, it.label)
    if k == "ledge":
        q = [("box", -x, x, -d, -d + 0.75, 0.0, h - 1.5, "ct_front", None),
             ("box", -x, x, -d, 0.0, h - 1.5, h, "ct_solid", None)]
        return _spec(part_name(p), "casework", q, u"Screens the register and the cash drawer from the customers' side "
                     u"and carries the card reader within reach (ADA 707, 308). Not at the accessible portion "
                     u"(ADA 904.4.1)", u"Transaction ledge at a register")
    if k == "impulse":
        q = [("box", -x, x, -d, 0.0, 0.0, 0.5, "glass", None), ("box", -x, x, -0.25, 0.0, 0.5, h, "glass", None),
             ("box", -x, -x + 0.25, -d, -0.25, 0.5, h, "glass", None),
             ("box", x - 0.25, x, -d, -0.25, 0.5, h, "glass", None)]
        for i in range(3):
            z = 0.5 + i * (h - 0.5) / 3.0
            if i:
                q.append(("box", -x + 0.25, x - 0.25, -d + i * 1.5, -0.25, z - 0.25, z, "glass", None))
            q.append(("box", -x + 1.0, x - 1.0, -d + i * 1.5 + 0.75, -1.0, z, z + (h - 0.5) / 3.0 - 1.5, "ct_goods", None))
        return _spec(part_name(p), "specialty", q, it.ref, it.label)
    if k == "gate":
        q = [("box", -x, -x + 1.5, -d, 0.0, 0.0, h, "steel", None),
             ("box", -x + 1.5, x - 1.5, -d + 0.25, -0.25, 6.0, h, "ct_front", None)]
        return _spec(part_name(p), "casework", q, u"32 in clear at least (ADA 404.2.3); self-closing, latched from the "
                     u"staff side", u"Staff gate")
    if k == "end_panel":
        return _spec(part_name(p), "casework", [("box", -x, x, -d, 0.0, 0.0, h, "ct_front", None)],
                     u"Closes the end of the cashiers' aisle", u"End panel")
    if k == "dt_shelf":
        return _spec(part_name(p), "casework", [("box", -x, x, -d, 0.0, 0.0, h, "steel", None)],
                     u"Pass shelf under the drive-through window", u"Pass shelf")
    if k == "dt_window":
        f = 2.0
        q = [("box", -x, x, -d, 0.0, 0.0, f, "steel", None), ("box", -x, x, -d, 0.0, h - f, h, "steel", None),
             ("box", -x, -x + f, -d, 0.0, f, h - f, "steel", None), ("box", x - f, x, -d, 0.0, f, h - f, "steel", None),
             ("box", -x + f, x - f, -d / 2.0 - 0.25, -d / 2.0 + 0.25, f, h - f, "glass", None)]
        return _spec(part_name(p), "generic", q, u"Marks the window: cut the wall and place the maker's unit. "
                     u"Self-closing where food is served (FDA 6-202.15)", u"Drive-through window (marker)")
    conns = []
    if k in ("pos", "dt_pos"):
        q = [("box", -x + 1.0, x - 1.0, -d, -2.0, 0.0, 4.0, "ct_black", None),
             ("box", -1.5, 1.5, -9.0, -7.0, 4.0, 8.0, "ct_black", None),
             ("box", -x + 1.5, x - 1.5, -10.0, -9.0, 7.0, h, "ct_black", None),
             ("box", x - 5.0, x - 1.0, -2.0, 0.0, 0.0, 6.0, "ct_black", None)]
    elif k == "lotto_term":
        q = [("box", -x, x, -d, 0.0, 0.0, 5.0, "blue", None),
             ("box", -x + 1.0, x - 1.0, -d + 2.0, -d + 3.0, 5.0, h, "ct_black", None)]
    elif k == "food_case":
        base = 6.0
        q = [("box", -x, x, -d, 0.0, 0.0, base, "steel", None),
             ("box", -x + 0.5, x - 0.5, -d + 0.5, -0.5, base, h - 1.0, "glass", None),
             ("box", -x, x, -d, 0.0, h - 1.0, h, "steel", None)]
    elif k == "recept":
        q = [("box", -x, x, -d, 0.0, 0.0, h, "white", None)]
        return _spec(it.family, it.cat, q, it.ref, it.label, [(POWER, None, 0, (0, -1, 0))])
    else:
        raise KeyError(k)
    if it.powered:
        _power(q, conns, w)
    return _spec(it.family, it.cat, q, it.ref, it.label, conns, it.kw)


def specs_for(sp):
    """{family name: spec} of everything the space places."""
    out = {C.top_family(sp.cfg.top_mat): top_spec(sp.cfg.top_mat)}
    for b in sp.bases:
        s = base_spec(b)
        out[s.name] = s
    for p in sp.parts:
        s = part_spec(p)
        out[s.name] = s
    return out
