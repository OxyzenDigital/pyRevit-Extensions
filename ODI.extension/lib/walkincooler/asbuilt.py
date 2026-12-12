# -*- coding: utf-8 -*-
"""Check of a placed cooler: the plan, equipment, code findings, clearance zones and pipe routes worked out from what
stands in the model (reader.py), not from the design.

Positions are feet in the cooler frame (u, v as layout.py, z above the level). The rules work wing by wing in the wing's
own frame (shape.py); a rectangle is one wing whose frame is the cooler's. Pure Python (IronPython 2.7 / CPython 3).
"""

import copy

from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import layout as LY
from walkincooler import loadcalc as LC
from walkincooler import refrigerant as RF
from walkincooler import roomfit as RO
from walkincooler import rules as R

WALLS = ("Back", "Left", "Right")
PIPES_APART = 2.5 / 12.0             # centre lines of the two wings' pipes


class Found(object):
    """One placed element: role (builder tag), id, rect, z0 / z1, facing (u, v) and what its family type says."""

    def __init__(self, role, eid, rect, z0=0.0, z1=0.0, label=u"", type_name=u"", facing=(0.0, 1.0), circuit=None,
                 rating=None, shelf_in=None, wing=0):
        self.role, self.id, self.rect, self.z0, self.z1 = role, eid, rect, z0, z1
        self.label, self.type_name, self.facing = label, type_name, facing
        self.circuit = circuit            # True / False; None: not something we circuit
        self.rating = rating              # breaker, A
        self.shelf_in = shelf_in          # lowest shelf above the floor
        self.wing = wing                  # 1: wing 2 of an L


class Site(object):
    """What the model says around the cooler. None = not known."""

    def __init__(self, **kw):
        self.roof_plane_z = kw.get("roof_plane_z")              # roof reference plane above the level, ft
        self.roof_z = kw.get("roof_z")                          # modelled roof over the condensing unit
        self.roof_name = kw.get("roof_name")
        self.roof_edge_ft = kw.get("roof_edge_ft")
        self.intake_ft = kw.get("intake_ft")
        self.receptacle_ft = kw.get("receptacle_ft")
        self.thermometer = kw.get("thermometer")
        self.cu_ports = kw.get("cu_ports") or []                # (u, v, z) of the condensing unit's line connections


class ZoneSpec(object):
    def __init__(self, key, name, kind, rect, z0, z1, owner, code):
        self.key, self.name, self.kind, self.rect, self.z0, self.z1 = key, name, kind, rect, z0, z1
        self.owner, self.code = owner, code


class Built(object):
    """Everything the Check tab shows."""

    def __init__(self):
        self.plan = self.design = self.sel = self.elec = None
        self.findings, self.zones, self.nets, self.notes = [], [], [], []


def in_wing(w, found):
    """The items of shape.Wing w in its own frame, as copies."""
    out = []
    for f in found:
        if f.wing == w.i and f.role != "COND_UNIT":
            g = copy.copy(f)
            g.rect, g.facing = w.rect_ab(f.rect), w.dir_ab(f.facing)
            out.append(g)
    return out


def wing_name(w):
    """", wing 2" of an L; nothing for a rectangle."""
    return u"" if w.corner is None else u", wing {0}".format(w.i + 1)


def wall_behind(facing):
    """The wall a unit cooler has its back to, from its discharge direction; None when it is off square."""
    fu, fv = facing
    if fv < -0.99:
        return "Back"
    if fu > 0.99:
        return "Left"
    return "Right" if fu < -0.99 else None


def catalog_evaporator(type_name):
    return next((e for e in C.EVAPORATORS if C.unit_cooler_type_name(e) == type_name), None)


def catalog_condensing_unit(type_name):
    """(unit, voltage key) from a family type name, or (None, None)."""
    for cu in C.CONDENSING_UNITS:
        for key in C.VOLTAGE_ORDER:
            if type_name == C.condensing_unit_type_name(cu, key):
                return cu, key
    return None, None


def _overlap(a, b):
    return min(a.u1, b.u1) - max(a.u0, b.u0) > 0.05


def narrowest_aisle(front, back, t, ext_d):
    """Narrowest clear depth (ft) between the shelving behind the doors and the back shelving or wall."""
    v_wall = ext_d - t
    if not front:
        return min([b.rect.v0 for b in back] or [v_wall]) - t
    gaps = []
    for f in front:
        facing = [b.rect.v0 for b in back if _overlap(f.rect, b.rect)]
        gaps.append(min(facing or [v_wall]) - f.rect.v1)
    return min(gaps)


BESIDE_FT = 0.75                # how much of a unit standing beside this one the plan shows
SINK_NEAR_FT = 8.0              # a floor sink up to this far from the box is on the plan
SINK_FT = 0.5                   # half the square the plan draws for the floor sink


def built_plan(vm, found):
    """layout.Plan with the box and doors of the settings read back (vm) and the items where they stand."""
    p = LY.plan_from(vm)
    if not p.ok:
        return p
    p.items = [i for i in p.items if i.kind in ("wall", "door", "mullions")]
    styles = {"SIDE_DOOR": "entry", "DOOR_SHELF": "shelf", "SHELVING": "shelf", "CEIL_LIGHT": "light",
              "EVAP": "evap", "COND_UNIT": "cu"}
    for f in found:
        kind = styles.get(f.role)
        if kind:
            r = f.rect
            if kind == "entry":                             # its part in the wall, not the leaf standing open
                w = p.wings[min(f.wing, len(p.wings) - 1)]
                q = w.rect_ab(r)
                left = abs(q.u1) + abs(q.u0) < abs(w.length - q.u0) + abs(w.length - q.u1)
                u0 = 0.0 if left else w.length - w.t
                r = w.rect_uv(LY.Rect(u0, q.v0, u0 + w.t, q.v1))
            p.items.append(LY.Item("id:{0}".format(f.id), kind, r, f.label, ids=[f.id], built=True))
    p.lights = [(0.5 * (f.rect.u0 + f.rect.u1), 0.5 * (f.rect.v0 + f.rect.v1)) for f in found if f.role == "CEIL_LIGHT"]
    # what stands round the unit and its checks talk about: the units against it, the floor sink of its drain
    w0, names = p.wings[0], getattr(vm, "beside_names", None) or {}
    strips = {"Left": LY.Rect(-BESIDE_FT, 0.0, 0.0, w0.depth), "Right": LY.Rect(w0.length, 0.0, w0.length + BESIDE_FT, w0.depth),
              "Back": LY.Rect(0.0, w0.depth, w0.length, w0.depth + BESIDE_FT)}
    for side in sorted(getattr(vm, "beside", None) or {}):
        if side in strips:
            p.items.append(LY.Item("beside:" + side, "beside", w0.rect_uv(strips[side]),
                                   u"{0} stands here".format(names.get(side) or u"Another unit"), "box", side=side))
    sink = getattr(vm, "sink", None)
    u0, v0, u1, v1 = p.extent()
    if sink and u0 - SINK_NEAR_FT <= sink[0] <= u1 + SINK_NEAR_FT and v0 - SINK_NEAR_FT <= sink[1] <= v1 + SINK_NEAR_FT:
        u, v = sink[0], sink[1]             # further away it would shrink the plan: the check says how far it is
        p.items.append(LY.Item("sink", "sink", LY.Rect(u - SINK_FT, v - SINK_FT, u + SINK_FT, v + SINK_FT),
                               u"{0}: the drain runs to it".format(sink[2] or u"Floor sink"), "refrigeration"))
    for w in p.wings:
        mine = in_wing(w, found)
        front, back = [f for f in mine if f.role == "DOOR_SHELF"], [f for f in mine if f.role == "SHELVING"]
        v0 = max([f.rect.v1 for f in front] or [w.t])
        v1 = min([b.rect.v0 for b in back] or [w.depth - w.t])
        w.aisle_in = 12.0 * narrowest_aisle(front, back, w.t, w.depth)
        w.aisle = LY.aisle_rect(w, vm, v0, v1) if v1 > v0 else None
        if w.aisle is not None:
            p.items.append(LY.Item("aisle", "aisle", w.rect_uv(w.aisle), u"Aisle" + wing_name(w), "box", wing=w.i,
                                   aisle_in=w.aisle_in))
        walls = set(wall_behind(f.facing) for f in mine if f.role == "EVAP")
        w.evap_wall = walls.pop() if len(walls) == 1 else None
    p.aisle_in = min(w.aisle_in for w in p.wings)
    p.evap_wall = p.wings[0].evap_wall
    low = [f.shelf_in for f in found if f.role in ("DOOR_SHELF", "SHELVING") and f.shelf_in is not None]
    p.lowest_shelf_in = min(low) if low else None
    return p


def installed(d, found):
    """(loadcalc.Selection of the equipment in the model, voltage key or None, notes on types not recognized)."""
    s, notes = LC.Selection(), []
    evs = [f for f in found if f.role == "EVAP"]
    models = [catalog_evaporator(f.type_name) for f in evs]
    known = [m for m in models if m is not None]
    for f, m in zip(evs, models):
        if m is None:
            notes.append(u"Unit cooler type '{0}' is not in the catalog: its capacity is not counted.".format(f.type_name))
    s.load = LC.box_load(d, motor_hp=sum(m.fan_hp for m in known)) if known else LC.design(d).load
    if known:
        s.evaporator = max(known, key=lambda m: m.btuh_10td)
        s.evap_count = len(known)
        s.evap_wall = "side"                                # placed: "does not fit a wall" is not a question
        s.evap_btuh = sum(m.capacity(d.td) for m in known)
    s.sst_f, s.ambient_f = d.sst_f, d.roof_ambient_f
    voltage = None
    for f in found:
        if f.role == "COND_UNIT":
            cu, voltage = catalog_condensing_unit(f.type_name)
            if cu is None:
                notes.append(u"Condensing unit type '{0}' is not in the catalog: its capacity is not counted."
                             .format(f.type_name))
            else:
                s.condensing_unit = cu
                s.cu_btuh = cu.capacity(d.sst_f, d.roof_ambient_f)
            break
    if not evs:
        s.notes.append(u"No unit cooler is placed.")
    if not any(f.role == "COND_UNIT" for f in found):
        s.notes.append(u"No condensing unit is placed.")
    return s, voltage, notes


def _behind_unit(w, f):
    """Local Rect between unit cooler f (in_wing) and the wall behind it, and its depth in ft; (None, None) off square."""
    r, t = f.rect, w.t
    wall = wall_behind(f.facing)
    if wall == "Back":
        return LY.Rect(r.u0, r.v1, r.u1, w.depth - t), w.depth - t - r.v1
    if wall == "Left":
        return LY.Rect(t, r.v0, r.u0, r.v1), r.u0 - t
    if wall == "Right":
        return LY.Rect(r.u1, r.v0, w.length - t, r.v1), w.length - t - r.u1
    return None, None


def evap_back_clear_in(found, p):
    """Smallest gap behind a unit cooler, inches."""
    gaps = [_behind_unit(w, f)[1] for w in p.wings for f in in_wing(w, found) if f.role == "EVAP"]
    gaps = [g * 12.0 for g in gaps if g is not None]
    return round(min(gaps) * 4.0) / 4.0 if gaps else None       # to 1/4"


def _room_zones(found, p, vm):
    """The space people need outside a cooler that stands in a picked room."""
    out, need = [], RO.need_for(vm)
    for w in p.wings:
        mine = in_wing(w, found)
        of = dict((f.id, f) for f in found)
        n = u"2" if w.i else u""
        if need.front is not None:
            a = next((f for f in mine if f.role in ("DOOR_SHELF", "SIDE_DOOR", "EVAP", "CEIL_LIGHT")), None)
            if a is not None:
                out.append(ZoneSpec("front" + n, u"Aisle in front of glass doors {0:.0f}\"".format(need.front * 12.0)
                                    + wing_name(w), "work", w.rect_uv(RO.front_rect(w, need.front)), 0.0, 80.0 / 12.0,
                                    of[a.id], C.REFS["front_space"]))
        door = next((f for f in mine if f.role == "SIDE_DOOR"), None)
        if door is not None and w.entry:
            v, h = 0.5 * (door.rect.v0 + door.rect.v1), C.ENTRY_SPACE_W_IN / 24.0
            u = (-need.entry, 0.0) if w.entry == "Left" else (w.length, w.length + need.entry)
            out.append(ZoneSpec("entry", u"Entry door space {0:.0f}\"".format(need.entry * 12.0), "work",
                                w.rect_uv(LY.Rect(u[0], v - h, u[1], v + h)), 0.0, 80.0 / 12.0, of[door.id],
                                C.REFS["entry_space"]))
    return out


def zone_specs(found, p, vm=None):
    """Clearances of the cooler as it stands."""
    out = []
    for w in p.wings:
        by = dict((f.role, f) for f in reversed(found) if f.wing == w.i)
        anchor = by.get("SIDE_DOOR") or by.get("DOOR_SHELF") or by.get("SHELVING") or by.get("EVAP")
        if w.aisle is not None and anchor is not None:
            out.append(ZoneSpec("aisle" + (u"2" if w.i else u""), u"Cooler aisle {0:.0f}\"".format(w.aisle_in) + wing_name(w),
                                "work", w.rect_uv(w.aisle), 0.0, 80.0 / 12.0, anchor, C.REFS["aisle"]))
    for f in found:
        r = f.rect
        if f.role == "EVAP":
            w = p.wings[min(f.wing, len(p.wings) - 1)]
            gap = next((_behind_unit(w, g)[0] for g in in_wing(w, [f])), None)
            if gap is not None and min(gap.w, gap.d) > 0.1:
                out.append(ZoneSpec("evap", u"Air space behind unit cooler", "keep", w.rect_uv(gap), f.z0, f.z1, f,
                                    C.REFS["cu_clear"]))
        elif f.role == "COND_UNIT":
            cu = catalog_condensing_unit(f.type_name)[0] or C.CONDENSING_UNITS[0]
            side, front = cu.clear_sides_in / 12.0, cu.clear_service_in / 12.0 - cu.clear_sides_in / 12.0
            z = LY.Rect(r.u0 - side, r.v0 - side, r.u1 + side, r.v1 + side)
            fu, fv = f.facing                               # the service side is opposite the family's facing
            z = LY.Rect(z.u0 - front * (fu > 0.7), z.v0 - front * (fv > 0.7),
                        z.u1 + front * (fu < -0.7), z.v1 + front * (fv < -0.7))
            out.append(ZoneSpec("cu", u"Condensing unit service and airflow", "keep", z, f.z0,
                                f.z1 + cu.clear_discharge_in / 12.0, f, C.REFS["cu_clear"]))
    if vm is not None and vm.room_ref:
        out += _room_zones(found, p, vm)
    return out


def drain_drop(vm, d, w, wings=()):
    """Where wing w's drain comes down; an L's is at the end of the wing unless the entry door is there.
    wings: all wings of the box, to tell a floor sink behind this wing from one inside the other wing."""
    other = {"Left": "Right", "Right": "Left"}
    sink = getattr(vm, "sink", None)            # (u, v, name) of the floor sink, read from the model
    if vm.SelectedDrainDrop.key == "sink" and sink:
        a, b = w.to_ab(sink[0], sink[1])
        in_box = w.t < a < w.length - w.t and w.t < b < w.depth - w.t
        behind = b > w.depth
        for o in wings:                         # behind this wing's back wall, yet inside the other wing
            if o is not w and behind:
                oa, ob = o.to_ab(sink[0], sink[1])
                behind = not (0.0 <= oa <= o.length and 0.0 <= ob <= o.depth)
        if in_box or behind or w.corner is None:
            drop = RF.Drop("Left" if a < 0.5 * w.length else "Right",
                           in_box if (in_box or behind) else not d.bt.frozen)
            if in_box or behind:                # no panel between the drop and the sink
                drop.sink = (a, b)
            return _with_join(vm, w, drop)
    away_from = w.entry if w.corner is None else (w.entry or other[w.far])
    return _with_join(vm, w, _with_anchor(vm, w, RF.drop_for(vm.SelectedDrainDrop.key, d.bt.frozen, away_from)))


def _with_anchor(vm, w, drop):
    """Drain drop place: the drop where the user anchored it. On a rectangle, from the end the anchor names; on an
    L, on the wing whose outer end is that end of the box, from that end (the other wing keeps the tool's spot)."""
    from walkincooler.viewmodel import anchored
    a = anchored(getattr(vm, "DrainAt", None))
    if a is None:
        return drop
    side = a[0].capitalize()
    if w.corner is None or w.far == side:
        drop.side = side
        drop.at = (side,) + a[1:]
    return drop


def _with_join(vm, w, drop):
    """Where this unit shares a side panel with the unit beside it and both drains come down at that panel, behind
    the box: this drain tees into the other's (reader.py found its drop), for one trap and one floor sink."""
    j = (getattr(vm, "drain_join", None) or {}).get(drop.side)
    if w.corner is None and j is not None and not drop.inside:
        drop.join, drop.join_name, drop.join_id = w.to_ab(j[0], j[1]) + (j[2], j[3]), j[4], j[5]
    return drop


def _drain_findings(vm, d, w, drop):
    """What to know about where the drain comes down: the floor sink it runs to, a unit standing at that end."""
    out = []
    if vm.SelectedDrainDrop.key == "sink":
        sink = getattr(vm, "sink", None)
        if not sink:
            out.append(R.Finding("drain_sink", R.WARN, u"No floor sink found for the drain",
                                 u"Pick the floor sink in the window, or choose an end of the back wall.", "indirect_waste"))
        elif drop.tail:
            out.append(R.Finding("drain_sink", R.INFO, u"The drain{2} runs {0:.1f} ft to {1}".format(
                drop.tail, sink[2], u" of wing {0}".format(w.i + 1) if w.corner is not None else u""),
                                 u"Its open end stops 2\" above the floor over the sink: an air gap, no direct "
                                 u"connection.", "indirect_waste"))
        else:
            out.append(R.Finding("drain_sink", R.WARN, u"The drain stops at the {0} end{2}: {1} is not reached".format(
                drop.side.lower(), sink[2], wing_name(w)),
                u"The sink is across a panel, or further than {0:.0f} ft of pipe at 1/4\" per ft. Run the open end to "
                u"it by hand, or pick a nearer sink.".format(RF.TAIL_MAX), "indirect_waste"))
    fed = (getattr(vm, "drain_fed", None) or {}).get(drop.side)
    if w.corner is None and fed:
        out.append(R.Finding("drain_beside", R.INFO, u"{0}'s drain tees into this one behind the shared panel".format(fed),
                             u"One trap and one floor sink serve both units.", "indirect_waste"))
    elif w.corner is None and drop.side in (getattr(vm, "beside", None) or {}):
        out.append(R.Finding("drain_beside", R.WARN, u"The drain comes down at the {0} end, where another unit stands"
                             .format(drop.side.lower()),
                             u"Left and right are this unit's own, seen from outside its doors. Keep it if both units "
                             u"drain to one floor sink there; otherwise choose the other end.", "indirect_waste"))
    return out


def shelves_hit(net, found):
    """True when a pipe of the net runs through shelving."""
    m = 0.5 * net.od_in / 12.0
    for i, j, _s in net.edges:
        (u0, u1), (v0, v1), (z0, z1) = [sorted(x) for x in zip(net.pts[i], net.pts[j])]
        for f in found:
            q = f.rect
            if f.role in ("SHELVING", "DOOR_SHELF") and u1 + m > q.u0 and u0 - m < q.u1 and v1 + m > q.v0 \
                    and v0 - m < q.v1 and z1 + m > f.z0 and z0 - m < f.z1:
                return True
    return False


def line_nets(found, p, d, drops, cu_ports=None):
    """(nets, notes): refrigerant lines and condensate drain for the equipment where it stands. drops: one per wing."""
    nets, notes = [], []
    cu = next((f for f in found if f.role == "COND_UNIT"), None)
    for w, drop in zip(p.wings, drops):
        evs = [f for f in in_wing(w, found) if f.role == "EVAP"]
        if not evs:
            continue
        if w.evap_wall is None:
            notes.append(u"Pipes not drawn{0}: the unit coolers do not all have their back square to one wall.".format(
                wing_name(w)))
            continue
        units = []
        for f in evs:
            m = catalog_evaporator(f.type_name)
            units.append((f.rect, f.z0, f.z1, m.capacity(d.td) if m is not None else 12000.0))
        tries = []
        for side in ((0.0,) if not nets else (1.0, -1.0)):          # wing 2's lines keep clear of wing 1's
            mine, more = RF.plan_lines(units, w.evap_wall, w.length, w.depth, p.height + p.panel_t,
                                       w.rect_ab(cu.rect) if cu is not None else None, cu.z0 if cu is not None else None,
                                       d.bt.frozen, p.panel_t, drop, w.back_inside(), side,
                                       [w.to_ab(u, v) + (z,) for u, v, z in cu_ports or ()] if not nets else None)
            for n in mine:
                n.wing = w.i
                n.pts = [w.to_uv(a, b) + (z,) for a, b, z in n.pts]
            tries.append((mine, more))
            if not nets or RF.apart(mine, nets) > PIPES_APART:
                break
        mine, more = max(tries, key=lambda x: RF.apart(x[0], nets)) if nets else tries[0]
        nets += mine
        notes += [(u"Wing {0}: ".format(w.i + 1) if w.corner else u"") + t for t in more]
    if any(n.system == "condensate" and shelves_hit(n, found) for n in nets):
        notes.append(u"The drain runs through shelving: move the shelving or choose another drain drop.")
    return nets, notes


def _equipment_findings(found, elec, site):
    out = []
    names = {"EVAP": u"Unit cooler", "COND_UNIT": u"Condensing unit", "CEIL_LIGHT": u"Box lights",
             "DOOR_LIGHT": u"Door lights"}
    for role in ("COND_UNIT", "EVAP", "CEIL_LIGHT", "DOOR_LIGHT"):
        off = [f for f in found if f.role == role and f.circuit is False]
        if off:
            out.append(R.Finding("circuit_" + role, R.WARN, u"{0}: {1} not on a circuit".format(names[role], len(off)),
                                 u"", None))
    cu = next((f for f in found if f.role == "COND_UNIT"), None)
    c = elec.circuit_for("condensing_unit")
    if cu is not None and cu.circuit and cu.rating and c is not None:
        it = c.items[0]
        ok = it.mca <= cu.rating <= it.mocp
        out.append(R.Finding("cu_breaker", R.PASS if ok else R.FAIL, u"Condensing unit circuit in the model: {0:.0f} A "
                             u"(MCA {1:.1f} A, MOCP {2} A)".format(float(cu.rating), it.mca, it.mocp), u"", "nec_mocp"))
    if site.roof_z is not None and site.roof_plane_z is not None and abs(site.roof_z - site.roof_plane_z) > 0.25:
        gap = site.roof_z - site.roof_plane_z
        out.append(R.Finding("roof_moved", R.WARN, u"Roof reference plane is {0:.1f} ft {1} the roof ({2})".format(
            abs(gap), u"below" if gap > 0 else u"above", site.roof_name or u"roof"),
            u"Move the plane to the roof; the condensing unit moves with it.", None))
    return out


def evaluate(vm, found, site, blocked=None):
    """Built: the plan and checks of the cooler as it stands. blocked: callable(ZoneSpec) -> [names of what is in it]."""
    b = Built()
    p = b.plan = built_plan(vm, found)
    if not p.ok:
        return b
    d = b.design = LY.box_design(vm, p)
    b.sel, voltage, b.notes = installed(d, found)
    n_door = len([f for f in found if f.role == "DOOR_LIGHT"])
    n_out = len([f for f in found if f.role == "DOOR_OUTLET"])
    b.elec = E.electrical(b.sel, d, voltage or vm.SelectedVoltage.key, box_lights=len(p.lights), door_lights=n_door,
                          box_outlets=n_out)
    facts = LY.facts(vm, p)
    facts.light_auto_off = any(f.role == "OCC_SENSOR" for f in found)
    facts.thermometer = site.thermometer
    facts.evap_clear_in = evap_back_clear_in(found, p)
    facts.roof_edge_ft, facts.intake_ft = site.roof_edge_ft, site.intake_ft
    facts.service_receptacle_ft = site.receptacle_ft
    facts.roof_above_grade_ft = site.roof_plane_z
    has_cu = any(f.role == "COND_UNIT" for f in found)
    facts.roof_found = (site.roof_z is not None) if has_cu else None
    b.findings = R.check(d, b.sel, b.elec, facts)
    if has_cu and site.receptacle_ft is None:               # the rule counts the planned one; none is modelled
        b.findings = [f for f in b.findings if f.key != "service_rcpt"]
        b.findings.append(R.Finding("service_rcpt", R.WARN, u"No receptacle found on the roof near the condensing unit",
                                    u"A GFCI receptacle is required within 25 ft.", "nec_service_rcpt"))
    b.findings += _equipment_findings(found, b.elec, site)
    b.zones = zone_specs(found, p, vm)
    for z in b.zones:
        names = blocked(z) if blocked is not None else []
        z.status = u", ".join(names) if names else u"Clear"
        if names:
            b.findings.append(R.Finding("zone_" + z.key, R.WARN, u"{0}: {1} in it".format(z.name, z.status), u"", z.code))
    drops = [drain_drop(vm, d, w, p.wings) for w in p.wings]
    b.nets, notes = line_nets(found, p, d, drops, getattr(site, "cu_ports", None))
    p.pipes = [(n.system, n.pts[i][:2], n.pts[j][:2]) for n in b.nets for i, j, _s in n.edges
               if n.pts[i][:2] != n.pts[j][:2]]
    b.notes += notes
    for n in b.notes:
        b.findings.append(R.Finding("note", R.WARN, n, u"", None))
    for n in b.nets:
        if n.system == "suction":
            b.findings.append(R.Finding("line_set", R.INFO, u"Suction {0:g}\" OD, liquid {1:g}\" OD, about {2:.0f} ft"
                                        .format(n.od_in, next((x.od_in for x in b.nets if x.system == "liquid" and x.wing == n.wing), 0.0),
                                                n.length()) + wing_name(p.wings[n.wing]),
                                        u"Check oil return in the suction riser (trap at its foot)." + (
                                            u" The line sets of both wings join at the condensing unit." if p.is_l
                                            else u""), "line_set"))
        elif n.system == "condensate" and drops[n.wing].joined:
            b.findings.append(R.Finding("drain_drop", R.INFO, u"The drain tees into {0}'s drain behind the shared "
                                        u"panel".format(drops[n.wing].join_name or u"the other unit"),
                                        u"One trap and one floor sink serve both units; the drain slopes all the way "
                                        u"to the tee.", "indirect_waste"))
        elif n.system == "condensate":
            drop = drops[n.wing]
            cold = d.bt.frozen and drop.inside
            b.findings.append(R.Finding("drain_drop", R.WARN if cold else R.INFO,
                                        u"Trapped 3/4\" drain drops {0}, open end 6\" above the floor".format(
                                            drop.text() + wing_name(p.wings[n.wing])),
                                        u"In a freezer the trap freezes: drop the drain outside the box." if cold
                                        else u"Connect it to a drain through an air gap.", "indirect_waste"))
            b.findings += _drain_findings(vm, d, p.wings[n.wing], drop)
    b.findings.sort(key=lambda f: R.ORDER[f.status])
    return b
