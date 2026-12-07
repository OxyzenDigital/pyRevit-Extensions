# -*- coding: utf-8 -*-
"""Check of a placed cooler: the plan, equipment, code findings, clearance zones and pipe routes worked out from what
stands in the model (reader.py), not from the design.

Positions are feet in the cooler frame (u, v as layout.py, z above the level). Pure Python (IronPython 2.7 / CPython 3).
"""

from walkincooler import catalog as C
from walkincooler import electrical as E
from walkincooler import layout as LY
from walkincooler import loadcalc as LC
from walkincooler import refrigerant as RF
from walkincooler import rules as R

WALLS = ("Back", "Left", "Right")


class Found(object):
    """One placed element: role (builder tag), id, rect, z0 / z1, facing (u, v) and what its family type says."""

    def __init__(self, role, eid, rect, z0=0.0, z1=0.0, label=u"", type_name=u"", facing=(0.0, 1.0), circuit=None,
                 rating=None, shelf_in=None):
        self.role, self.id, self.rect, self.z0, self.z1 = role, eid, rect, z0, z1
        self.label, self.type_name, self.facing = label, type_name, facing
        self.circuit = circuit            # True / False; None: not something we circuit
        self.rating = rating              # breaker, A
        self.shelf_in = shelf_in          # lowest shelf above the floor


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


class ZoneSpec(object):
    def __init__(self, key, name, kind, rect, z0, z1, owner, code):
        self.key, self.name, self.kind, self.rect, self.z0, self.z1 = key, name, kind, rect, z0, z1
        self.owner, self.code = owner, code


class Built(object):
    """Everything the Check tab shows."""

    def __init__(self):
        self.plan = self.design = self.sel = self.elec = None
        self.findings, self.zones, self.nets, self.notes = [], [], [], []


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


def built_plan(vm, found):
    """layout.Plan with the box and doors of the settings read back (vm) and the items where they stand."""
    p = LY.plan_from(vm)
    if not p.ok:
        return p
    by = {}
    for f in found:
        by.setdefault(f.role, []).append(f)
    p.items = [i for i in p.items if i.kind in ("wall", "door", "mullions")]
    p.lights = []
    styles = {"SIDE_DOOR": "entry", "DOOR_SHELF": "shelf", "SHELVING": "shelf", "CEIL_LIGHT": "light",
              "EVAP": "evap", "COND_UNIT": "cu"}
    for f in found:
        kind = styles.get(f.role)
        if kind:
            r = f.rect
            if kind == "entry":                             # its part in the wall, not the leaf standing open
                u0 = 0.0 if abs(r.u1) + abs(r.u0) < abs(p.ext_w - r.u0) + abs(p.ext_w - r.u1) else p.ext_w - p.panel_t
                r = LY.Rect(u0, r.v0, u0 + p.panel_t, r.v1)
            p.items.append(LY.Item("id:{0}".format(f.id), kind, r, f.label, ids=[f.id], built=True))
    p.lights = [(0.5 * (f.rect.u0 + f.rect.u1), 0.5 * (f.rect.v0 + f.rect.v1)) for f in by.get("CEIL_LIGHT", [])]
    front, back, t = by.get("DOOR_SHELF", []), by.get("SHELVING", []), p.panel_t
    v0 = max([f.rect.v1 for f in front] or [t])
    v1 = min([b.rect.v0 for b in back] or [p.ext_d - t])
    p.aisle_in = 12.0 * narrowest_aisle(front, back, t, p.ext_d)
    if v1 > v0:
        p.items.append(LY.Item("aisle", "aisle", LY.Rect(t, v0, p.ext_w - t, v1), u"Aisle", "box"))
    low = [f.shelf_in for f in front + back if f.shelf_in is not None]
    p.lowest_shelf_in = min(low) if low else None
    walls = set(wall_behind(f.facing) for f in by.get("EVAP", []))
    p.evap_wall = walls.pop() if len(walls) == 1 else None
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


def evap_back_clear_in(found, p):
    """Smallest gap behind a unit cooler, inches."""
    gaps = []
    for f in found:
        if f.role != "EVAP":
            continue
        w = wall_behind(f.facing)
        if w:
            t = p.panel_t
            gaps.append({"Back": p.ext_d - t - f.rect.v1, "Left": f.rect.u0 - t,
                         "Right": p.ext_w - t - f.rect.u1}[w] * 12.0)
    return round(min(gaps) * 4.0) / 4.0 if gaps else None       # to 1/4"


def zone_specs(found, p):
    """Clearances of the cooler as it stands."""
    out = []
    by = dict((f.role, f) for f in reversed(found))
    aisle = p.item("aisle")
    anchor = by.get("SIDE_DOOR") or by.get("DOOR_SHELF") or by.get("SHELVING") or by.get("EVAP")
    if aisle is not None and anchor is not None:
        out.append(ZoneSpec("aisle", u"Cooler aisle {0:.0f}\"".format(p.aisle_in), "work", aisle.rect, 0.0, 80.0 / 12.0,
                            anchor, C.REFS["aisle"]))
    for f in found:
        r = f.rect
        if f.role == "EVAP":
            w, t = wall_behind(f.facing), p.panel_t
            gap = {"Back": LY.Rect(r.u0, r.v1, r.u1, p.ext_d - t), "Left": LY.Rect(t, r.v0, r.u0, r.v1),
                   "Right": LY.Rect(r.u1, r.v0, p.ext_w - t, r.v1)}.get(w)
            if gap is not None and min(gap.w, gap.d) > 0.1:
                out.append(ZoneSpec("evap", u"Air space behind unit cooler", "keep", gap, f.z0, f.z1, f,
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
    return out


def drain_drop(vm, d):
    return RF.drop_for(vm.SelectedDrainDrop.key, d.bt.frozen, vm.SelectedSideDoor.wall if vm.SelectedSideDoor else None)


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


def line_nets(found, p, d, drop):
    """(nets, notes): refrigerant lines and condensate drain for the equipment where it stands."""
    evs = [f for f in found if f.role == "EVAP"]
    if not evs:
        return [], []
    if p.evap_wall is None:
        return [], [u"Pipes not drawn: the unit coolers do not all have their back square to one wall."]
    units = []
    for f in evs:
        m = catalog_evaporator(f.type_name)
        units.append((f.rect, f.z0, f.z1, m.capacity(d.td) if m is not None else 12000.0))
    cu = next((f for f in found if f.role == "COND_UNIT"), None)
    nets, notes = RF.plan_lines(units, p.evap_wall, p.ext_w, p.ext_d, p.height + p.panel_t,
                                cu.rect if cu is not None else None, cu.z0 if cu is not None else None, d.bt.frozen,
                                p.panel_t, drop)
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
    b.zones = zone_specs(found, p)
    for z in b.zones:
        names = blocked(z) if blocked is not None else []
        z.status = u", ".join(names) if names else u"Clear"
        if names:
            b.findings.append(R.Finding("zone_" + z.key, R.WARN, u"{0}: {1} in it".format(z.name, z.status), u"", z.code))
    drop = drain_drop(vm, d)
    b.nets, notes = line_nets(found, p, d, drop)
    p.pipes = [(n.system, n.pts[i][:2], n.pts[j][:2]) for n in b.nets for i, j, _s in n.edges
               if n.pts[i][:2] != n.pts[j][:2]]
    b.notes += notes
    for n in b.notes:
        b.findings.append(R.Finding("note", R.WARN, n, u"", None))
    for n in b.nets:
        if n.system == "suction":
            b.findings.append(R.Finding("line_set", R.INFO, u"Suction {0:g}\" OD, liquid {1:g}\" OD, about {2:.0f} ft"
                                        .format(n.od_in, next((x.od_in for x in b.nets if x.system == "liquid"), 0.0),
                                                n.length()),
                                        u"Check oil return in the suction riser (trap at its foot).", "line_set"))
        elif n.system == "condensate":
            cold = d.bt.frozen and drop.inside
            b.findings.append(R.Finding("drain_drop", R.WARN if cold else R.INFO,
                                        u"Trapped 3/4\" drain drops {0}, open end 6\" above the floor".format(drop.text()),
                                        u"In a freezer the trap freezes: drop the drain outside the box." if cold
                                        else u"Connect it to a drain through an air gap.", "indirect_waste"))
    b.findings.sort(key=lambda f: R.ORDER[f.status])
    return b
