# -*- coding: utf-8 -*-
"""What the basic rough-in (roughin.py) reads from the model: the connection points of a row's fixtures, the project's
pipe, duct and conduit types with their sizes, and the pipes and ducts that stand around. (Revit / IronPython.)"""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    ElementMulticategoryFilter,
    FamilyInstance,
    FilteredElementCollector,
    Outline,
    XYZ,
)

from adarestroom import builder as B
from adarestroom import dwv as DWV
from adarestroom import elec as EL
from odishared import flow as F
from adarestroom import hvac as HV
from adarestroom import roughmath as R
from adarestroom import supply as SUP
from adarestroom import supplymath as S

IN = B.IN
PIPES = ("san", "cw", "hw")
DUCTS = {"exh": "exhaust", "sup": "supply"}

# Standard connection points of a family without connectors: (system, along the wall, above the floor, size); along:
# + to the right as you face the fixture. A water closet's drain comes up through the floor, WC_ROUGH from the wall.
STANDARD = {
    "lav": (("san", 0.0, 17.0, 1.5), ("hw", -4.0, 21.0, 0.5), ("cw", 4.0, 21.0, 0.5)),
    "wc": (("san", 0.0, 0.0, 3.0), ("cw", -6.0, 8.0, 0.5)),
    "urinal": (("san", 0.0, 17.0, 2.0), ("cw", 0.0, 44.0, 0.75)),
}
WC_ROUGH = 12.0
CATS = (BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting, BuiltInCategory.OST_PipeAccessory,
        BuiltInCategory.OST_FlexPipeCurves, BuiltInCategory.OST_DuctCurves, BuiltInCategory.OST_DuctFitting,
        BuiltInCategory.OST_DuctAccessory, BuiltInCategory.OST_FlexDuctCurves, BuiltInCategory.OST_Conduit,
        BuiltInCategory.OST_ConduitFitting, BuiltInCategory.OST_CableTray)
WALL_BOX = {"switch": "switch", "gfci": "receptacle", "dryer": "hand dryer", "emergency": "emergency light",
            "strobe": "strobe"}


def multi(cats=CATS):
    return ElementMulticategoryFilter(List[BuiltInCategory](list(cats)))


# ---------------------------------------------------------------------------
# Connection points
# ---------------------------------------------------------------------------
def _axes(inf):
    """(origin, U, V) of a room: U along the wet wall, V into the room (XYZ, unit)."""
    fr = inf.room_frame()
    o = fr.pt(0.0, 0.0)
    return o, fr.pt(1.0, 0.0).Subtract(o).Normalize(), fr.pt(0.0, 1.0).Subtract(o).Normalize()


def _nearest_wall(inf, p, hu=0.0, hv=0.0):
    """(u, v of the point on the nearest wall's face, the way into that wall) for p, a thing 2 hu x 2 hv big."""
    o, U, V = _axes(inf)
    d = p.Subtract(o)
    u, v = d.DotProduct(U) / IN, d.DotProduct(V) / IN
    walls = [(abs(v - hv), (u, 0.0), V.Negate()), (abs(inf.D - v - hv), (u, inf.D), V),
             (abs(u - hu), (0.0, v), U.Negate()), (abs(inf.W - u - hu), (inf.W, v), U)]
    _gap, at, into = min(walls, key=lambda w: w[0])
    return at, into


def standard_points(rf, inf, e, role):
    """[(system, XYZ, the way into the wall or floor, size)] for a fixture whose family has no connectors."""
    bb = e.get_BoundingBox(None)
    if bb is None:
        return []
    _o, U, V = _axes(inf)
    half = ((bb.Max.X - bb.Min.X) / 2.0 / IN, (bb.Max.Y - bb.Min.Y) / 2.0 / IN)
    at, into = _nearest_wall(inf, bb.Min.Add(bb.Max).Multiply(0.5), abs(U.X) * half[0] + abs(U.Y) * half[1],
                             abs(V.X) * half[0] + abs(V.Y) * half[1])
    right = into.CrossProduct(XYZ.BasisZ)                        # as you face the wall
    fr, out = inf.room_frame(), []
    for sys, along, z, dia in STANDARD.get(role, ()):
        p = fr.pt(at[0], at[1]).Add(right.Multiply(along * IN))
        p, way = XYZ(p.X, p.Y, rf.z0 + z * IN), into
        if z <= 0.0:
            p, way = p.Subtract(into.Multiply(WC_ROUGH * IN)), XYZ.BasisZ.Negate()
        out.append((sys, p, way, dia))
    return out


def _fixture(doc, rf, inf, e, role, key, want, notes_bare):
    """[(roughmath.Point, Connector or None)] of one plumbing fixture."""
    fallback = (inf.t or 0.0) + B.DEFAULT_CHASE_IN / 2.0
    dfu, drain0, _vent, _rim = DWV.FIXTURE_DEFAULTS[role]
    spec = SUP._spec(inf, role)
    got = []
    san = DWV._sanitary_connector(e)
    if san is not None:
        got.append(("san", san.Origin, san.CoordinateSystem.BasisZ, max(drain0, DWV._size_up(san.Radius * 24.0)), san))
    for k, c in SUP.water_connectors(e).items():
        least = ((spec.cw if k == "cw" else spec.hw) if spec is not None else None) or 0.5
        got.append((k, c.Origin, c.CoordinateSystem.BasisZ, max(least, round(c.Radius * 96.0) / 4.0), c))
    have = set(g[0] for g in got)
    extra = [s + (None,) for s in standard_points(rf, inf, e, role) if s[0] not in have and s[0] in want]
    if extra:
        notes_bare.append(u"{0} ({1})".format(key.upper(), B.elem_name(e.Symbol)))
    out = []
    for sys, p, way, dia, con in got + extra:
        if sys not in want:
            continue
        depth = 0.0
        if abs(way.Z) < 0.7:
            depth = DWV._wall_center_offset(doc, p, XYZ(way.X, way.Y, 0.0).Normalize(), 0.5, fallback)[0]
        load = dfu if sys == "san" else ((spec.wsfu if sys == "cw" else spec.wsfu_h) if spec is not None else 1.0)
        out.append((R.Point(key, sys, rf.apz(p), rf.dir(way), dia, None, depth, load, spec), con))
    return out


def _box_point(e):
    """Where a wall device's box is: its power connector, else the middle of what you see of it."""
    for c in DWV._connectors(e):
        try:
            if str(c.Domain) == "DomainElectrical":
                return c.Origin
        except Exception:
            pass
    bb = e.get_BoundingBox(None)
    return bb.Min.Add(bb.Max).Multiply(0.5) if bb is not None else None


def _air(rf, inf, e, role, key, notes):
    kind = HV.TERMINAL_ROLES[role]
    con = HV._hvac_connector(e, kind)
    if con is None:
        notes.append(u"{0} has no duct connector: no duct drawn to it.".format(B.elem_name(e.Symbol)))
        return []
    cfm = HV._terminal_airflow(e, kind, inf)
    return [(R.Point(key, "exh" if kind == "exhaust" else "sup", rf.apz(con.Origin),
                     rf.dir(con.CoordinateSystem.BasisZ), HV._connector_dia_in(con, cfm), None, 0.0, cfm), con)]


def read_points(doc, row, opt, notes):
    """(RowFrame, the row's first Info, env for roughmath, [Point], {(fixture key, system): Connector})."""
    ceiling = opt.get("ceiling_h") or 96.0
    rf, _fx, kw, gnotes, ref = DWV.gather(doc, row, ceiling)
    want = set(opt.get("systems") or R.SYSTEMS + ("el",))
    points, cons, count, bare, deep = [], {}, {}, [], 60.0
    for inf in row:
        deep = max(deep, rf.apz(inf.room_frame().pt(0.0, inf.D))[1])
        for mid in inf.member_ids:
            e = doc.GetElement(mid)
            if not isinstance(e, FamilyInstance):
                continue
            role = B.parse_tag(e)[1] or ""
            got = []
            n = count.get(role, 0) + 1
            if role in DWV.FIXTURE_DEFAULTS:
                got = _fixture(doc, rf, inf, e, role, u"{0}{1}".format(DWV.SHORT[role].lower(), n), want, bare)
            elif role in HV.TERMINAL_ROLES and ("exh" if HV.TERMINAL_ROLES[role] == "exhaust" else "sup") in want:
                got = _air(rf, inf, e, role, u"{0}{1}".format(role.replace("_", " "), n), notes)
            elif role in WALL_BOX and "el" in want and _box_point(e) is not None:
                p = _box_point(e)
                got = [(R.Point(u"{0} {1}".format(WALL_BOX[role], n), "el", rf.apz(p), rf.dir(_nearest_wall(inf, p)[1]),
                                0.75, 0.922, (inf.t or 0.0) + 1.0), None)]
            else:
                continue
            count[role] = n
            for pt, con in got:
                points.append(pt)
                if con is not None:
                    cons[(pt.key, pt.sys)] = con
    notes += [n for n in gnotes if n.startswith(u"No wall behind")]
    if bare:
        notes.append(u"Standard connection points used where the family has no connector (the pipe ends at the wall or "
                     u"floor, not joined): " + u", ".join(sorted(set(bare))))
    side = opt.get("outlet") or "hi"
    if opt.get("flow") is not None:
        side = F.row_outlet(opt["flow"], (rf.A.X, rf.A.Y), (rf.P.X, rf.P.Y)).side
    env = {"a_lo": kw["a_lo"], "a_hi": kw["a_hi"], "p_wall": kw["p_main"], "ceiling": ceiling, "side": side,
           "slope": opt.get("slope") or 0.25, "invert": opt.get("invert"), "depth": deep}
    return rf, ref, env, points, cons


# ---------------------------------------------------------------------------
# Types and sizes
# ---------------------------------------------------------------------------
def _lacks(doc, ptype):
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    return [n for g, n in ((G.Segments, u"pipe sizes"), (G.Elbows, u"elbow"), (G.Junctions, u"tee"))
            if not DWV._rules(doc, ptype, g)]


def _pipe_system(doc, k, points, name, notes):
    """(PipeType, (main size, outside)) of one piping system, the points' sizes set to the type's. ValueError: why the
    project cannot carry it."""
    ptype = (DWV.pick_pipe_type(doc, name) or DWV.pick_pipe_type(doc)) if k == "san" else SUP._water_type(doc, k, name)
    if ptype is None:
        raise ValueError(u"no pipe type is loaded in this project")
    if name and DWV._name(ptype) != name:
        notes.append(u'{0}: pipe type "{1}" is not in this project; "{2}" used.'.format(R.LABEL[k], name,
                                                                                       DWV._name(ptype)))
    gone = _lacks(doc, ptype)
    if gone:
        raise ValueError(u'pipe type "{0}" has no {1} in its routing preferences; choose another type'.format(
            DWV._name(ptype), u", ".join(gone)))
    table = SUP._water_sizes(doc, k, ptype)

    def fit(d):
        return ([s for s in table if s[0] >= d - 0.01] or [table[-1]])[0]
    mine = [p for p in points if p.sys == k]
    for p in mine:
        p.dia, p.od = fit(p.dia)[0], fit(p.dia)[2]
    if k == "san":
        main = R.drain_size(sum(p.load for p in mine), len([p for p in mine if p.key.startswith("wc")]),
                            max(p.dia for p in mine))
    else:
        fx = [S.Fixture(p.key, {k: None}, p.load, p.load, {k: p.dia}, getattr(p.ref, "flush_valve", False))
              for p in mine if not p.key.startswith("fd")]
        main = S.size_main(k, fx, table, allow_overspeed=True)[0] if fx else 0.75
    return ptype, (fit(main)[0], fit(main)[2])


def setup_types(doc, points, opt, notes):
    """Inside a transaction. (ss for roughin.Net, {system: (size, outside)} of the mains). A system the project has no
    usable type for is left out, and said."""
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    from Autodesk.Revit.DB.Plumbing import PipingSystemType
    ss, sizes = {"ptypes": {}}, {}
    have = set(p.sys for p in points)
    _pt, sysid = B._pipe_setup(doc)
    named = {"san": (opt.get("pipe_type"), MSC.Sanitary, "Sanitary"),
             "cw": (opt.get("cw_pipe_type"), MSC.DomesticColdWater, "Domestic Cold Water"),
             "hw": (opt.get("hw_pipe_type"), MSC.DomesticHotWater, "Domestic Hot Water")}
    for k in PIPES:
        if k not in have:
            continue
        name, cls, nm = named[k]
        try:
            ss["ptypes"][k], sizes[k] = _pipe_system(doc, k, points, name, notes)
        except ValueError as ex:
            notes.append(u"{0} not drawn: {1}.".format(R.LABEL[k], ex))
            continue
        ss[k] = sysid[k] if k in sysid else PipingSystemType.Create(doc, cls, nm).Id
    if have & set(DUCTS):
        dt = HV.pick_duct_type(doc, opt.get("duct_type")) or HV.pick_duct_type(doc)
        ids = HV._setup_systems(doc, [DUCTS[k] for k in DUCTS if k in have], notes)
        if dt is None or ids is None or not HV._is_round_duct_type(dt) or not HV._has_elbow_rule(doc, dt):
            notes.append(u"Ducts not drawn: the project has no round duct type with an elbow in its routing "
                         u"preferences.")
        else:
            ss["duct"] = dt
            for k in sorted(have & set(DUCTS)):
                mine = [p for p in points if p.sys == k]
                ss[k] = ids[DUCTS[k]]
                d = max([p.dia for p in mine] + [HV.H.duct_diameter_for_cfm(sum(p.load for p in mine))])
                sizes[k] = (d, d)
    if "el" in have:
        ct = EL.pick_conduit_type(doc, opt.get("conduit_type")) or EL.pick_conduit_type(doc)
        if ct is None:
            notes.append(u"Conduit stub-ups not drawn: the project has no conduit type.")
        else:
            ss["conduit"], sizes["el"] = ct, (0.75, 0.922)
    return ss, sizes


# ---------------------------------------------------------------------------
# What stands around
# ---------------------------------------------------------------------------
def outside(e):
    """Outside size of a pipe, duct, conduit or tray, inches."""
    for bp in (BuiltInParameter.RBS_PIPE_OUTER_DIAMETER, BuiltInParameter.RBS_CONDUIT_OUTER_DIAM_PARAM,
               BuiltInParameter.RBS_CURVE_DIAMETER_PARAM):
        p = e.get_Parameter(bp)
        if p is not None and p.HasValue and p.AsDouble() > 0.0:
            return p.AsDouble() / IN
    wh = [e.get_Parameter(bp) for bp in (BuiltInParameter.RBS_CURVE_WIDTH_PARAM,
                                         BuiltInParameter.RBS_CURVE_HEIGHT_PARAM)]
    return max([p.AsDouble() / IN for p in wh if p is not None] or [6.0])      # rectangular: taken as round


def pieces(rf, elems, owner):
    """Pipes, ducts and conduits as planner obstacles."""
    out = []
    for e in elems:
        crv = getattr(e.Location, "Curve", None)
        if crv is not None:
            out.append((rf.apz(crv.GetEndPoint(0)), rf.apz(crv.GetEndPoint(1)), outside(e), "yours",
                        "{0}:{1}".format(owner, B.eid_val(e.Id))))
    return out


def around(doc, rf, env, cuts, own=()):
    """Pipes, ducts and conduits in the model near the row, as planner obstacles; own: ids of the row's, left out.
    cuts: {system: XYZ}: what starts at a cut-off is what that system joins, in the way of the others only."""
    pad = 36.0
    cs = [rf.xyz((a, p, z)) for a in (env["a_lo"] - pad, env["a_hi"] + pad) for p in (-pad, env["depth"] + pad)
          for z in (-48.0, env["ceiling"] + 60.0)]
    box = Outline(XYZ(min(c.X for c in cs), min(c.Y for c in cs), min(c.Z for c in cs)),
                  XYZ(max(c.X for c in cs), max(c.Y for c in cs), max(c.Z for c in cs)))
    out = []
    for e in FilteredElementCollector(doc).WherePasses(multi()).WherePasses(BoundingBoxIntersectsFilter(box)) \
            .WhereElementIsNotElementType():
        crv = getattr(e.Location, "Curve", None)
        if crv is None or B.eid_val(e.Id) in own:
            continue
        a, b = crv.GetEndPoint(0), crv.GetEndPoint(1)
        past = [k for k, q in cuts.items() if min(a.DistanceTo(q), b.DistanceTo(q)) < 0.1]
        out.append((rf.apz(a), rf.apz(b), outside(e), "yours",
                    "goes:" + past[0] if past else "yours:{0}".format(B.eid_val(e.Id))))
    return out
