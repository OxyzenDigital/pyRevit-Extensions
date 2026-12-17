# -*- coding: utf-8 -*-
"""Build the drain-waste-vent (DWV) network of a row of restrooms as connected Revit pipes and fittings.

Works from what is in the model, not from the dialog: the row's restrooms (single, in a row,
mirrored, edited) are read back, and every fixture's sanitary connector gives its outlet and direction.
dwvmath.plan() lays the network out and checks it (IPC); this module

  1. sets up the system settings: a DWV pipe type (routing preferences: bends, sanitary tee, reducer,
     plug, and a cross for back-to-back fixtures), the drain slopes in Pipe Settings, the Sanitary and
     Vent piping system types;
  2. places the network (tagged dwv_*, with the first room's ID): loaded Autodesk wyes on the main (placed and turned by hand - Revit's
     routing preferences cannot use a wye as a junction), main segments between them, 1/8 bends and
     sanitary tees from the pipe type, risers, trap arms connected to the fixtures, the vent header and
     its riser, cleanouts with plugs, and the open end for the building sewer;
  3. gives every pipe its system type (Sanitary / Vent) and tags everything ROLE=dwv_* with the rid of
     the row's first room, so the network can be removed and rebuilt when the row is edited.

Row coordinates (inches): a along the wet wall (U of the first-built room), p = V (into the rooms),
z from the level. p = 0 is the base-wall face of the wet wall.
"""

import math
import os

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ElementId,
    ElementTransformUtils,
    FamilyInstance,
    FilteredElementCollector,
    Line,
    MEPSystem,
    Wall,
    XYZ,
)
from Autodesk.Revit.DB.Structure import StructuralType

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import dwvmath as D
from odishared.dwvfit import orient as _orient
from adarestroom import roughmath as RMT

IN = B.IN
DWV_TYPE_NAME = "ODI - DWV"
OOTB_WYE = u"Wye 45 Deg - PVC - Sch 40 - DWV"          # Revit's own wye (Autodesk family library)
WYE_SIZES = (1.5, 2.0, 2.5, 3.0, 4.0, 5.0, 6.0)

# role -> (DFU, drain, vent, flood-level rim AFF); IPC 709.1 values as in catalog.FIXTURES
FIXTURE_DEFAULTS = {
    "wc": (4, 3.0, 2.0, 17.0),
    "lav": (1, 1.5, 1.25, 34.0),
    "urinal": (4, 2.0, 1.5, 17.0),
    "floor_drain": (2, 2.0, 1.5, 0.0),
}
SHORT = {"wc": "WC", "lav": "LAV", "urinal": "UR", "floor_drain": "FD"}


def _name(e):
    return B.elem_name(e)


# ---------------------------------------------------------------------------
# System settings
# ---------------------------------------------------------------------------
def _rules(doc, pt, group):
    rpm = pt.RoutingPreferenceManager
    out = []
    for i in range(rpm.GetNumberOfRules(group)):
        e = doc.GetElement(rpm.GetRule(group, i).MEPPartId)
        if e is not None:
            out.append(e)
    return out


def _sym_label(e):
    try:
        return u"{0}: {1}".format(e.FamilyName, _name(e))
    except Exception:
        return _name(e)


def _dwv_score(doc, pt):
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    n = _name(pt).upper()
    s = 0
    if n == DWV_TYPE_NAME.upper():
        s += 100
    if n == u"PVC - DWV":                           # Revit's own (copied from the Plumbing template)
        s += 150
    for k in ("DWV", "SANIT", "CAST IRON", "PVC", "ABS", "WASTE", "SOIL"):
        if k in n:
            s += 10
    for e in _rules(doc, pt, G.Junctions):
        if "SANIT" in _sym_label(e).upper():
            s += 20
    for g in (G.Elbows, G.Junctions, G.Caps):
        if _rules(doc, pt, g):
            s += 5
    return s


def pick_pipe_type(doc, name=None):
    from Autodesk.Revit.DB.Plumbing import PipeType
    types = list(FilteredElementCollector(doc).OfClass(PipeType))
    if name:
        for pt in types:
            if _name(pt) == name:
                return pt
        return None
    if not types:
        return None
    return max(types, key=lambda pt: _dwv_score(doc, pt))


def pipe_type_names(doc):
    from Autodesk.Revit.DB.Plumbing import PipeType
    types = sorted(FilteredElementCollector(doc).OfClass(PipeType), key=lambda pt: -_dwv_score(doc, pt))
    return [_name(pt) for pt in types]


def setup_system(doc, opt, notes, checks):
    """Inside a transaction. Returns dict(ptype, san, vent) or None when the project cannot carry pipes."""
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    from Autodesk.Revit.DB.Plumbing import PipeSettings, PipingSystemType

    name = opt.get("pipe_type")
    ptype = pick_pipe_type(doc, name) if name else None
    if ptype is None:
        ptype = pick_pipe_type(doc, None)
        if ptype is None:
            raise ValueError(u"No PipeType is loaded in this project.")
        if notes is not None:
            if name:
                notes.append(
                    u'DWV: saved pipe type "{0}" is not loaded in this project; using "{1}".'.format(
                        name, _name(ptype)
                    )
                )
            else:
                notes.append(u'DWV: auto-selected loaded pipe type "{0}".'.format(_name(ptype)))
    if opt.get("need_cross") and not _rules(doc, ptype, G.Crosses):
        raise ValueError(u'Pipe type "{0}" has no cross routing rule. Configure a compatible double sanitary '
                         u'tee before building back-to-back fixtures.'.format(_name(ptype)))
    got = dict((g, _rules(doc, ptype, g)) for g in (G.Elbows, G.Junctions, G.Transitions, G.Caps))
    miss = [lab for g, lab in ((G.Elbows, "bends"), (G.Junctions, "sanitary tee"), (G.Transitions, "reducer"),
                               (G.Caps, "cleanout plug")) if not got[g]]
    tee = got[G.Junctions][0] if got[G.Junctions] else None
    tee_ok = tee is not None and "SANIT" in _sym_label(tee).upper()
    checks.append(D.Check(not miss, "Pipe type",
                          u'"{0}" routing preferences: {1}'.format(
                              _name(ptype), u"bends, junction, reducer, plug present" if not miss else
                              u"missing " + u", ".join(miss) + u" - fittings there are left open"), "warn"))
    checks.append(D.Check(tee_ok, "IPC 706.3",
                          u"Junction fitting {0}{1}".format(
                              _sym_label(tee) if tee else u"(none)",
                              u"" if tee_ok else u" - use a sanitary tee for horizontal-to-vertical drains"), "warn"))
    # Slopes in Pipe Settings (Revit keeps them in percent): 1/8" and 1/4" per ft.
    ps = PipeSettings.GetPipeSettings(doc)
    have = list(ps.GetPipeSlopes())
    for ipf in sorted(set([opt.get("slope", 0.25), 0.125, 0.25])):
        pct = ipf / 12.0 * 100.0
        if not any(abs(h - pct) < 1e-3 or abs(h - ipf / 12.0) < 1e-6 for h in have):
            try:
                ps.AddPipeSlope(pct)
                notes.append(u'Pipe Settings: slope {0:g}"/ft added.'.format(ipf))
            except Exception:
                pass
    sysid = {}
    for st in FilteredElementCollector(doc).OfClass(PipingSystemType):
        try:
            cls = st.SystemClassification
        except Exception:
            continue
        for key, val in (("san", MSC.Sanitary), ("vent", MSC.Vent)):
            if cls == val and key not in sysid:
                sysid[key] = st.Id
    for key, val, nm in (("san", MSC.Sanitary, "Sanitary"), ("vent", MSC.Vent, "Vent")):
        if key not in sysid:
            try:
                sysid[key] = PipingSystemType.Create(doc, val, nm).Id
                notes.append(u"Piping system type {0} created.".format(nm))
            except Exception as ex:
                notes.append(u"Piping system type {0} missing and not created: {1}".format(nm, ex))
                return None
    sizes = set()
    try:
        from Autodesk.Revit.DB.Plumbing import PipeSegment
        seg = doc.GetElement(_rules_ids(ptype, G.Segments)[0])
        if isinstance(seg, PipeSegment):
            sizes = set(round(s.NominalDiameter * 12.0, 3) for s in seg.GetSizes())
    except Exception:
        pass
    return {"ptype": ptype, "san": sysid["san"], "vent": sysid["vent"], "sizes": sizes,
            "has_cross": bool(_rules(doc, ptype, G.Crosses))}


def _rules_ids(pt, group):
    rpm = pt.RoutingPreferenceManager
    return [rpm.GetRule(group, i).MEPPartId for i in range(rpm.GetNumberOfRules(group))]


# ---------------------------------------------------------------------------
# Row frame and fixtures read from the model
# ---------------------------------------------------------------------------
class RowFrame(object):
    def __init__(self, origin, A, P, level):
        self.o = XYZ(origin.X, origin.Y, 0.0)
        self.A = XYZ(A.X, A.Y, 0.0).Normalize()
        self.P = XYZ(P.X, P.Y, 0.0).Normalize()
        self.level = level
        self.z0 = level.Elevation

    def xyz(self, q):
        a, p, z = q
        return XYZ(self.o.X + (self.A.X * a + self.P.X * p) * IN,
                   self.o.Y + (self.A.Y * a + self.P.Y * p) * IN,
                   self.z0 + z * IN)

    def vec(self, d):
        return XYZ(self.A.X * d[0] + self.P.X * d[1], self.A.Y * d[0] + self.P.Y * d[1], d[2]).Normalize()

    def apz(self, pt):
        d = XYZ(pt.X - self.o.X, pt.Y - self.o.Y, 0.0)
        return (d.DotProduct(self.A) / IN, d.DotProduct(self.P) / IN, (pt.Z - self.z0) / IN)

    def dir(self, v):
        return (v.X * self.A.X + v.Y * self.A.Y, v.X * self.P.X + v.Y * self.P.Y, v.Z)


def _walls_near(doc, pt, along, max_in=24.0):
    """Base walls (not finish walls) whose line runs along `along` (XYZ) nearest pt: [(dist_ft, wall, curve)]."""
    out = []
    for w in FilteredElementCollector(doc).OfClass(Wall):
        if w.GroupId != ElementId.InvalidElementId or (B.parse_tag(w)[1] or "").startswith("finish_wall"):
            continue
        crv = getattr(w.Location, "Curve", None)
        if not isinstance(crv, Line):
            continue
        dv = crv.Direction
        if abs(dv.X * along.X + dv.Y * along.Y) < 0.99:
            continue
        z = crv.GetEndPoint(0).Z
        q = XYZ(pt.X, pt.Y, z)
        res = crv.Project(q)
        if res is None:
            continue
        dist = res.XYZPoint.DistanceTo(q)
        if dist <= max_in * IN:
            out.append((dist, w, crv))
    out.sort(key=lambda x: x[0])
    return out


def _wall_center_offset(doc, pt, d_world, start_in, fallback_in):
    """Distance (in) from pt along d_world to the centre line of the wall pt stands against."""
    probe = pt.Add(d_world.Multiply(start_in * IN))
    near = _walls_near(doc, probe, XYZ(-d_world.Y, d_world.X, 0.0), 24.0)
    for _dist, _w, crv in near:
        q = crv.Project(XYZ(pt.X, pt.Y, crv.GetEndPoint(0).Z)).XYZPoint
        s = XYZ(q.X - pt.X, q.Y - pt.Y, 0.0).DotProduct(d_world) / IN
        if s > 0.0:
            return s, True
    return fallback_in, False


def _sanitary_connector(inst):
    from Autodesk.Revit.DB.Plumbing import PipeSystemType
    try:
        cm = inst.MEPModel.ConnectorManager
    except Exception:
        return None
    if cm is None:
        return None
    for c in cm.Connectors:
        try:
            if c.PipeSystemType == PipeSystemType.Sanitary:
                return c
        except Exception:
            pass
    return None


def _size_up(d):
    for s in D.PIPE_SIZES:
        if s >= d - 0.05:
            return s
    return d


def row_infos(doc, infos, seed_ids):
    """Rooms of the row(s) containing the seed rooms: neighbours chained along each wet wall."""
    from adarestroom import edit as E
    byid = dict((B.eid_val(i.gid), i) for i in infos if i.ok)
    todo = [byid[s] for s in seed_ids if s in byid]
    seen = set()
    rows = []
    while todo:
        first = todo.pop(0)
        if B.eid_val(first.gid) in seen:
            continue
        row, stack = [], [first]
        while stack:
            inf = stack.pop()
            k = B.eid_val(inf.gid)
            if k in seen:
                continue
            seen.add(k)
            row.append(inf)
            stack.extend(E._neighbours(doc, inf, list(byid.values())))
        rows.append(row)
    return rows


def gather(doc, row, ceiling_h=96.0):
    """(RowFrame, fixtures, Options kwargs, notes) for one row of restroom Infos."""
    notes = []
    ref = min(row, key=lambda i: B.eid_val(i.gid))
    o, U, V = ref.frame
    rf = RowFrame(o, U, V, ref.level)
    # row extent and the wet wall
    a_lo, a_hi = None, None
    for inf in row:
        o2, U2, _V2 = inf.frame
        b = rf.apz(o2)[0]
        bu, _bv = inf.box()
        lo, hi = (b - bu, b) if U2.DotProduct(rf.A) < 0 else (b, b + bu)
        a_lo = lo if a_lo is None else min(a_lo, lo)
        a_hi = hi if a_hi is None else max(a_hi, hi)
    mid = rf.xyz(((a_lo + a_hi) / 2.0, 0.0, 0.0))
    s, found = _wall_center_offset(doc, mid, rf.P.Negate(), 0.5, B.DEFAULT_CHASE_IN / 2.0)
    p_main = -s
    if not found:
        notes.append(u'No wall behind the wet wall: the drain main and risers are set {0:g}" behind the '
                     u'finish (a {1:g}" chase).'.format(s, B.DEFAULT_CHASE_IN))
    fixtures = []
    count = {}
    for inf in row:
        t = inf.t or 0.0
        for mid_ in inf.member_ids:
            e = doc.GetElement(mid_)
            if not isinstance(e, FamilyInstance):
                continue
            _rid, role = B.parse_tag(e)
            if role not in FIXTURE_DEFAULTS:
                continue
            con = _sanitary_connector(e)
            if con is None:
                notes.append(u"{0} ({1}) has no sanitary connector: not drained.".format(_name(e.Symbol), role))
                continue
            dfu, drain0, vent0, rim = FIXTURE_DEFAULTS[role]
            drain = max(drain0, _size_up(con.Radius * 24.0))
            out = rf.apz(con.Origin)
            dz = con.CoordinateSystem.BasisZ
            da, dp, dzz = rf.dir(dz)
            if dzz < -0.7:
                kind = "fd" if role == "floor_drain" else "floor"
                stack = (out[0], p_main)
            else:
                kind = "wall"
                if dp < -0.7:
                    stack = (out[0], p_main)
                else:
                    dw = XYZ(dz.X, dz.Y, 0.0).Normalize()
                    s2, found2 = _wall_center_offset(doc, con.Origin, dw, t + 0.5, t + B.DEFAULT_CHASE_IN / 2.0)
                    st = rf.apz(con.Origin.Add(dw.Multiply(s2 * IN)))
                    stack = (st[0], st[1])
                    if not found2:
                        notes.append(u"{0}: no base wall behind it; its riser is set {1:g}\" into the wall.".format(
                            SHORT[role], s2))
            count[role] = count.get(role, 0) + 1
            key = "{0}{1}".format(SHORT[role].lower(), count[role])
            fixtures.append({
                "key": key, "room": B.eid_val(inf.gid), "kind": kind, "side": abs(stack[1] - p_main) > 3.0,
                "out": out, "stack": stack, "drain": drain, "vent": max(vent0, D.half_size(drain)),
                "dfu": dfu, "rim": rim, "wc": role == "wc", "connector": con, "elem": e.Id,
            })
    kw = {"p_main": p_main, "a_lo": a_lo, "a_hi": a_hi, "ceiling_h": ceiling_h}
    return rf, fixtures, kw, notes, ref


# ---------------------------------------------------------------------------
# Placing
# ---------------------------------------------------------------------------
def _connectors(elem):
    try:
        cm = elem.MEPModel.ConnectorManager
    except Exception:
        cm = getattr(elem, "ConnectorManager", None)
    return list(cm.Connectors) if cm is not None else []


def _near(elem, pt):
    best, bd = None, 1e9
    for c in _connectors(elem):
        d = c.Origin.DistanceTo(pt)
        if d < bd:
            best, bd = c, d
    return best


class Net(object):
    """Accumulates the network's elements, problems and the things it leaves open."""

    def __init__(self, doc, rf, ss, rid, notes):
        self.doc = doc
        self.rf = rf
        self.ss = ss
        self.rid = rid
        self.notes = notes
        self.ids = []
        self.failed = []
        self.failed_issues = []
        self.log = []
        self.boundaries = []

    def fail_at(self, pt, msg):
        """Record a failure message and, when pt is given, its 3D model-feet coordinate."""
        self.failed.append(msg)
        if pt is None:
            return
        if isinstance(pt, XYZ):
            p_tuple = (float(pt.X), float(pt.Y), float(pt.Z))
        else:
            p = self.rf.xyz(pt)
            p_tuple = (float(p.X), float(p.Y), float(p.Z))
        self.failed_issues.append({"pt": p_tuple, "message": msg})

    def keep(self, e, role, extra=None):
        B.tag(e, self.rid, role)
        if extra:
            try:
                p = e.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
                was = p.AsString() or ""
                p.Set(was + "|" + extra if was else extra)
            except Exception:
                pass
        self.ids.append(e.Id)
        self.log.append((B.eid_val(e.Id), role))
        return e

    def settle_systems(self):
        """Once the network is connected, give every pipe a system type. Revit keeps one connected network in
        system, and a system cannot hold a loop (riser - main - riser - header): pipes in one are left with an
        "undefined" system type. So the drains form one Sanitary tree and the vents one Vent tree; they meet at
        the top hub of every sanitary tee, where the vent pipe starts on the hub without being connected to it
        (the system boundary, see split_vent)."""
        from Autodesk.Revit.DB.Plumbing import Pipe
        self.doc.Regenerate()
        for o in _auto_fittings(self.doc, self.ids):
            self.keep(o, "dwv_reducer")
        for i in self.ids:
            e = self.doc.GetElement(i)
            if not isinstance(e, Pipe):
                continue
            vent = (B.parse_tag(e)[1] or "").startswith("dwv_vent")
            try:
                e.SetSystemType(self.ss["vent"] if vent else self.ss["san"])
            except Exception:
                pass

    def drop(self, elem):
        if elem is None:
            return
        try:
            self.ids = [i for i in self.ids if i != elem.Id]
            self.doc.Delete(elem.Id)
        except Exception:
            pass

    def split_vent(self, pipe, at):
        """Leave the vent pipe on the tee's top hub but not connected to it: the Sanitary / Vent boundary."""
        if pipe is None:
            return
        try:
            c = _near(pipe, self.rf.xyz(at))
            for r in list(c.AllRefs):
                if r.Owner is not None and r.Owner.Id != pipe.Id:
                    c.DisconnectFrom(r)
            self.boundaries.append(c.Origin)
        except Exception as ex:
            self.failed.append(u"vent / drain boundary at {0}: {1}".format(_fmt(at), ex))

    def transition(self, p1, p2, at, role):
        pt = self.rf.xyz(at)
        try:
            return self.keep(self.doc.Create.NewTransitionFitting(_near(p1, pt), _near(p2, pt)), role)
        except Exception as ex:
            self.fail_at(pt, u"{0} reducer at {1}: {2}".format(role, _fmt(at), ex))
            return None

    def vent_up(self, T, top, rs, vs):
        """Vent from a tee at T straight up to `top`: the riser's size for a short stub, then a reducer to the
        vent size. Returns (pipe at the tee, pipe arriving at the top)."""
        if vs >= rs - 1e-6:
            p = self.pipe("vent", T, top, vs, "dwv_vent")
            return p, p
        k = (T[0], T[1], T[2] + rs + 6.0)
        lo = self.pipe("vent", T, k, rs, "dwv_vent")
        hi = self.pipe("vent", k, top, vs, "dwv_vent")
        self.transition(lo, hi, k, "dwv_vent")
        return lo, hi

    def pitch(self, pipe, start, T):
        """Give a level trap arm its slope: keep its end on the tee, raise its far end to `start` (row point)."""
        try:
            pt = self.rf.xyz(T)
            c = _near(pipe, pt)
            far = [x for x in _connectors(pipe) if x.Id != c.Id][0]
            near_pt = c.Origin
            s = self.rf.xyz(start)
            if far.Origin.DistanceTo(s) < 1e-6:
                return
            pipe.Location.Curve = Line.CreateBound(s, near_pt)
            self.doc.Regenerate()
        except Exception as ex:
            self.failed.append(u"trap arm slope at {0}: {1}".format(_fmt(T), ex))

    def attach(self, pipe, at, fixture_conn, key):
        """Connect a pipe end to a fixture connector when they meet."""
        pt = self.rf.xyz(at)
        try:
            c = _near(pipe, pt)
            if not c.IsConnected and c.Origin.DistanceTo(fixture_conn.Origin) < 0.01:
                c.ConnectTo(fixture_conn)
        except Exception as ex:
            self.fail_at(pt, u"{0}: trap arm not connected to the fixture ({1})".format(key, ex))

    def _finish(self, p, key, dia, role, extra=None):
        try:
            p.SetSystemType(self.ss[key])
        except Exception:
            pass
        dp = p.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
        if dp is None:
            raise ValueError(u'{0}: pipe diameter is unavailable.'.format(role))
        if not dp.IsReadOnly:
            dp.Set(dia * IN)
        if abs(dp.AsDouble() / IN - dia) > 0.001:
            raise ValueError(u'{0}: Revit did not set the requested {1:g}" diameter.'.format(role, dia))
        return self.keep(p, role, extra)

    def pipe(self, key, a, b, dia, role, extra=None):
        """a, b: row points or Connectors. Returns the Pipe (None if too short / failed)."""
        from Autodesk.Revit.DB.Plumbing import Pipe
        from Autodesk.Revit.DB import Connector
        ptype = self.ss["ptypes"][key] if "ptypes" in self.ss else self.ss["ptype"]
        doc, tid, lid = self.doc, ptype.Id, self.rf.level.Id
        pa = a.Origin if isinstance(a, Connector) else (a if isinstance(a, XYZ) else self.rf.xyz(a))
        pb = b.Origin if isinstance(b, Connector) else (b if isinstance(b, XYZ) else self.rf.xyz(b))
        if pa.DistanceTo(pb) < 0.02:
            return None
        try:
            if isinstance(a, Connector) and isinstance(b, Connector):
                p = Pipe.Create(doc, tid, lid, a, b)
            elif isinstance(a, Connector):
                p = Pipe.Create(doc, tid, lid, a, pb)
            elif isinstance(b, Connector):
                p = Pipe.Create(doc, tid, lid, b, pa)
            else:
                p = Pipe.Create(doc, self.ss[key], tid, lid, pa, pb)
        except Exception as ex:
            if isinstance(a, Connector) or isinstance(b, Connector):
                # e.g. a connector inside a group that will not take a pipe: draw it loose
                self.failed.append(u"{0}: not connected ({1})".format(role, ex))
                p = Pipe.Create(doc, self.ss[key], tid, lid, pa, pb)
            else:
                raise
        return self._finish(p, key, dia, role, extra)

    def elbow(self, p1, p2, at, role):
        if p1 is None or p2 is None:
            return None
        pt = self.rf.xyz(at)
        try:
            f = self.doc.Create.NewElbowFitting(_near(p1, pt), _near(p2, pt))
            return self.keep(f, role)
        except Exception as ex:
            self.fail_at(pt, u"{0} bend at {1}: {2}".format(role, _fmt(at), ex))
            return None

    def elbow_at(self, p1, p2, pt, role):
        """A bend joining two pipes meeting at pt (model XYZ)."""
        if p1 is None or p2 is None:
            return None
        try:
            return self.keep(self.doc.Create.NewElbowFitting(_near(p1, pt), _near(p2, pt)), role)
        except Exception as ex:
            self.fail_at(pt, u"{0} bend at the tie-in route: {1}".format(role, ex))
            return None

    def transition(self, p1, p2, at, role):
        """A transition fitting joining two collinear pipes meeting at at."""
        pt = self.rf.xyz(at)
        if p1 is None or p2 is None:
            return None
        try:
            f = self.doc.Create.NewTransitionFitting(_near(p1, pt), _near(p2, pt))
            return self.keep(f, role)
        except Exception as ex:
            self.fail_at(pt, u"{0} transition at {1}: {2}".format(role, _fmt(at), ex))
            return None

    def tee(self, run1, run2, branch, at, role):
        pt = self.rf.xyz(at)
        if None in (run1, run2, branch):
            return None
        try:
            f = self.doc.Create.NewTeeFitting(_near(run1, pt), _near(run2, pt), _near(branch, pt))
            return self.keep(f, role)
        except Exception as ex:
            lens = []
            for p in (run1, run2, branch):
                try:
                    lens.append(u"{0:.1f}".format(p.Location.Curve.Length * 12.0))
                except Exception:
                    lens.append(u"?")
            self.fail_at(pt, u"{0} tee at {1}: {2} (pipes {3} in)".format(role, _fmt(at), ex, u" / ".join(lens)))
            return None

    def cross(self, run1, run2, b1, b2, at, role):
        pt = self.rf.xyz(at)
        if None in (run1, run2, b1, b2):
            return None
        try:
            f = self.doc.Create.NewCrossFitting(_near(run1, pt), _near(run2, pt), _near(b1, pt), _near(b2, pt))
            return self.keep(f, role)
        except Exception as ex:
            self.fail_at(pt, u"{0} cross at {1}: {2}".format(role, _fmt(at), ex))
            return None

    def cap(self, pipe, role):
        from Autodesk.Revit.DB.Plumbing import PlumbingUtils
        if pipe is None:
            return
        before = set(B.eid_val(i) for i in self.ids)
        try:
            PlumbingUtils.PlaceCapOnOpenEnds(self.doc, pipe.Id, self.ss["ptype"].Id)
        except Exception as ex:
            self.failed.append(u"{0} plug: {1}".format(role, ex))
            return
        for c in _connectors(pipe):
            if c.IsConnected:
                for r in c.AllRefs:
                    o = r.Owner
                    if o is not None and o.Id != pipe.Id and B.eid_val(o.Id) not in before \
                            and isinstance(o, FamilyInstance):
                        self.keep(o, role)

    def wye(self, sym, at, x, y, run_dia, branch_dia, role):
        """A wye of any family with its centre at `at`, flowing along x, its branch on the y side (row coords)."""
        doc = self.doc
        pt = self.rf.xyz(at)
        inst = doc.Create.NewFamilyInstance(pt, sym, StructuralType.NonStructural)
        _size_wye(inst, run_dia, branch_dia)
        doc.Regenerate()
        g = wye_geometry(inst)
        X, Y = self.rf.vec(x), self.rf.vec(y)
        if g is None or abs(g["ang"] - 45.0) > 2.0:
            raise ValueError(u"The selected wye is not a measurable 45-degree three-way fitting at this size.")
        Z = X.CrossProduct(Y)
        ex, ey, ez = g["ex"], g["ey"], g["ez"]          # the family's run, branch side and normal (its own axes)
        bx = X.Multiply(ex.X).Add(Y.Multiply(ey.X)).Add(Z.Multiply(ez.X))
        by = X.Multiply(ex.Y).Add(Y.Multiply(ey.Y)).Add(Z.Multiply(ez.Y))
        _orient(doc, inst, pt, bx.Normalize(), by.Normalize())
        c = inst.GetTransform().OfPoint(g["c"])
        if c.DistanceTo(pt) > 1e-6:
            ElementTransformUtils.MoveElement(doc, inst.Id, pt.Subtract(c))
            doc.Regenerate()
        return self.keep(inst, role)


def _size_wye(inst, run_dia, branch_dia):
    """Size a wye of any family: its size parameters, else its connectors. Diameters in inches."""
    done = False
    for nm, v in (("Nominal Radius", run_dia / 2.0), ("Nominal Diameter", run_dia), ("Branch Diameter", branch_dia),
                  ("Nominal Diameter 3", branch_dia), ("Nominal Radius 3", branch_dia / 2.0)):
        p = inst.LookupParameter(nm)
        if p is not None and not p.IsReadOnly:
            try:
                p.Set(v * IN)
                done = done or nm.startswith("Nominal")
            except Exception:
                pass
    if not done:
        for c in _connectors(inst):
            try:
                c.Radius = run_dia / 2.0 * IN
            except Exception:
                pass


def wye_geometry(inst):
    """A placed wye's run and branch in its own axes: dict(c centre, ex toward the outlet, ey toward the branch side,
    ez, l1 / l2 / l3 inches, ang of the branch to the flow, degrees), or None when it is not a 3-way wye."""
    cons = list(_connectors(inst))
    if len(cons) != 3:
        return None
    inv = inst.GetTransform().Inverse
    loc = [(inv.OfPoint(c.Origin), inv.OfVector(c.CoordinateSystem.BasisZ).Normalize()) for c in cons]
    run = None
    for i in range(3):
        for j in range(i + 1, 3):
            if loc[i][1].DotProduct(loc[j][1]) < -0.999:
                run = (i, j)
    if run is None:
        return None
    k = 3 - run[0] - run[1]
    bo, bd = loc[k]
    a, b = loc[run[0]], loc[run[1]]
    inlet, outlet = (a, b) if a[1].DotProduct(bd) > 0 else (b, a)   # the branch leans back toward the inlet
    ex = outlet[1]
    side = bd.Subtract(ex.Multiply(bd.DotProduct(ex)))
    if side.GetLength() < 1e-6:
        return None
    ey = side.Normalize()
    ez = ex.CrossProduct(ey)
    # centre: where the branch axis meets the run axis (in the plane ex, ey)
    o = inlet[0]
    t = bo.Subtract(o).DotProduct(ey) / (-bd.DotProduct(ey))    # bo + bd*t lies on the run line
    c = bo.Add(bd.Multiply(t))
    c = o.Add(ex.Multiply(c.Subtract(o).DotProduct(ex)))
    ang = math.degrees(math.acos(max(-1.0, min(1.0, -bd.DotProduct(ex)))))
    return {"c": c, "ex": ex, "ey": ey, "ez": ez, "ang": ang, "l1": inlet[0].DistanceTo(c) / IN,
            "l2": outlet[0].DistanceTo(c) / IN, "l3": bo.DistanceTo(c) / IN}


def measure_wye(doc, sym, sizes=WYE_SIZES):
    """{run size: (l1, l2, l3)} of a wye family, read from its connectors at each size (a placed and rolled-back
    instance). Inside a transaction. A family that is not a 45 deg 3-way wye gives {}."""
    from Autodesk.Revit.DB import SubTransaction
    out = {}
    st = SubTransaction(doc)
    st.Start()
    try:
        if not sym.IsActive:
            sym.Activate()
            doc.Regenerate()
        for nd in sizes:
            inst = doc.Create.NewFamilyInstance(XYZ(0, 0, 0), sym, StructuralType.NonStructural)
            _size_wye(inst, nd, nd)
            doc.Regenerate()
            g = wye_geometry(inst)
            got = max([c.Radius * 2.0 / IN for c in _connectors(inst)] or [0.0])
            if g is None or abs(g["ang"] - 45.0) > 2.0:
                return {}
            if abs(got - nd) < 0.05:                    # a size the family has
                out[nd] = (g["l1"], g["l2"], g["l3"])
            doc.Delete(inst.Id)
    finally:
        st.RollBack()
    return out


def _is_single_wye_name(name):
    low = (name or u"").lower()
    return "wye" in low and "double" not in low


def _load_wye_rfa(doc, path):
    """Load a wye .rfa into doc (starting a short transaction only if doc is not already modifiable)."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    if doc.IsModifiable:
        return bool(doc.LoadFamily(path))
    t = Transaction(doc, "Load DWV wye family")
    t.Start()
    try:
        ok = bool(doc.LoadFamily(path))
        if t.Commit() != TransactionStatus.Committed:
            return False
        return ok
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        return False


def wye_family(doc, app, resources_dir, notes, family_name=None, ptype=None):
    """Resolve explicit or automatically matched 45-degree DWV wye family."""
    from Autodesk.Revit.DB import FamilySymbol
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G

    if family_name:
        families = dict((B.eid_val(s.Family.Id), s.Family) for s in
                        FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(BuiltInCategory.OST_PipeFitting)
                        if s.FamilyName == family_name)
        if len(families) == 1:
            return list(families.values())[0], family_name
        if len(families) > 1:
            raise ValueError(u'The wye family name "{0}" is ambiguous in this project.'.format(family_name))
        raise ValueError(u'The selected wye "{0}" is no longer loaded; select a project family.'.format(family_name))

    if ptype is not None:
        for e in _rules(doc, ptype, G.Junctions):
            if isinstance(e, FamilySymbol) and e.Family is not None and _is_single_wye_name(e.FamilyName):
                return e.Family, e.FamilyName

    candidates = {}
    for s in FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(BuiltInCategory.OST_PipeFitting):
        if s.Family is not None and _is_single_wye_name(s.FamilyName):
            candidates[B.eid_val(s.Family.Id)] = (s.Family, s.FamilyName)
    if candidates:
        pname = _name(ptype).upper() if ptype is not None else u""

        def _score(item):
            _fam, fname = item
            fup = (fname or u"").upper()
            sc = 0
            for kw in ("PVC", "ABS", "CAST IRON", "DWV", "SCH 40", "COPPER"):
                if kw in pname and kw in fup:
                    sc += 10
            if fname == OOTB_WYE:
                sc += 5
            elif fname == u"ODI - Wye - DWV":
                sc += 1
            if "45" in fup:
                sc += 1
            return (sc, fname == OOTB_WYE, fname or u"")

        best_fam, best_name = max(candidates.values(), key=_score)
        return best_fam, best_name

    if resources_dir:
        for cand_name in (OOTB_WYE, u"ODI - Wye - DWV"):
            path = os.path.join(resources_dir, cand_name + u".rfa")
            if os.path.isfile(path) and _load_wye_rfa(doc, path):
                loaded = [
                    (s.Family, s.FamilyName)
                    for s in FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(BuiltInCategory.OST_PipeFitting)
                    if s.Family is not None and s.FamilyName == cand_name
                ]
                if loaded:
                    fam, fname = loaded[0]
                    if notes is not None:
                        notes.append(u'Loaded wye family "{0}" from resources.'.format(fname))
                    return fam, fname

    raise ValueError(u"No 45-degree DWV wye family is loaded in the project.")


def _fmt(q):
    return u"({0:.0f}, {1:.0f}, {2:.0f})".format(*q)


def wye_ends(net, inst, W, r, d, m, nd):
    """(inlet C1, outlet C2, branch C3) connectors of a placed wye."""
    rf = net.rf
    c1 = _near(inst, rf.xyz(D._add(W, D._mul(r, -D.wye_l1(m)))))
    c2 = _near(inst, rf.xyz(D._add(W, D._mul(r, D.wye_l2(m)))))
    c3 = _near(inst, rf.xyz(D._add(W, D._mul(d, D.wye_l3(m)))))
    return c1, c2, c3


def _tee_geometry(tee_inst):
    """Geometry of a placed 3-way tee fitting from its connectors, or None if not a 3-way tee."""
    conns = list(_connectors(tee_inst))
    if len(conns) != 3:
        return None
    ca = cb = cbr = None
    for i, j in ((0, 1), (0, 2), (1, 2)):
        zi = conns[i].CoordinateSystem.BasisZ
        zj = conns[j].CoordinateSystem.BasisZ
        if zi.DotProduct(zj) < -0.95:
            ca, cb = conns[i], conns[j]
            cbr = conns[3 - i - j]
            break
    if ca is None:
        return None
    run_vec = cb.Origin.Subtract(ca.Origin)
    if run_vec.GetLength() < 1e-6:
        return None
    run_u = run_vec.Normalize()
    p_int = ca.Origin.Add(run_u.Multiply(cbr.Origin.Subtract(ca.Origin).DotProduct(run_u)))
    da = p_int.DistanceTo(ca.Origin)
    db = p_int.DistanceTo(cb.Origin)
    va = ca.Origin.Subtract(p_int).Normalize() if da > 1e-6 else ca.CoordinateSystem.BasisZ
    vb = cb.Origin.Subtract(p_int).Normalize() if db > 1e-6 else cb.CoordinateSystem.BasisZ
    br_vec = cbr.Origin.Subtract(p_int)
    br_u = br_vec.Normalize() if br_vec.GetLength() > 1e-6 else cbr.CoordinateSystem.BasisZ
    return {"ca": ca, "cb": cb, "cbr": cbr, "p_int": p_int, "br_u": br_u,
            "va": va, "vb": vb, "da": da, "db": db}


def _calibrate_tee(drain_tees):
    """Calibrate sanitary tee sweep direction from placed vertical drain tees [(tee_inst, want_down_vec)]."""
    hand_cal = None
    for tee_inst, want_down_vec in drain_tees or ():
        geo = _tee_geometry(tee_inst)
        if geo is None or want_down_vec is None:
            continue
        dot_a = geo["va"].DotProduct(want_down_vec)
        dot_b = geo["vb"].DotProduct(want_down_vec)
        if max(dot_a, dot_b) < 0.5:
            continue
        if dot_a >= dot_b:
            d_sweep, d_inlet, v_sweep = geo["da"], geo["db"], geo["va"]
        else:
            d_sweep, d_inlet, v_sweep = geo["db"], geo["da"], geo["vb"]
        if abs(d_sweep - d_inlet) > 1e-4:
            return {"mode": "length", "sweep_longer": d_sweep > d_inlet}
        if hand_cal is None:
            h = getattr(tee_inst, "HandOrientation", None)
            f = getattr(tee_inst, "FacingOrientation", None)
            dh = v_sweep.DotProduct(h) if h is not None else 0.0
            df = v_sweep.DotProduct(f) if f is not None else 0.0
            if abs(dh) >= abs(df) and abs(dh) > 0.5:
                hand_cal = {"mode": "hand", "axis": "hand", "pos": dh > 0.0,
                            "hand_pos": dh > 0.0, "facing_pos": df > 0.0}
            elif abs(df) > 0.5:
                hand_cal = {"mode": "hand", "axis": "facing", "pos": df > 0.0,
                            "hand_pos": dh > 0.0, "facing_pos": df > 0.0}
    return hand_cal if hand_cal is not None else {"mode": "length", "sweep_longer": True}


def _tee_sweep_dir(tee_inst, geo, cal):
    """Return the unit run direction toward the sweep outlet of tee_inst, or None if indeterminate."""
    if geo is None or cal is None:
        return None
    mode = cal.get("mode")
    if mode == "length":
        if abs(geo["da"] - geo["db"]) > 1e-4:
            return geo["va"] if (geo["da"] > geo["db"]) == cal["sweep_longer"] else geo["vb"]
        return None
    if mode == "hand":
        axis = cal.get("axis")
        if axis == "facing":
            ref_vec = getattr(tee_inst, "FacingOrientation", None)
            want_pos = cal.get("pos", cal.get("facing_pos"))
        elif axis == "hand":
            ref_vec = getattr(tee_inst, "HandOrientation", None)
            want_pos = cal.get("pos", cal.get("hand_pos"))
        else:
            h = getattr(tee_inst, "HandOrientation", None)
            f = getattr(tee_inst, "FacingOrientation", None)
            dh = abs(geo["va"].DotProduct(h)) if h is not None else 0.0
            df = abs(geo["va"].DotProduct(f)) if f is not None else 0.0
            if dh >= df and dh > 0.5:
                ref_vec, want_pos = h, cal.get("hand_pos")
            elif df > 0.5:
                ref_vec, want_pos = f, cal.get("facing_pos")
            else:
                ref_vec, want_pos = None, None
        if ref_vec is None:
            return None
        da_dot = geo["va"].DotProduct(ref_vec)
        db_dot = geo["vb"].DotProduct(ref_vec)
        if abs(da_dot) < 0.5 and abs(db_dot) < 0.5:
            return None
        if want_pos:
            return geo["va"] if da_dot >= db_dot else geo["vb"]
        return geo["va"] if da_dot <= db_dot else geo["vb"]
    return None


def _orient_vent_tee(doc, f, run1, run2, branch, want_dir, cal, notes=None):
    """Flip a horizontal vent tee 180 deg around an axis orthogonal to the run if its sweep points opposite want_dir."""
    if f is None or want_dir is None:
        return
    if want_dir.GetLength() < 1e-6:
        return
    want_u = want_dir.Normalize()
    geo = _tee_geometry(f)
    if geo is None:
        return
    sweep = _tee_sweep_dir(f, geo, cal)
    if sweep is None or sweep.DotProduct(want_u) >= -0.5:
        return
    conns = (geo["ca"], geo["cb"], geo["cbr"])
    neighbors = []
    seen_n = set()
    for c in conns:
        for r in list(c.AllRefs):
            if c.IsConnectedTo(r):
                owner = getattr(r, "Owner", None)
                if owner is not None and getattr(owner, "Id", None) != f.Id:
                    oid = id(owner)
                    if oid not in seen_n:
                        seen_n.add(oid)
                        neighbors.append(owner)
                c.DisconnectFrom(r)
    for p in (run1, run2, branch):
        if p is not None and id(p) not in seen_n:
            seen_n.add(id(p))
            neighbors.append(p)
    run_u = geo["va"]
    axis_vec = geo["br_u"].Subtract(run_u.Multiply(geo["br_u"].DotProduct(run_u)))
    axis_u = axis_vec.Normalize() if axis_vec.GetLength() > 1e-6 else geo["br_u"]
    axis = Line.CreateBound(geo["p_int"], geo["p_int"].Add(axis_u))
    ElementTransformUtils.RotateElement(doc, f.Id, axis, math.pi)
    doc.Regenerate()
    conns = list(_connectors(f))
    used_neighbors = set()
    for c in conns:
        best_pc = None
        best_owner = None
        best_d = 0.5
        for owner in neighbors:
            if id(owner) in used_neighbors:
                continue
            pc = _near(owner, c.Origin)
            if pc is None or pc.IsConnected:
                continue
            d = pc.Origin.DistanceTo(c.Origin)
            if d < best_d and pc.CoordinateSystem.BasisZ.DotProduct(c.CoordinateSystem.BasisZ) < -0.9:
                best_pc, best_owner, best_d = pc, owner, d
        ok = False
        if best_pc is not None:
            if best_d <= 1e-4:
                try:
                    best_pc.ConnectTo(c)
                    ok = True
                except Exception:
                    ok = False
            elif getattr(getattr(best_owner, "Location", None), "Curve", None) is not None:
                join_fn = globals().get("_join")
                if callable(join_fn):
                    try:
                        ok = join_fn(doc, best_owner, best_pc.Origin, c)
                    except Exception:
                        ok = False
            else:
                try:
                    ElementTransformUtils.MoveElement(doc, best_owner.Id, c.Origin.Subtract(best_pc.Origin))
                    doc.Regenerate()
                    pc2 = _near(best_owner, c.Origin)
                    if pc2 is not None:
                        pc2.ConnectTo(c)
                        ok = True
                except Exception:
                    ok = False
            if not ok:
                try:
                    best_pc.ConnectTo(c)
                    ok = True
                except Exception:
                    ok = False
        if ok:
            used_neighbors.add(id(best_owner))
        elif notes is not None:
            notes.append(u"Vent tee reorientation: could not reconnect fitting connector.")


def reconnect(doc, fixtures):
    """Join the open pipe connectors of these fixtures to the open pipe ends in line with them (within 12 inches: the
    pipe is made longer or shorter). Inside a transaction. Returns (how many joined, [(fixture, system) left open])."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    doc.Regenerate()
    ends, left, n = [], [], 0
    for p in FilteredElementCollector(doc).OfClass(Pipe):
        ends += [(p, c) for c in _connectors(p) if not c.IsConnected]
    for e in fixtures:
        for c in _connectors(e):
            try:
                kind, o, z = c.PipeSystemType, c.Origin, c.CoordinateSystem.BasisZ
                if c.IsConnected:
                    continue
            except Exception:
                continue                                        # not a pipe connector
            best = None
            for p, x in ends:
                d = x.Origin.Subtract(o)
                if not p.IsValidObject or x.PipeSystemType != kind or d.GetLength() > 12.0 * IN or \
                        x.CoordinateSystem.BasisZ.DotProduct(z) > -0.99:
                    continue
                off = d.Subtract(z.Multiply(d.DotProduct(z))).GetLength()
                if off < 0.1 * IN and (best is None or d.GetLength() < best[0]):
                    best = (d.GetLength(), p, x.Origin)
            if best is not None and _join(doc, best[1], best[2], c):
                n += 1
                ends = [q for q in ends if q[0].Id != best[1].Id or q[1].Origin.DistanceTo(o) > 1e-3]
            else:
                left.append((e, str(kind)))
    return n, left


def _join(doc, pipe, end, con):
    """Bring the pipe's open end to the connector and connect them. False: Revit did not take it (the pipe is as it was)."""
    crv = pipe.Location.Curve
    a, b = crv.GetEndPoint(0), crv.GetEndPoint(1)
    at_b = b.DistanceTo(end) < a.DistanceTo(end)
    far = a if at_b else b
    moved = end.DistanceTo(con.Origin) > 1e-6
    if con.Origin.Subtract(far).DotProduct(end.Subtract(far)) <= 0.0 or con.Origin.DistanceTo(far) < 0.5 * IN:
        return False                                            # the fixture is past the pipe's other end
    try:
        if moved:
            pipe.Location.Curve = Line.CreateBound(a, con.Origin) if at_b else Line.CreateBound(con.Origin, b)
            doc.Regenerate()
        _near(pipe, con.Origin).ConnectTo(con)
        return True
    except Exception:
        if moved:
            pipe.Location.Curve = crv
        return False


def fixtures_of(doc, info):
    """The plumbing fixtures of a restroom."""
    els = [doc.GetElement(i) for i in info.member_ids]
    return [e for e in els if isinstance(e, FamilyInstance) and B.parse_tag(e)[1] in FIXTURE_DEFAULTS]


def options_of(doc, info, infos):
    """build() options for the drains a restroom has now: as it was placed, the outlet on the side it is on. None when
    it has none."""
    row = row_infos(doc, infos, [B.eid_val(info.gid)])[0]
    rids = set(i.rid for i in row)
    outlet = [e for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_PipeCurves)
              .WhereElementIsNotElementType() if B.parse_tag(e)[1] == "dwv_outlet" and B.parse_tag(e)[0] in rids]
    if not outlet:
        return None
    st = info.settings or {}

    def num(k, default):
        try:
            return float(st.get(k) or default)          # IronPython: float(None) is a SystemError
        except ValueError:
            return default
    cw = dict((o.Key, o) for o in C.CEILING_HEIGHTS)
    rf, _fx, kw, _n, _ref = gather(doc, row)
    a = rf.apz(outlet[0].Location.Curve.Evaluate(0.5, True))[0]
    return {"outlet": "hi" if a > (kw["a_lo"] + kw["a_hi"]) / 2.0 else "lo", "invert": num("tbInvert", 0.0) or None,
            "slope": dict((o.Key, o.slope) for o in C.DWV_SLOPES).get(st.get("dwv_slope"), 0.25),
            "vent_run_ft": num("tbVentRun", 25.0), "pipe_type": st.get("dwv_pipe_type") or None,
            "wye_family": st.get("dwv_wye_family") or None,
            "cw_pipe_type": st.get("cw_pipe_type") or None, "hw_pipe_type": st.get("hw_pipe_type") or None,
            "ceiling_h": cw[st["ceiling_h"]].inches if st.get("ceiling_h") in cw else 96.0,
            "flow": st.get("flow_world"), "flow_lead": st.get("flow_lead") or []}           # the way the waste water was set to go, if it was


def _auto_fittings(doc, ids):
    """Fittings without a tag that join only these elements: the reducers Revit adds itself at a tee or elbow."""
    mine, out = set(B.eid_val(i) for i in ids), {}
    for i in ids:
        e = doc.GetElement(i)
        for c in (_connectors(e) if e is not None else ()):
            for r in c.AllRefs:
                o = r.Owner
                if isinstance(o, FamilyInstance) and B.eid_val(o.Id) not in mine and B.parse_tag(o)[0] is None                         and B.eid_val(o.Category.Id) == int(BuiltInCategory.OST_PipeFitting):
                    out[B.eid_val(o.Id)] = o
    return [o for o in out.values() if all(
        isinstance(r.Owner, MEPSystem) or r.Owner.Id == o.Id or B.eid_val(r.Owner.Id) in mine
        for c in _connectors(o) for r in c.AllRefs)]


def remove_network(doc, rids, keep=()):
    """Delete the DWV elements tagged with one of rids, but not those in keep (ids). Returns the count."""
    from System.Collections.Generic import List
    rids = set(r for r in rids if r)
    ids = []
    from Autodesk.Revit.DB import ElementMulticategoryFilter
    cats = List[BuiltInCategory]([BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting])
    for e in FilteredElementCollector(doc).WherePasses(ElementMulticategoryFilter(cats)).WhereElementIsNotElementType():
        rid, role = B.parse_tag(e)
        if role and role.startswith("dwv_") and rid in rids and B.eid_val(e.Id) not in keep:
            ids.append(e.Id)
    if ids:
        ids += [o.Id for o in _auto_fittings(doc, ids)]         # networks of earlier versions: not tagged
        doc.Delete(List[ElementId](ids))
    return len(ids)


def _main_dia_ok(ss, d, notes, what):
    if ss.get("sizes") and round(d, 3) not in ss["sizes"]:
        notes.append(u'{0} {1:g}" is not a size of the pipe type\'s segment; Revit rounds it.'.format(what, d))


def _tie_invert(res, rf, tie, kw):
    """Invert (in below floor) that lets the main's outlet end reach the stored tie-in at the slope, or None when
    the plan reaches it already."""
    if tie is None or "out_end" not in res:
        return None
    t = rf.apz(XYZ(*tie["pt"]))
    e = res["out_end"]
    run = abs(t[0] - e[0]) + abs(t[1] - e[1])
    need_z = t[2] + kw.get("slope", 0.25) / 12.0 * (run + STRAIGHT)
    if e[2] >= need_z - 0.05:
        return None
    return res["invert"] - (need_z - e[2])


def build_row(doc, row, wye_sym, opt, rid=None, ties=None):
    """Plan and build one row's network. Inside a transaction. Returns dict(res, ids, notes, failed, log).
    ties: {'san' / 'vent': tie-in dict} - the outlet and the vent riser end there (tiein)."""
    ties = ties or {}
    notes = []
    rf, fixtures, kw, gnotes, ref = gather(doc, row, opt.get("ceiling_h", 96.0))
    notes += gnotes
    kw.update(dict((k, opt[k]) for k in ("outlet", "invert", "slope", "vent_run_ft", "cover", "wye")
                   if opt.get(k) is not None))
    ex = None
    if opt.get("flow") is not None:                 # the way the waste water goes: the row end, and the turn after it
        ex = RMT.row_exit(opt["flow"], (rf.A.X, rf.A.Y), (rf.P.X, rf.P.Y), opt.get("flow_lead") or (),
                          kw.get("outlet") or "hi")
        kw["outlet"] = ex.side
        if ex.note():
            notes.append(ex.note())
    res = D.plan(fixtures, D.Options(**kw))
    inv = _tie_invert(res, rf, ties.get("san"), kw)
    if inv is not None and inv >= res.get("invert_needed", 0.0) - 1e-6:
        kw["invert"] = inv                          # the main stays high enough to reach the tie-in
        res = D.plan(fixtures, D.Options(**kw))
        notes.append(u'Drain main set to reach the tie-in: invert {0:g}" below floor at the outlet.'.format(
            round(inv, 2)))
    errors = D.build_errors(res)
    if errors:
        raise ValueError(u"DWV network not built: " + u"; ".join(errors))
    missing = D.missing_wye_sizes(res, opt.get("wye"))
    if missing:
        raise ValueError(u'DWV network not built: the loaded wye could not be measured at {0} inches.'
                         .format(u", ".join(u"{0:g}".format(size) for size in missing)))
    out = {"res": res, "ids": [], "notes": notes, "failed": [], "clashes": [], "issues": [], "rf": rf, "log": []}
    need_cross = any(it["shared"] for it in res["fixtures"])
    ss = setup_system(doc, dict(opt, need_cross=need_cross), notes, res["checks"])
    if ss is None:
        out["failed"].append(u"DWV pipe or system type setup failed: " + u"; ".join(notes))
        return out
    net = Net(doc, rf, ss, rid or ref.rid, notes)
    m, r = res["main"], res["r"]
    _main_dia_ok(ss, m, notes, "Drain main")
    if wye_sym is not None and not wye_sym.IsActive:
        wye_sym.Activate()
        doc.Regenerate()
    co_h = opt.get("co_height", 0.0)
    risers = {}                                     # id(item) -> (riser pipe ending at T, its size)

    # --- main: wyes in flow order, segments between them ----------------------------------------
    placed = []
    for w in res["main_wyes"]:
        y = res["side"] if w["kind"] == "line" else res["yv"]
        inst = net.wye(wye_sym, w["W"], r, y, m, w["nd"], "dwv_wye")
        placed.append((w, inst) + wye_ends(net, inst, w["W"], r, w["d"], m, w["nd"]))
    co = net.wye(wye_sym, res["co_W"], r, res["yv"], m, m, "dwv_wye_co")
    co_c = wye_ends(net, co, res["co_W"], r, res["co_d"], m, m)
    up = net.pipe("san", placed[0][2] if placed else co_c[0], res["up_end"], m, "dwv_main")
    for k in range(1, len(placed)):
        net.pipe("san", placed[k - 1][3], placed[k][2], m, "dwv_main")
    if placed:
        net.pipe("san", placed[-1][3], co_c[0], m, "dwv_main")
    sewer = u'Connect to building sewer: {0:g}" at invert {1:g}" below floor'.format(m, res["invert"])
    if ties.get("san"):                             # to the tie-in: straight on, then along the room to it
        o1 = net.pipe("san", co_c[1], res["out_end"], m, "dwv_outlet", sewer)
        if o1 is not None:
            from adarestroom import tiein as TI
            TI.to_tie(net, _near(o1, rf.xyz(res["out_end"])), ties["san"], "san", m, "dwv_outlet",
                      kw.get("slope", 0.25))
    elif ex is None or not ex.turn:
        net.pipe("san", co_c[1], res["out_end"], m, "dwv_outlet", sewer)
    else:                                           # straight on past the cleanout, one bend, then toward the sewer
        bend, leg = out_leg(res["out_end"], ex, kw.get("slope", 0.25))
        res["out_leg"] = leg
        o1 = net.pipe("san", co_c[1], bend, m, "dwv_outlet")
        o2 = net.pipe("san", bend, leg, m, "dwv_outlet", sewer)
        net.elbow(o1, o2, bend, "dwv_outlet")
    # upper-end cleanout: bend up to the floor, plug
    rz = net.pipe("san", res["up_end"], (res["up_end"][0], res["up_end"][1], co_h), m, "dwv_cleanout")
    net.elbow(up, rz, res["up_end"], "dwv_cleanout")
    net.cap(rz, "dwv_cleanout")
    # cleanout near the building sewer: wye branch, 1/8 bend up, plug
    cb = net.pipe("san", co_c[2], res["co_B"], m, "dwv_cleanout")
    cz = net.pipe("san", res["co_B"], (res["co_B"][0], res["co_B"][1], co_h), m, "dwv_cleanout")
    net.elbow(cb, cz, res["co_B"], "dwv_cleanout")
    net.cap(cz, "dwv_cleanout")

    # --- risers over the main; lines in side walls ------------------------------------------------
    for w, inst, c1, c2, c3 in placed:
        if w["kind"] == "riser":
            it = w["ref"]
            nd = it["nd"]
            br = net.pipe("san", c3, w["B"], nd, "dwv_branch")
            rp = net.pipe("san", w["B"], it["T"], nd, "dwv_riser")
            net.elbow(br, rp, w["B"], "dwv_riser")
            risers[id(it)] = (rp, nd)
            continue
        ln = w["ref"]
        mL = ln["m"]
        br = net.pipe("san", c3, ln["B0"], mL, "dwv_line")
        cur = ln["B0"]
        first = True
        for it in ln["members"]:
            nd = it["nd"]
            if it["join"] == "line":
                lw = net.wye(wye_sym, it["LW"], ln["rL"], ln["yvL"], mL, nd, "dwv_wye")
                lc1, lc2, lc3 = wye_ends(net, lw, it["LW"], ln["rL"], it["d"], mL, nd)
                seg = net.pipe("san", cur, lc2, mL, "dwv_line")
                b2 = net.pipe("san", lc3, it["B"], nd, "dwv_branch")
                rp = net.pipe("san", it["B"], it["T"], nd, "dwv_riser")
                net.elbow(b2, rp, it["B"], "dwv_riser")
                risers[id(it)] = (rp, nd)
                nxt = lc1
            else:
                seg = net.pipe("san", cur, it["R"], mL, "dwv_line")
                rs = max(nd, mL)                 # the riser keeps the line's size up to its tee
                rp = net.pipe("san", it["R"], it["T"], rs, "dwv_riser")
                net.elbow(seg, rp, it["R"], "dwv_riser")
                risers[id(it)] = (rp, rs)
                nxt = None
            if first:
                net.elbow(br, seg, ln["B0"], "dwv_line")
                first = False
            cur = nxt

    # --- tees at the fixtures: level arm first (the tee takes 90 deg only), then pitched -----------
    tops = {}                                       # id(item) -> pipe leaving the tee upward
    drain_tees = []                                 # [(tee_inst, want_down_vec)] for sweep calibration
    for it in res["fixtures"]:
        rp, rs = risers.get(id(it), (None, it["nd"]))
        T = it["T"]
        top = it["Q"] if it["side"] else it["H"]
        jog = it.get("jog")
        lo, hi = net.vent_up(T, jog[0] if jog else top, rs, it["vent"])
        if jog:                                     # 45 deg out along the vent line to where its tee fits
            j = net.pipe("vent", jog[0], jog[1], it["vent"], "dwv_vent")
            net.elbow(hi, j, jog[0], "dwv_vent")
            hi2 = net.pipe("vent", jog[1], top, it["vent"], "dwv_vent")
            net.elbow(j, hi2, jog[1], "dwv_vent")
            hi = hi2
        tops[id(it)] = hi
        levels = []
        for arm in it["arms"]:
            st = arm["K"] if arm["K"] is not None else arm["fx"]["out"]
            if arm["hl"] < D.tee_reach(rs) + 0.75:
                # Revit cannot keep a pipe shorter than the tee hub leaves: leave this fixture unconnected
                net.failed.append(u'{0}: trap arm {1:.1f}" is shorter than the tee hub - not modelled, fixture '
                                  u'left open'.format(arm["fx"]["key"], arm["hl"]))
                levels.append(None)
                continue
            levels.append(net.pipe("san", (st[0], st[1], T[2]), T, arm["fx"]["drain"], "dwv_arm"))
        if len([x for x in levels if x is not None]) == 2 and not ss["has_cross"]:
            k = 1
            net.failed.append(u"{0}: second trap arm not modelled (no cross in the pipe type)".format(
                it["arms"][k]["fx"]["key"]))
            net.drop(levels[k])
            levels[k] = None
        live = [x for x in levels if x is not None]
        if len(live) == 2:
            net.cross(rp, lo, live[0], live[1], T, "dwv_tee")
        elif live:
            f = net.tee(rp, lo, live[0], T, "dwv_tee")
            if f is not None:
                drain_tees.append((f, XYZ(0.0, 0.0, -1.0)))
        else:
            net.boundaries.append(net.rf.xyz(T))      # riser and vent meet open: no fixture to take
        for arm, ap in zip(it["arms"], levels):
            fx = arm["fx"]
            if ap is None:
                continue
            if arm["K"] is not None:
                net.pitch(ap, arm["K"], T)
                drop = net.pipe("san", fx["connector"], arm["K"], fx["drain"], "dwv_arm")
                net.elbow(drop, ap, arm["K"], "dwv_arm")
            else:
                net.pitch(ap, fx["out"], T)
                net.attach(ap, fx["out"], fx["connector"], fx["key"])
        net.split_vent(lo, T)

    # --- vent lines of the side walls, header, riser ---------------------------------------------
    cal = _calibrate_tee(drain_tees)
    for ln in res["lines"]:
        mem = ln["members"]
        vs = ln["vent"]
        prev, cur = None, ln["H"]
        segs = []
        for it in mem:
            seg = net.pipe("vent", cur, it["Q"], vs, "dwv_vent")
            segs.append(seg)
            cur = it["Q"]
        ln["_into_header"] = segs[0] if segs else None
        for k, it in enumerate(mem):
            if k < len(mem) - 1:
                f = net.tee(segs[k], segs[k + 1], tops[id(it)], it["Q"], "dwv_vent")
                cur_prev = ln["H"] if k == 0 else mem[k - 1]["Q"]
                _orient_vent_tee(doc, f, segs[k], segs[k + 1], tops[id(it)],
                                 rf.xyz(cur_prev).Subtract(rf.xyz(it["Q"])).Normalize(), cal, notes)
            else:
                net.elbow(segs[k], tops[id(it)], it["Q"], "dwv_vent")
    vh = res["vent_header"]
    vr = res["vent_riser"]
    hdr = sorted(res["headers"], key=lambda h: -abs(vr[0] - h["H"][0]))     # farthest from the riser first
    prev_pipe = None
    for k, h in enumerate(hdr):
        H = h["H"]
        into = tops[id(h["ref"])] if h["kind"] == "riser" else h["ref"].get("_into_header")
        nxt = hdr[k + 1]["H"] if k + 1 < len(hdr) else vr
        seg = net.pipe("vent", H, nxt, vh, "dwv_vent_header")
        if prev_pipe is None:
            net.elbow(into, seg, H, "dwv_vent")
        else:
            f = net.tee(seg, prev_pipe, into, H, "dwv_vent")
            _orient_vent_tee(doc, f, seg, prev_pipe, into,
                             rf.xyz(nxt).Subtract(rf.xyz(H)).Normalize(), cal, notes)
        prev_pipe = seg
    rise_top_z = vr[2] + 24.0
    if ties.get("vent"):
        t_apz = rf.apz(XYZ(*ties["vent"]["pt"]))
        if t_apz[2] > vr[2] + 2.0 and t_apz[2] < rise_top_z:
            rise_top_z = t_apz[2]
    vrise = net.pipe("vent", vr, (vr[0], vr[1], rise_top_z), vh, "dwv_vent_riser",
                     u'Vent {0:g}" to the building vent / VTR'.format(vh))
    net.elbow(prev_pipe, vrise, vr, "dwv_vent_riser")
    if ties.get("vent") and vrise is not None:
        from adarestroom import tiein as TI
        TI.to_tie(net, _near(vrise, rf.xyz((vr[0], vr[1], rise_top_z))), ties["vent"], "vent", vh,
                  "dwv_vent_riser")

    net.settle_systems()
    clashes = []
    clash_details = []
    if not net.failed and net.ids:
        from adarestroom import mepclash as MC
        clash_details = MC.check_detailed(doc, net.ids)
        clashes = [c["message"] for c in clash_details]
        if clashes:
            net.failed += clashes
    issues = list(net.failed_issues) + clash_details
    out.update({"ids": net.ids, "failed": net.failed, "log": net.log,
                "boundaries": net.boundaries, "clashes": clashes, "issues": issues})
    if net.failed:
        res["checks"].append(D.Check(False, "Model", u"{0} connection(s) not made: {1}".format(
            len(net.failed), u"; ".join(net.failed[:4])), "warn"))
    return out


def _infos(doc, level=None):
    from Autodesk.Revit.DB import Level
    from adarestroom import edit as E
    if level is None:
        levels = sorted(FilteredElementCollector(doc).OfClass(Level), key=lambda l: l.Elevation)
        level = levels[0] if levels else None
    return E.all_infos(doc, level)


def row_rids(doc, info, level=None):
    """rids of every room in the rows holding a room built alike with info: an update may give rooms new rids, so the
    network tagged with the old ones is found and replaced."""
    try:
        infos = _infos(doc, level)
        seeds = [B.eid_val(i.gid) for i in infos if i.design == info.design]
        return set(i.rid for row in row_infos(doc, infos, seeds) for i in row if i.rid)
    except Exception:
        return set()


def report(r):
    """Summary lines for one row's build result."""
    res = r["res"]
    lines = [u"  " + x for x in D.summary(res)]
    bad = [c for c in res["checks"] if not c.ok]
    if bad:
        lines += [u"  {0} {1}: {2}".format(u"FAIL" if c.severity == "fail" else u"check", c.ref, c.text) for c in bad]
    else:
        lines.append(u"  All {0} DWV checks pass.".format(len(res["checks"])))
    lines.append(u"  {0} pipes / fittings placed (ODI Item Key dwv_*){1}.".format(
        len(r["ids"]), u"; {0} removed first, up to the tie-ins".format(r["purged"]) if r.get("purged") else u""))
    if r.get("markers"):
        lines.append(u"  {0} 3D issue marker(s) placed (ODI Item Key mep_issue).".format(len(r["markers"])))
    if r.get("clean_lines"):
        lines.append(u"  Clean result:")
        lines += [u"  " + x for x in r["clean_lines"]]
    lines += [u"  - " + n for n in r["notes"]]
    return lines


STRAIGHT = 12.0                                     # inches straight on past the main's end, to the bend
LEG = 36.0                                          # inches of drain after the bend toward the sewer


def out_leg(end, ex, slope):
    """(bend, leg end): STRAIGHT inches on from the main's end, then LEG inches turned ex.turn, falling at `slope`."""
    along = 1.0 if ex.side == "hi" else -1.0
    bend = (end[0] + along * STRAIGHT, end[1], end[2] - slope * STRAIGHT / 12.0)
    t = math.radians(abs(ex.turn))
    da, dp = along * math.cos(t), math.copysign(math.sin(t), ex.turn)
    return bend, (bend[0] + da * LEG, bend[1] + dp * LEG, bend[2] - slope * LEG / 12.0)


def build_networks(doc, app, restroom_ids, opt, resources_dir=None, extra_rids=None,
                   want_dwv=True, want_water=True):
    """Build the selected plumbing networks independently, recording any unhandled error per system."""
    result = {"dwv": [], "wye": None, "water": [], "errors": []}
    if not want_dwv and not want_water:
        return result
    if want_dwv:
        try:
            result["dwv"], result["wye"] = build(doc, app, restroom_ids, opt, resources_dir,
                                                  extra_rids=extra_rids)
        except Exception as ex:
            result["errors"].append(u"DWV: {0}".format(ex))
    if want_water:
        try:
            from adarestroom import supply as SUP
            result["water"] = SUP.build(doc, restroom_ids, dict(opt, extra_rids=extra_rids, app=app))
        except Exception as ex:
            result["errors"].append(u"Water: {0}".format(ex))
    return result


def build(doc, app, restroom_ids, opt, resources_dir=None, extra_rids=None):
    """Own transaction. Builds (or rebuilds) the network of every row containing one of the restrooms (edit.Info.gid).
    opt: outlet ('hi' / 'lo'), invert (in or None), slope, vent_run_ft, pipe_type (name), ceiling_h."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    from adarestroom import mepclash as MC
    from adarestroom import tiein as TI
    type_notes = []
    ptype = pick_pipe_type(doc, opt.get("pipe_type"))
    fam, how = wye_family(doc, app, resources_dir, type_notes, opt.get("wye_family"), ptype=ptype)
    sym = doc.GetElement(list(fam.GetFamilySymbolIds())[0])
    infos = _infos(doc)
    rows = row_infos(doc, infos, [B.eid_val(g) for g in restroom_ids])
    if not rows:
        raise ValueError(u"DWV network not built: no restroom row was found.")
    results, pairs = [], []
    geo = None
    t = Transaction(doc, "ODI DWV network")
    t.Start()
    try:
        for row in rows:
            R = TI.Row(doc, row, extra_rids or ())
            pnotes = list(type_notes)
            MC.clear_issue_markers(doc, R.rids)
            ties, n_del, kept = TI.purge(doc, R, ("san", "vent"), pnotes)
            remove_network(doc, list(R.rids))                  # anything tagged the purge did not reach
            if geo is None:
                geo = measure_wye(doc, sym)
            r = build_row(doc, row, sym, dict(opt, wye=geo), ties=dict((k, v) for k, v in ties.items() if v))
            if not r["ids"]:
                raise ValueError(u"DWV network failed: no DWV elements were created.")
            if r.get("issues"):
                r["markers"] = MC.place_issue_markers(doc, r.get("issues") or [], rid=R.ref.rid)
            else:
                r["markers"] = []
            fin = TI.finish(doc, R, ("san", "vent"), pnotes)
            r["notes"] = pnotes + r["notes"]
            r.update(purged=n_del, kept=kept, clean=fin["clean"], clean_lines=fin["lines"], names=fin["names"])
            results.append(r)
            pairs.append((R, r))
        if t.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"DWV network transaction did not commit.")
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        raise
    TI.name_after(doc, pairs, ("san", "vent"))
    return results, how
