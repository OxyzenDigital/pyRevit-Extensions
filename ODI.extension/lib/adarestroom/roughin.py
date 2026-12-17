# -*- coding: utf-8 -*-
"""The basic MEP rough-in of a row of restrooms in Revit: drains, cold and hot water, ducts and conduit stub-ups.

  points   the connection points are read from the fixtures as they stand now (roughread)
  plan     roughmath.solve: one main per system, one branch per point, nothing in the way of anything
  build    the same for Place and Update: what the tool drew is taken out up to each system's cut-off point, planned
           again, drawn with the project's own pipe, duct and conduit types (their elbows and tees, no family of
           ours) and joined to what goes on past the cut-offs
  verify   read back from the model: every fixture joined, one network per system, no two pieces touching

The cut-off points are kept on the row's first room (tiein.Row.store). What lies past them is never touched, nor are vents
(vents.py)."""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    Line,
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    Connector,
    Domain,
    ElementId,
    ElementIntersectsElementFilter,
    FamilyInstance,
    FilteredElementCollector,
    Outline,
    SubTransaction,
    Transaction,
    TransactionGroup,
    TransactionStatus,
    XYZ,
)
from Autodesk.Revit.DB.Electrical import Conduit
from Autodesk.Revit.DB.Mechanical import Duct

from adarestroom import builder as B
from adarestroom import dwv as DWV
from adarestroom import elec as EL
from adarestroom import hvac as HV
from adarestroom import roughmath as R
from adarestroom import roughread as RR
from adarestroom import supply as SUP
from adarestroom import tiein as TI
from adarestroom import track as TR
from adarestroom import vents as V

IN = B.IN
PIPES, DUCTS = RR.PIPES, RR.DUCTS
ROLE = {"san": "dwv_", "cw": "sup_cw_", "hw": "sup_hw_", "exh": "hvac_exhaust_", "sup": "hvac_supply_",
        "el": "elec_conduit"}
ALL = R.SYSTEMS + ("el",)


# ---------------------------------------------------------------------------
# Taking out what was drawn, up to the cut-offs
# ---------------------------------------------------------------------------
def _tagged(doc, rids, start):
    return [e for e in FilteredElementCollector(doc).WherePasses(RR.multi()).WhereElementIsNotElementType()
            if B.parse_tag(e)[0] in rids and (B.parse_tag(e)[1] or "").startswith(start)]


def _refs(c):
    try:
        return [r.Owner for r in c.AllRefs if r.Owner is not None]
    except Exception:
        return []


def _cat(e):
    try:
        return B.eid_val(e.Category.Id)
    except Exception:
        return None


def _duct_cut(doc, els):
    """Where the drawn ducts of one system end now: the end that is open or joined to a duct of yours. It follows the
    duct when you made it longer or shorter."""
    mine = set(B.eid_val(e.Id) for e in els) | set(B.eid_val(o.Id) for o in _auto(doc, [e.Id for e in els]))
    ends = (int(BuiltInCategory.OST_DuctTerminal), int(BuiltInCategory.OST_MechanicalEquipment))
    systems = (int(BuiltInCategory.OST_DuctSystem), int(BuiltInCategory.OST_PipingSystem))
    best = None
    for e in els:
        for c in DWV._connectors(e):
            try:
                if c.Domain != Domain.DomainHvac:
                    continue
                o, z = c.Origin, c.CoordinateSystem.BasisZ
            except Exception:
                continue
            others = [x for x in _refs(c) if x.Id != e.Id and _cat(x) not in systems]
            if any(B.eid_val(x.Id) in mine or _cat(x) in ends for x in others):
                continue
            rank = (1 if others else 0, 1 if "main" in (B.parse_tag(e)[1] or "") else 0)
            if best is None or rank > best[0]:
                best = (rank, {"pt": (o.X, o.Y, o.Z), "out": (z.X, z.Y, z.Z), "dia": round(c.Radius * 24.0, 3)})
    return best[1] if best else None


def _auto(doc, ids):
    """Untagged pipe / duct fittings Revit put in itself between these elements."""
    fit = (int(BuiltInCategory.OST_PipeFitting), int(BuiltInCategory.OST_DuctFitting))
    systems = (int(BuiltInCategory.OST_DuctSystem), int(BuiltInCategory.OST_PipingSystem))
    mine, found = set(B.eid_val(i) for i in ids), {}
    for i in ids:
        e = doc.GetElement(i)
        for c in (DWV._connectors(e) if e is not None else ()):
            for o in _refs(c):
                if isinstance(o, FamilyInstance) and B.eid_val(o.Id) not in mine and _cat(o) in fit and \
                        B.parse_tag(o)[0] is None:
                    found[B.eid_val(o.Id)] = o
    ok = mine | set(found)
    return [o for o in found.values() if all(B.eid_val(x.Id) in ok or _cat(x) in systems
                                             for c in DWV._connectors(o) for x in _refs(c))]


def take_out(doc, row, systems, notes):
    """Inside a transaction. Delete what the tool drew of these systems, up to the cut-offs. row: tiein.Row. Returns
    ({system: tie dict}, how many pieces went)."""
    ties, n = {}, 0
    stored = row.stored()
    pipes = tuple(s for s in systems if s in PIPES)
    if pipes:
        keep = V.kept(doc, row.rids)                     # vents stay, whoever drew them
        if "san" in pipes:
            V.store(row, V.ends(doc, row.rids, _own(doc, row, "san")))
            k = V.cleanouts_in_main(doc, row.rids)
            if k:
                notes.append(u"{0} cleanout(s) an earlier version drew sat in the drain main and went out with it; the "
                             u"rough-in draws none.".format(k))
        got, k, _kept = TI.purge(doc, row, pipes, notes, keep)
        n += k
        if "san" in pipes:
            n += DWV.remove_network(doc, list(row.rids), keep)
        old = [e.Id for k in pipes for e in _tagged(doc, row.rids, k + "_")]
        if old:                                          # the loose stubs rooms were once placed with (san_wc)
            doc.Delete(List[ElementId](old))
            n += len(old)
        if "cw" in pipes:
            n += SUP.remove_stubs(doc, list(row.rids))
        ties.update(dict((s, got.get(s)) for s in pipes))
    for s in systems:
        if s in DUCTS:
            els = _tagged(doc, row.rids, "hvac_" + DUCTS[s])
            ties[s] = _duct_cut(doc, els) or stored.get(s)
            ids = [e.Id for e in els]
            if ids:
                ids += [o.Id for o in _auto(doc, ids)]
                doc.Delete(List[ElementId](ids))
                n += len(ids)
    if "el" in systems:
        n += EL.remove_conduit(doc, row.rids)
    doc.Regenerate()
    for s in systems:
        st = stored.get(s) or {}
        if st.get("end") and _put_back(doc, s, st):
            ties[s] = dict((k, st[k]) for k in ("pt", "out", "dia") if k in st)
    return ties, n


def _put_back(doc, s, st):
    """The fitting at the cut-off took a little off your pipe: give it back, so it never gets shorter however often
    this is updated. True when your pipe ends at the cut-off again."""
    pt, end = XYZ(*st["pt"]), XYZ(*st["end"])
    con = goes_on(doc, end, _domain(s))
    if con is None:
        return False
    crv = getattr(con.Owner.Location, "Curve", None)
    if crv is None or end.DistanceTo(pt) < 0.001:
        return end.DistanceTo(pt) < 0.02
    a, b = crv.GetEndPoint(0), crv.GetEndPoint(1)
    con.Owner.Location.Curve = Line.CreateBound(pt, b) if a.DistanceTo(end) < b.DistanceTo(end) else \
        Line.CreateBound(a, pt)
    doc.Regenerate()
    return True


# ---------------------------------------------------------------------------
# Drawing
# ---------------------------------------------------------------------------
class Net(DWV.Net):
    """dwv.Net that also draws ducts and conduits, and knows which way every piece was laid."""

    def __init__(self, *args):
        DWV.Net.__init__(self, *args)
        self.vents = []                                  # [[element id, connector id]]: ends of vents that stay
        self.laid = {}                                   # element id -> (end, end) as planned, feet

    def pipe(self, key, a, b, dia, role, extra=None):
        e = self._pipe(key, a, b, dia, role, extra)
        if e is not None:
            self.laid[e.Id] = tuple(x.Origin if isinstance(x, Connector) else self.rf.xyz(x) for x in (a, b))
        return e

    def tight(self):
        """The pieces whose fittings left nothing of them, or turned them round: they stand too close together."""
        self.doc.Regenerate()
        out = []
        for i, (a, b) in self.laid.items():
            e = self.doc.GetElement(i)
            crv = getattr(e.Location, "Curve", None) if e is not None else None
            if crv is None:
                out.append(u"a piece is gone")
                continue
            d = b.Subtract(a).Normalize()
            run = crv.GetEndPoint(1).Subtract(crv.GetEndPoint(0))      # a curve keeps the way it was drawn
            if run.GetLength() < 0.004 or run.DotProduct(d) <= 0.0:
                o = tuple(round(x, 1) for x in self.rf.apz(a)), tuple(round(x, 1) for x in self.rf.apz(b))
                out.append(u"{0} {1} to {2}".format(B.parse_tag(e)[1], o[0], o[1]))
        return out

    def _pipe(self, key, a, b, dia, role, extra=None):
        if R.KIND[key] == "pipe":
            return DWV.Net.pipe(self, key, a, b, dia, role, extra)
        con = a if isinstance(a, Connector) else None
        pa = con.Origin if con is not None else self.rf.xyz(a)
        pb = self.rf.xyz(b)
        if pa.DistanceTo(pb) < 0.02:
            return None
        if key == "el":
            e = Conduit.Create(self.doc, self.ss["conduit"].Id, pa, pb, self.rf.level.Id)
            p = e.get_Parameter(BuiltInParameter.RBS_CONDUIT_DIAMETER_PARAM)
        else:
            e = Duct.Create(self.doc, self.ss[key], self.ss["duct"].Id, self.rf.level.Id, pa, pb)
            p = e.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
        if p is not None and not p.IsReadOnly:
            p.Set(dia * IN)
        self.keep(e, role, extra)
        if con is not None:
            try:
                self.doc.Regenerate()
                DWV._near(e, pa).ConnectTo(con)
            except Exception as ex:
                self.fail_at(pa, u"{0}: not joined to its connector ({1})".format(role, ex))
        return e


def _fresh(doc, cons, at):
    """The fixtures' connectors read again (at: {key: (element id, connector id)}): a trial taken back leaves the old
    ones dead."""
    for k, (i, n) in at.items():
        cons[k] = next(c for c in DWV._connectors(doc.GetElement(i)) if c.Id == n)


def _free(cons, key, sys):
    c = cons.get((key, sys))
    return c if c is not None and not c.IsConnected else None


def _chain(net, sys, pts, dia, role, con):
    """The straight pieces of a polyline, the first one from the fixture's connector."""
    return [net.pipe(sys, con if con is not None and i == 0 else pts[i], pts[i + 1], dia, role)
            for i in range(len(pts) - 1)]


def _draw_main(net, s, role):
    """The main in straight pieces between its joints: {a: [piece before, piece after]}, and the leg to the cut-off."""
    drain = s.sys == "san"
    pm, cut = s.main[0][1], s.end if s.end is not None else s.cut.at[0]

    def z(a):
        for p, q in zip(s.main, s.main[1:]):
            if p[0] - 0.01 <= a <= q[0] + 0.01:
                return p[2] + (q[2] - p[2]) * (a - p[0]) / max(q[0] - p[0], 1e-9)
        return s.main[-1][2]
    xs = [s.main[0][0], s.main[-1][0]] + [b.joint for b in s.branches] + ([cut] if s.leg else [])
    xs = sorted(set(round(x, 4) for x in xs))
    segs = {}
    for u, v in zip(xs, xs[1:]):
        end = not s.leg and min(abs(u - cut), abs(v - cut)) < 0.01
        p = net.pipe(s.sys, (u, pm, z(u)), (v, pm, z(v)), s.dia, role + ("outlet" if drain and end else "main"))
        segs.setdefault(u, [None, None])[1] = p
        segs.setdefault(v, [None, None])[0] = p
    leg = net.pipe(s.sys, s.leg[0], s.leg[1], s.dia, role + ("outlet" if drain else "main")) if s.leg else None
    return segs, leg, cut


def _meet(net, segs, a, branch, at, role):
    """Joint of a branch on the main: a tee, or a bend where the main ends."""
    before, after = segs.get(round(a, 4), [None, None])
    if before is not None and after is not None:
        net.tee(before, after, branch, at, role)
    else:
        net.elbow(before or after, branch, at, role)


def _vent_tee(net, s, riser, arm, at, role):
    """Where a kept vent stands right over a drain's bend: a tee of the pipe type instead of the bend, when its top
    comes out exactly at the vent's end. The vent itself is not touched. True when done."""
    c = V.over(net.doc, net.rf, net.vents, at) if s.sys == "san" and riser is not None and arm is not None else None
    if c is None:
        return False
    top, rad, ids, failed, issues = c.Origin, c.Radius, list(net.ids), list(net.failed), list(net.failed_issues)
    with SubTransaction(net.doc) as trial:
        trial.Start()
        good = False
        try:
            tmp = DWV.Net.pipe(net, "san", at, (at[0], at[1], at[2] + 24.0), rad * 24.0, role)
            net.doc.Regenerate()
            f = net.tee(riser, tmp, arm, at, role)
            net.drop(tmp)
            net.doc.Regenerate()
            good = f is not None and any(not x.IsConnected and x.Origin.DistanceTo(top) < V.TOL and
                                         abs(x.Radius - rad) < 1e-4 for x in TI._pipe_conns(f))
        except Exception:
            good = False
        if good:
            trial.Commit()
        else:
            trial.RollBack()
            net.ids, net.failed, net.failed_issues = ids, failed, issues
    return good


def draw_system(net, s, cons, primers=()):
    """Draw one planned System. primers: [(Branch, riser Branch, tee point)], the floor drains' cold water."""
    role = ROLE[s.sys]
    if s.sys == "el":
        for b in s.branches:
            net.pipe("el", b.pts[0], b.pts[1], b.point.dia, role)
        return
    if not s.main:
        return
    segs, leg, cut = _draw_main(net, s, role)
    last = []
    for b in s.branches:                                 # the piece that meets the main, level: a tee takes 90 deg only
        K, T = b.pts[-2], b.pts[-1]
        con = _free(cons, b.point.key, s.sys) if len(b.pts) == 2 else None
        flat = s.slope and abs(K[0] - T[0]) + abs(K[1] - T[1]) > 0.1
        p = net.pipe(s.sys, con or ((K[0], K[1], T[2]) if flat else K), T, b.point.dia, role + "branch")
        last.append((b, p, K, T, flat))
    net.doc.Regenerate()
    for b, p, K, T, flat in last:
        _meet(net, segs, b.joint, p, T, role + "branch")
        if flat and p is not None:
            net.pitch(p, K, T)                           # then its fall
    if leg is not None:
        _meet(net, segs, cut, leg, s.leg[0], role + "main")
    net.doc.Regenerate()
    tees = dict((id(r), (pr, at)) for pr, r, at in primers)
    for b, p, _K, _T, _flat in last:
        ups = _chain(net, s.sys, b.pts[:-1], b.point.dia, role + "branch", _free(cons, b.point.key, s.sys)) + [p]
        net.doc.Regenerate()
        pr, tee = tees.get(id(b), (None, None))
        for i in range(len(ups) - 1):
            at = b.pts[i + 1]
            if pr is None or R.dist(at, tee) > 0.01:
                if not _vent_tee(net, s, ups[i + 1], ups[i], at, role + "branch"):
                    net.elbow(ups[i], ups[i + 1], at, role + "branch")
                continue
            low = _chain(net, "cw", pr.pts, pr.point.dia, role + "primer", _free(cons, pr.point.key, "cw"))
            net.doc.Regenerate()
            net.tee(low[-1], ups[i + 1], ups[i], at, role + "branch")
            for j in range(len(low) - 1):
                net.elbow(low[j], low[j + 1], pr.pts[j + 1], role + "primer")


# ---------------------------------------------------------------------------
# The cut-offs
# ---------------------------------------------------------------------------
def _domain(s):
    return Domain.DomainPiping if s in PIPES else Domain.DomainHvac


def _open_at(elems, pt, domain, joined=False):
    for e in elems:
        for c in DWV._connectors(e) if e is not None else ():
            try:
                if c.Domain == domain and (joined or not c.IsConnected) and c.Origin.DistanceTo(pt) < 0.02:
                    return c
            except Exception:
                pass
    return None


def goes_on(doc, pt, domain, but=(), joined=False):
    """The open connector at pt of what goes on past a cut-off (elements `but`, ids, left out). joined: one that is
    joined already counts too."""
    r = 0.15
    box = Outline(XYZ(pt.X - r, pt.Y - r, pt.Z - r), XYZ(pt.X + r, pt.Y + r, pt.Z + r))
    but = set(B.eid_val(i) if isinstance(i, ElementId) else i for i in but)
    return _open_at([e for e in FilteredElementCollector(doc).WherePasses(RR.multi())
                     .WherePasses(BoundingBoxIntersectsFilter(box)).WhereElementIsNotElementType()
                     if B.eid_val(e.Id) not in but], pt, domain, joined)


def _cuts(doc, rf, ties, own):
    """{system: roughmath.Cut}. fixed: something of yours goes on there (own: ids of the row's pieces)."""
    out = {}
    for s, t in ties.items():
        if t and t.get("pt"):                            # none: it ends at the end of the row
            pt = XYZ(*t["pt"])
            end = XYZ(*t["end"]) if t.get("end") else pt
            on = goes_on(doc, end, _domain(s), own, True) is not None
            out[s] = R.Cut(rf.apz(pt), rf.dir(XYZ(*t["out"])), t.get("dia"), on)
            out[s].end = end
    return out


def _solve(points, env, sizes, cuts, near):
    """roughmath.solve. A cut-off that nothing goes on from gives way when it is in the way."""
    pl = R.solve(points, env, sizes, cuts, near)
    loose = [s for s, c in cuts.items() if not c.fixed and s in pl.systems and
             (pl.systems[s].missed or pl.systems[s].leg)]
    if loose:
        pl = R.solve(points, env, sizes, dict((s, c) for s, c in cuts.items() if s not in loose), near)
    return pl


def _join(doc, mine, other):
    """Straight on and the same size: joined end to end, so your piece keeps its length however often this is updated
    (a coupling would take a little off it each time). Else with a fitting."""
    try:
        if mine.CoordinateSystem.BasisZ.DotProduct(other.CoordinateSystem.BasisZ) < -0.999 and \
                abs(mine.Radius - other.Radius) < 1e-4:
            mine.ConnectTo(other)
            return None
    except Exception:
        pass
    return TI.join(doc, mine, other)


def _join_cuts(net, pl, systems):
    """Join each system's end to what goes on at its cut-off: {system: True when joined}."""
    out = {}
    for k in systems:
        s = pl.systems.get(k)
        if s is None or s.cut is None or not s.main:
            continue
        pt = s.cut.end = net.rf.xyz(s.cut.at)
        mine = _open_at([net.doc.GetElement(i) for i in net.ids], pt, _domain(k))
        other = goes_on(net.doc, pt, _domain(k), net.ids)
        out[k] = False
        if mine is not None and other is not None:
            yours = other.Owner
            why = _join(net.doc, mine, other)
            net.doc.Regenerate()
            con = DWV._near(yours, pt)
            s.cut.end = con.Origin
            ids = set(net.ids)
            for o in _refs(con) if not why else ():                   # the bend or coupling there: the tool's, not yours
                if isinstance(o, FamilyInstance) and o.Id not in ids and not B.parse_tag(o)[0]:
                    if any(x.Id in ids for c in DWV._connectors(o) for x in _refs(c)):
                        net.keep(o, _auto_role(o))
            out[k] = why is None
            if why:
                net.fail_at(pt, u"{0}: {1}".format(R.LABEL[k], why))
    return out


def _store_cuts(row, rf, pl, systems):
    """Keep where each of these systems was cut off."""
    out = {}
    for k in systems:
        s = pl.systems.get(k)
        if s is not None and s.cut is not None and s.main:
            p, o = rf.xyz(s.cut.at), rf.vec(s.cut.out)
            out[k] = {"pt": (p.X, p.Y, p.Z), "out": (o.X, o.Y, o.Z), "dia": s.dia}
            end = getattr(s.cut, "end", None)
            if end is not None and end.DistanceTo(p) > 0.001:
                out[k]["end"] = (end.X, end.Y, end.Z)
    row.store(out)


def set_cut(doc, row, s, con=None):
    """Inside a transaction. Choose where system s ends: con, the open end of a pipe or duct of yours to run to, or
    None: back to the end of the row. The next build carries it out. row: tiein.Row."""
    m = row.marker()
    if m is None:
        raise ValueError(u"The restroom's marker could not be read.")
    rec = dict(TR.record(m) or {})
    ties = dict(rec.get("tieins") or {})
    want = {"row_end": True}
    if con is not None:
        p, z = con.Origin, con.CoordinateSystem.BasisZ
        want = {"pt": [round(v, 6) for v in (p.X, p.Y, p.Z)], "out": [round(-v, 6) for v in (z.X, z.Y, z.Z)],
                "dia": round(con.Radius * 24.0, 3)}
    ties[s] = dict(ties.get(s) or {}, want=want)
    rec["tieins"] = ties
    TR.set_record(m, rec)


def open_end(e, s, pt):
    """The open round end nearest pt of the pipe or duct `e`, for system s to run to. ValueError says why not."""
    cons = [c for c in DWV._connectors(e) if c.Domain == _domain(s)]
    if not cons:
        raise ValueError(u"Pick a {0}.".format(u"duct" if s in DUCTS else u"pipe"))
    cons = sorted([c for c in cons if not c.IsConnected], key=lambda c: c.Origin.DistanceTo(pt))
    if not cons:
        raise ValueError(u"That piece has no open end.")
    try:
        cons[0].Radius
    except Exception:
        raise ValueError(u"That end is not round.")
    other = TI.conn_sys(cons[0]) if s in PIPES else None
    if other not in (None, s):
        raise ValueError(u"That pipe is {0}.".format(R.LABEL.get(other, other).lower()))
    return cons[0]


# ---------------------------------------------------------------------------
# The last word, read back from the model
# ---------------------------------------------------------------------------
def _what(e):
    role = B.parse_tag(e)[1] or ""
    for k in ALL:
        if role.startswith(ROLE[k]):
            return u"{0} {1}".format(R.LABEL[k].lower(), B.eid_val(e.Id))
    return u"{0} {1}".format(e.Category.Name.lower() if e.Category else u"piece", B.eid_val(e.Id))


def touching(doc, ids):
    """Pairs of pieces that run into each other by Revit's own geometry, other than those joined together or meeting
    in one fitting: [(id, id, text)]. Looks at every pipe, duct and conduit in the model, not just these."""
    near = {}
    for i in ids:
        e = doc.GetElement(i)
        if e is not None:
            near[B.eid_val(i)] = set([B.eid_val(i)] + [B.eid_val(o.Id) for c in DWV._connectors(e) for o in _refs(c)
                                                       if isinstance(o, FamilyInstance) or
                                                       getattr(o.Location, "Curve", None) is not None])
    seen, out = set(), []
    tops = [(B.eid_val(i), c) for i in ids if doc.GetElement(i) is not None and _what(doc.GetElement(i)).startswith(
        R.LABEL["san"].lower()) for c in TI._pipe_conns(doc.GetElement(i)) if not c.IsConnected]

    def stands_on(me, o):                                 # a vent on the top of a drain's tee: where the two meet
        return any(i == me and c.Origin.DistanceTo(q.Origin) < V.TOL for i, c in tops for q in TI._pipe_conns(o))
    for me in near:
        e = doc.GetElement(ElementId(me))
        bb = e.get_BoundingBox(None)
        if bb is None:
            continue
        for o in FilteredElementCollector(doc).WherePasses(RR.multi()).WhereElementIsNotElementType() \
                .WherePasses(BoundingBoxIntersectsFilter(Outline(bb.Min, bb.Max))) \
                .WherePasses(ElementIntersectsElementFilter(e)):
            k = B.eid_val(o.Id)
            pair = (min(me, k), max(me, k))
            if k in near[me] or pair in seen or (k in near and near[me] & near[k]):
                continue
            seen.add(pair)
            if stands_on(me, o):
                continue
            out.append((me, k, u"{0} and {1}{2}".format(_what(e), _what(o), u"" if k in near else
                                                       u" (not the restroom's)")))
    return out


def checks(r):
    """rules.Check lines of a result: what is not drawn, not joined or touching; then what is there."""
    from adarestroom import pipegraph as G
    from adarestroom import rules as RU
    out, pl = [], r["plan"]

    def add(ok, txt, sev="warn"):
        out.append(RU.Check(ok, u"Rough-in", txt, sev))
    out += r.get("vents") or []
    for x in r.get("left") or ():
        add(False, u"Left as it stood: " + x, "fail")
    if r.get("left"):
        return out
    for p, why in pl.missed:
        add(False, u"{0}, {1}: not drawn, {2}".format(R.LABEL[p.sys], p.key.upper(), why), "fail")
    for f in r["failed"]:
        add(False, f, "fail")
    for _i, _j, txt in r["touching"]:
        add(False, txt + u" run into each other", "fail")
    for s in r["pipes"]:
        c = r["clean"].get(s)
        if c is not None and not G.is_clean(c):
            add(False, G.summary(c, R.LABEL[s]))
    if not r["touching"] and r["ids"]:
        add(True, u"No two pieces run into each other ({0} checked)".format(len(r["ids"])))
    for s in ALL:
        sy = pl.systems.get(s)
        if sy is None or not sy.branches:
            continue
        same = u"" if s in r["taken"] else u"; nothing changed, left as it is"
        if s == "el":
            add(True, u"{0}: {1}, to 6\" above the ceiling{2}".format(R.LABEL[s], len(sy.branches), same))
            continue
        add(True, u"{0} {1}: {2} connection(s), {3}{4}".format(
            R.LABEL[s], B.C.fmt_pipe(sy.dia), len(sy.branches) + len(_primers(pl, s)),
            u"joined to what goes on at its cut-off" if r["joined"].get(s) else u"open at its cut-off", same))
    return out


def report(r):
    lines = [u"  {0} {1}".format(u"OK  " if c.ok else u"Fix:", c.text) for c in r["checks"]]
    lines.append(u"  {0} pieces drawn{1}.".format(len(r["ids"]), u", {0} taken out first".format(r["purged"])
                                                  if r["purged"] else u""))
    return lines + [u"  - " + n for n in r["notes"]]


# ---------------------------------------------------------------------------
# Build: Place and Update alike
# ---------------------------------------------------------------------------
def _auto_role(o):
    if _cat(o) == int(BuiltInCategory.OST_DuctFitting):
        kinds = [B.parse_tag(x)[1] or "" for c in DWV._connectors(o) for x in _refs(c)]
        return "hvac_supply_fitting" if any(k.startswith("hvac_supply") for k in kinds) else "hvac_exhaust_fitting"
    try:
        drain = any(str(c.PipeSystemType) == "Sanitary" for c in TI._pipe_conns(o))
    except Exception:
        drain = False
    return "dwv_reducer" if drain else "sup_reducer"


SPREADS = (1.0, 1.25, 1.6, 2.0)


def _primers(pl, s):
    return pl.primers if s == "cw" else []


def _drop(pl, s, why):
    """Leave a system out of the plan, with the reason at each of its points."""
    sy = pl.systems[s]
    pts = [b.point for b in sy.branches] + [b.point for b, _r, _t in _primers(pl, s)]
    sy.branches, sy.main, sy.leg = [], [], []
    if s == "cw":
        pl.primers = []
    pl.missed += [(p, why) for p in pts]


def _draw(doc, rf, ss, rid, notes, cons, pl, systems, last, vents=()):
    """Draw these systems of a plan, each as a trial of its own. Returns (Net, [what did not fit]). last: there is no
    wider plan to try, so a system that does not fit is left out instead."""
    net, bad = Net(doc, rf, ss, rid, notes), []
    net.vents = vents
    at = dict((k, (c.Owner.Id, c.Id)) for k, c in cons.items())
    for s in ALL:
        if s not in systems or s not in pl.systems:
            continue
        ids, failed, issues, laid = list(net.ids), list(net.failed), list(net.failed_issues), dict(net.laid)
        with SubTransaction(doc) as trial:
            trial.Start()
            try:
                draw_system(net, pl.systems[s], cons, _primers(pl, s))
                why = net.tight() + net.failed[len(failed):]
            except Exception as ex:
                why = [u"{0}".format(ex)]
            if why:
                trial.RollBack()
            else:
                trial.Commit()
        if why:
            _fresh(doc, cons, at)
            net.ids, net.failed, net.failed_issues, net.laid = ids, failed, issues, laid
            bad += why
            if last:
                notes.append(u"{0}: {1}".format(R.LABEL[s], u"; ".join(why[:3])))
                _drop(pl, s, u"the fittings of this pipe or duct type do not fit here")
    return net, bad


def _plan_sig(pl, s, rf, ss):
    """What a system would be drawn as, in the model's own coordinates (feet): alike (_same) means the same pipes."""
    sy = pl.systems.get(s)
    if sy is None:
        return []
    t = ss["ptypes"].get(s) or (ss.get("duct") if s in DUCTS else ss.get("conduit"))

    def line(pts):
        return [[round(v, 4) for v in (q.X, q.Y, q.Z)] for q in (rf.xyz(x) for x in pts)]
    out = [DWV._name(t) if t is not None else u"", sy.dia, line(sy.main), line(sy.leg)]
    for bs in (sy.branches, [b for b, _r, _t in _primers(pl, s)]):
        out.append([[b.point.key, b.point.dia, line(b.pts)] for b in sorted(bs, key=lambda b: b.point.key)])
    return out


def _same(a, b, tol=0.01):
    if isinstance(a, (list, tuple)) and isinstance(b, (list, tuple)):
        return len(a) == len(b) and all(_same(x, y, tol) for x, y in zip(a, b))
    try:
        return abs(a - b) <= tol
    except TypeError:
        return a == b


def _own(doc, row, s):
    start = {"san": ("dwv_", "san_"), "cw": ("sup_cw", "cw_"), "hw": ("sup_hw", "hw_"), "el": ("elec_",)}
    keep = V.kept(doc, row.rids) if s == "san" else {}                     # its vents are not the drain's
    return [e for x in (start.get(s) or (ROLE[s],)) for e in _tagged(doc, row.rids, x) if B.eid_val(e.Id) not in keep]


def _drawn_sig(els):
    """What stands in the model of a system: changes when anyone moved, resized or took out a piece."""
    out = []
    for e in sorted(els, key=lambda x: B.eid_val(x.Id)):
        crv = getattr(e.Location, "Curve", None)
        v = []
        if crv is not None:
            a, b = crv.GetEndPoint(0), crv.GetEndPoint(1)
            v = [round(x, 3) for x in (a.X, a.Y, a.Z, b.X, b.Y, b.Z, RR.outside(e) / 12.0)]
        out.append([int(B.eid_val(e.Id))] + v)
    return out


def _joined_all(points, cons, s):
    return all((p.key, p.sys) not in cons or cons[(p.key, p.sys)].IsConnected for p in points if p.sys == s)


def build_row(doc, infos, opt, extra_rids=()):
    """_build_row, unless it would leave fewer fixtures connected than are now: then the row stays as it stands and
    "left" in the result says why."""
    with SubTransaction(doc) as whole:
        whole.Start()
        res = _build_row(doc, infos, opt, extra_rids)
        pl, worse = res["plan"], []
        for s, n in sorted(res["stood"].items()):
            sy = pl.systems.get(s)
            now = len(sy.branches) + len(_primers(pl, s)) if sy is not None else 0
            if s in res["taken"] and now < n:
                why = sorted(set(u"{0}: {1}".format(q.key.upper(), w) for q, w in pl.missed if q.sys == s))
                worse.append(u"{0} would connect {1} of the {2} it connects now ({3})".format(
                    R.LABEL[s], now, n, u"; ".join(why[:4]) or u"see the notes"))
        if worse:
            whole.RollBack()
            res.update(left=worse, ids=[], terminal_ids=[], pipes=(), failed=[], issues=[], joined={})
        else:
            whole.Commit()
            res["left"] = []
    return res


def _build_row(doc, infos, opt, extra_rids=()):
    """Inside a transaction. Plan one row of restroom Infos, draw again the systems that changed and join them at their
    cut-offs; the others are not touched (opt["all"]: every one is drawn again). Returns a result dict."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    notes = []
    row = TI.Row(doc, infos, extra_rids or ())
    asked = tuple(s for s in ALL if s in (opt.get("systems") or ALL))
    was = row.stored()
    memo = dict((TR.record(row.marker()) or {}).get("rough") or {})
    rf, ref, env, points, cons = RR.read_points(doc, infos, dict(opt, systems=asked), notes)
    ss, sizes = RR.setup_types(doc, points, opt, notes)
    points = [p for p in points if p.sys in sizes]
    mine = dict((s, _own(doc, row, s)) for s in ALL)
    own = set(B.eid_val(e.Id) for els in mine.values() for e in els)
    own |= set(B.eid_val(o.Id) for o in _auto(doc, [ElementId(i) for i in own]))
    keep = V.kept(doc, row.rids)
    meet = V.stored(row)
    meet += [x for x in V.ends(doc, row.rids, mine["san"]) if x not in meet]
    over = V.line_up(doc, rf, meet, points)
    stood = {}                                            # fixtures that are joined to something of the row's now
    for q in points:
        c = cons.get((q.key, q.sys))
        if c is not None and mine[q.sys] and c.IsConnected:
            stood[q.sys] = stood.get(q.sys, 0) + 1
    want = dict((s, t["want"]) for s, t in was.items() if t.get("want"))     # cut-offs you chose since the last build
    ties, gone, taken = dict((s, want[s] if s in want else was.get(s)) for s in asked), 0, set()
    want.update(_other_end(doc, rf, env["side"], memo.get("side"), opt, ties, want, own, notes))
    ties.update((s, want[s]) for s in asked if s in want)
    tries, spread = [], memo.get("spread") or 1.0
    steps = [f for f in SPREADS if f >= spread - 1e-6] or [SPREADS[-1]]

    def plan():
        cuts = _cuts(doc, rf, dict((s, t) for s, t in ties.items() if s in sizes), own)
        near = V.foot_off(doc, RR.around(doc, rf, env, dict((k, c.end) for k, c in cuts.items()), own),
                          list(keep) + [x[0] for x in meet], over)
        near += V.in_the_way(rf, keep)
        for s in ALL:                                     # drawn by the tool, but not asked for now: in the way too
            if s not in asked:
                near += RR.pieces(rf, mine[s], "yours")
        return _solve(points, env, sizes, cuts, near)

    def changed(pl):
        return set(s for s in asked if s in taken or opt.get("all")
                   or not _same((memo.get("sig") or {}).get(s), _plan_sig(pl, s, rf, ss))
                   or not _same((memo.get("drawn") or {}).get(s), _drawn_sig(mine[s]))
                   or not _joined_all(points, cons, s))
    try:
        R.SPREAD[0] = steps[0]
        pl = plan()
        todo = changed(pl)
        while todo - taken:
            more, n = take_out(doc, row, tuple(s for s in asked if s in todo - taken), notes)
            gone += n
            taken |= todo
            moved = [s for s, t in more.items() if t and s not in want and not _same_tie(t, ties.get(s))]
            ties.update(dict((s, t) for s, t in more.items() if t and s not in want))
            if moved:                                     # a cut-off you moved: plan to where it is now
                pl = plan()
                todo |= changed(pl) - taken
        net, bad = Net(doc, rf, ss, ref.rid, notes), []
        if taken:
            for k, f in enumerate(steps):
                if k:
                    R.SPREAD[0] = f
                    pl = plan()
                    left = tuple(s for s in asked if s not in taken)
                    if left:                              # everything stands wider now: the others come along
                        _t, n = take_out(doc, row, left, notes)
                        gone, taken = gone + n, set(asked)
                last, spread = k == len(steps) - 1, f
                with SubTransaction(doc) as trial:
                    trial.Start()
                    net, bad = _draw(doc, rf, ss, ref.rid, notes, cons, pl, taken, last, meet)
                    if bad and not last:
                        at = dict((k, (c.Owner.Id, c.Id)) for k, c in cons.items())
                        trial.RollBack()
                        _fresh(doc, cons, at)
                    else:
                        trial.Commit()
                if not bad or last:
                    break
                tries.append(bad)
    finally:
        R.SPREAD[0] = 1.0
    joined = _join_cuts(net, pl, taken)
    doc.Regenerate()
    for o in _auto(doc, net.ids):
        net.keep(o, _auto_role(o))
    for i in net.ids:
        e = doc.GetElement(i)
        k = TI.role_sys(B.parse_tag(e)[1]) if isinstance(e, Pipe) else None
        if k in ss:
            try:
                e.SetSystemType(ss[k])
            except Exception:
                pass
    pipes = tuple(s for s in PIPES if s in taken and s in pl.systems and pl.systems[s].main)
    fin = TI.finish(doc, row, pipes, notes) if pipes else {"clean": {}, "lines": []}
    _store_cuts(row, rf, pl, taken)
    for s in asked:
        if s not in taken and s in pl.systems and pl.systems[s].cut is not None and pl.systems[s].main:
            joined[s] = pl.systems[s].cut.fixed
    return {"ids": net.ids, "failed": net.failed, "issues": net.failed_issues, "notes": notes, "purged": gone,
            "plan": pl, "rf": rf, "row": row, "infos": infos, "joined": joined, "tries": tries, "pipes": pipes,
            "clean": fin["clean"], "clean_lines": fin["lines"], "rid": ref.rid, "taken": taken, "asked": asked, "stood": stood,
            "spread": spread, "side": env["side"], "sig": dict((s, _plan_sig(pl, s, rf, ss)) for s in asked),
            "terminal_ids": [B.eid_val(c.Owner.Id) for k, c in cons.items() if k[1] in DUCTS and k[1] in taken]}


def _other_end(doc, rf, side, was, opt, ties, want, own, notes):
    """{system: "back to the row's end"} for the cut-offs left at one end of the row when the waste water was turned to
    the other since the last build (was: the end then; None: a row from before that was kept, where a direction that is
    set decides). One your own pipe is joined to stays: said in notes."""
    if side == was or (was is None and opt.get("flow") is None):
        return {}
    out, way, stay = {}, 1.0 if side != "lo" else -1.0, []
    cuts = _cuts(doc, rf, dict((s, t) for s, t in ties.items() if s not in want), own)
    for s, c in cuts.items():
        if c.out[0] * way > -0.5:
            continue                                      # it leaves that way already, or up or down
        if c.fixed:
            stay.append(R.LABEL[s].lower())
        else:
            out[s] = {"row_end": True}
    if stay:
        notes.append(u"The cut-off of {0} stays where your own pipe or duct is joined. To move it: Check > Systems, "
                     u"Row's end.".format(u", ".join(sorted(stay))))
    return out


def _same_tie(a, b):
    return bool(a and b and b.get("pt")) and all(abs(x - y) < 0.02 for x, y in zip(list(a["pt"]) + list(a["out"]),
                                                                  list(b["pt"]) + list(b["out"])))


def remember(doc, r):
    """Inside a transaction, after everything else: what the row looks like now, for the next update to compare with."""
    m = r["row"].marker()
    if m is None:
        return
    rec = dict(TR.record(m) or {})
    memo = dict(rec.get("rough") or {})
    sig, drawn = dict(memo.get("sig") or {}), dict(memo.get("drawn") or {})
    sig.update(r["sig"])
    for s in r["asked"]:
        drawn[s] = _drawn_sig(_own(doc, r["row"], s))
    rec["rough"] = {"sig": sig, "drawn": drawn, "spread": r["spread"], "side": r["side"]}
    TR.set_record(m, rec)


def build(doc, restroom_ids, opt, extra_rids=None):
    """Build or update the rough-in of every row holding one of the restrooms (edit.Info.gid). opt: systems, outlet
    ('hi' / 'lo') or flow, slope, invert, ceiling_h, pipe_type, cw_pipe_type, hw_pipe_type, duct_type, conduit_type.
    One undo step; on an error the model is as it was. Returns a result per row (build_row) with "touching",
    "checks" and "ok"."""
    from adarestroom import mepclash as MC
    rows = DWV.row_infos(doc, DWV._infos(doc), [B.eid_val(g) for g in restroom_ids])
    if not rows:
        raise ValueError(u"No restroom was found to draw pipes for.")
    results = []
    with TransactionGroup(doc, "ODI restroom rough-in") as group:          # left half way: Revit puts it all back
        group.Start()
        with Transaction(doc, "ODI restroom rough-in") as t:
            t.Start()
            for infos in rows:
                MC.clear_issue_markers(doc, set(i.rid for i in infos if i.rid) | set(extra_rids or ()))
                results.append(build_row(doc, infos, opt, extra_rids))
            if t.Commit() != TransactionStatus.Committed:
                raise RuntimeError(u"Revit did not take the rough-in; the model is as it was.")
        for r in results:
            if r["pipes"]:
                TI.name_after(doc, [(r["row"], r)], r["pipes"])
        if any(r["terminal_ids"] for r in results):
            HV._name_systems(doc, [(r["infos"], r) for r in results])
        with Transaction(doc, "ODI restroom rough-in: remember") as t:
            t.Start()
            for r in results:
                if not r["left"]:
                    remember(doc, r)
            t.Commit()
        for r in results:
            r["vents"] = V.checks(doc, r["row"])
            r["touching"] = touching(doc, r["ids"])
            r["checks"] = checks(r)
            r["ok"] = all(c.ok for c in r["checks"])
        group.Assimilate()
    return results
