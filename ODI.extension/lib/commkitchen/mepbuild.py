# -*- coding: utf-8 -*-
"""Build the MEP plan (mep.py) in Revit: pipes, ducts, flex ducts, fittings, P-traps, caps; and the kitchen
ceiling. Call inside a transaction; every failure is counted in the notes, never raised.

Types: drains and vents on a DWV pipe type, water on a copy named "ODI - CK Domestic Water", gas on a copy of a
steel type named "ODI - CK Gas - Black Steel"; the piping system types by classification (gas: "ODI - CK Natural
Gas", Other). Ducts on a round duct type with fittings, flex on a round flex type.
"""


import clr
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInParameter,
    Ceiling,
    CeilingType,
    CurveLoop,
    FilteredElementCollector,
    Line,
    XYZ,
)
from Autodesk.Revit.DB.Plumbing import Pipe, PipeType, PipingSystemType, PlumbingUtils
from Autodesk.Revit.DB.Mechanical import Duct, DuctType, FlexDuct, FlexDuctType, MechanicalSystemType

from commkitchen import mep as M
from odishared.mepkit import (  # noqa: F401  (quiet: used by the builder)
    connectors, copy_type as _copy, has_fittings as _has_fittings, name_of as _name, nearest, pick as _pick,
    quiet,
)

IN = 1.0 / 12.0
SYSTEMS = {"grease": "Sanitary", "san": "Sanitary", "indirect": "Sanitary", "vent": "Vent",
           "cw": "DomesticColdWater", "hw": "DomesticHotWater", "gas": "OtherPipe",
           "exhaust": "ExhaustAir", "mua": "SupplyAir", "cool_sup": "SupplyAir", "cool_ret": "ReturnAir"}
WATER_TYPE = "ODI - CK Domestic Water"
GAS_TYPE = "ODI - CK Gas - Black Steel"
GAS_SYSTEM = "ODI - CK Natural Gas"
CEILING_TYPE = "ODI - CK Ceiling - ACT 2x4 vinyl-faced washable"


# ---------------------------------------------------------------------------
# Types and systems
# ---------------------------------------------------------------------------
def pipe_types(doc):
    pts = list(FilteredElementCollector(doc).OfClass(PipeType))
    if not pts:
        return {}
    dwv = _pick(pts, ("ODI - DWV", "DWV", "PVC", "Cast Iron"), _has_fittings)
    water_src = _pick(pts, ("Copper", "Domestic", "Chilled", "Standard"), _has_fittings)
    gas_src = _pick(pts, ("Black Steel", "Steel", "Standard"), _has_fittings)
    return {"Sanitary": dwv, "Vent": dwv, "DomesticColdWater": _copy(doc, water_src, WATER_TYPE),
            "DomesticHotWater": _copy(doc, water_src, WATER_TYPE), "OtherPipe": _copy(doc, gas_src, GAS_TYPE)}


def pipe_systems(doc):
    out = {}
    sts = list(FilteredElementCollector(doc).OfClass(PipingSystemType))
    for cls in ("Sanitary", "Vent", "DomesticHotWater", "DomesticColdWater"):
        got = [s for s in sts if str(s.SystemClassification) == cls]
        out[cls] = got[0] if got else None
    gas = [s for s in sts if _name(s) == GAS_SYSTEM] or [s for s in sts if "gas" in _name(s).lower()]
    if not gas:
        try:
            from Autodesk.Revit.DB import MEPSystemClassification
            gas = [PipingSystemType.Create(doc, MEPSystemClassification.OtherPipe, GAS_SYSTEM)]
        except Exception:
            gas = [s for s in sts if str(s.SystemClassification) == "OtherPipe"]
    out["OtherPipe"] = gas[0] if gas else None
    return out


def duct_types(doc):
    def round_(t):
        try:
            return str(t.Shape) == "Round"
        except Exception:
            return "round" in _name(t).lower()
    dts = [t for t in FilteredElementCollector(doc).OfClass(DuctType) if round_(t)]
    fts = [t for t in FilteredElementCollector(doc).OfClass(FlexDuctType) if round_(t)]
    return _pick(dts, ("Taps", "Tees", "Round")), _pick(fts, ("Round",)) if fts else None


def duct_systems(doc):
    out = {}
    for s in FilteredElementCollector(doc).OfClass(MechanicalSystemType):
        cls = str(s.SystemClassification)
        if cls in ("SupplyAir", "ReturnAir", "ExhaustAir") and cls not in out:
            out[cls] = s
    return out


# ---------------------------------------------------------------------------
# Graph: merge straight same-size runs, snap to real connectors
# ---------------------------------------------------------------------------
class Graph(object):
    def __init__(self, mp, kind, fr):
        self.kind = kind
        self.pts, edges = M.merged(mp, kind)
        self.edges = [list(e) for e in edges]          # [a, b, dia, role, net]
        self.attach, self.ends = {}, {}
        for n in mp.nets:
            if n.kind != kind:
                continue
            for li, refs in n.attach.items():
                g = self.find(n.pts[li])
                if g is not None:
                    self.attach.setdefault(g, []).extend(refs)
            for li, how in n.ends.items():
                g = self.find(n.pts[li])
                if g is not None:
                    self.ends[g] = how

    def find(self, p):
        for i, q in enumerate(self.pts):
            if M._dist(p, q) < 0.1:
                return i
        return None

    def adj(self):
        out = {}
        for i, e in enumerate(self.edges):
            out.setdefault(e[0], []).append(i)
            out.setdefault(e[1], []).append(i)
        return out

    def simplify(self):
        """Join two straight same-size edges of one system at a node nothing else uses."""
        changed = True
        while changed:
            changed = False
            adj = self.adj()
            for n, es in adj.items():
                if len(es) != 2 or n in self.attach or n in self.ends:
                    continue
                e1, e2 = self.edges[es[0]], self.edges[es[1]]
                if e1[2] != e2[2] or e1[4] != e2[4] or "flex" in (e1[3], e2[3]):
                    continue
                a = e1[0] if e1[1] == n else e1[1]
                b = e2[0] if e2[1] == n else e2[1]
                d1 = M._unit(self.pts[a], self.pts[n])
                d2 = M._unit(self.pts[n], self.pts[b])
                if sum(x * y for x, y in zip(d1, d2)) < 0.9999:
                    continue
                self.edges[es[0]] = [a, b, e1[2], e1[3], e1[4]]
                self.edges[es[1]] = None
                self.edges = [e for e in self.edges if e is not None]
                changed = True
                break


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
def build(doc, mp, sc, fr, insts, fams, place_family, notes, tag=u""):
    """insts: {scene index: FamilyInstance}. place_family(family, base) -> FamilyInstance for the devices.
    Returns the ids made."""
    ids = []
    stats = {"curves": 0, "fittings": 0, "failed": 0, "caps": 0, "unmatched": 0, "miss": [], "snaps": []}
    lvl = fr.level.Id

    # P-traps
    devs = {}
    for i, d in enumerate(mp.devices):
        fam = fams.get(d.family)
        if fam is None:
            notes.append(u"{0}: family missing".format(d.label))
            continue
        try:
            inst = place_family(fam, d.base)
            devs[i] = inst
            ids.append(inst.Id)
        except Exception as ex:
            notes.append(u"{0}: {1}".format(d.label, ex))
    doc.Regenerate()

    def ref_conn(ref, p):
        kind, k = ref[:2]
        elem = insts.get(k) if kind == "port" else devs.get(k)
        if elem is None:
            return None, 1e9
        return nearest(elem, p)

    ptypes = pipe_types(doc)
    psys = pipe_systems(doc)
    like = dict((k, t.Id) for k, t in ptypes.items() if t is not None)
    dtype, ftype = duct_types(doc)
    dsys = duct_systems(doc)
    for kind in (M.PIPE, M.DUCT):
        g = Graph(mp, kind, fr)
        if not g.edges:
            continue
        # snap attached nodes to the real connectors
        miss = []
        for n, refs in g.attach.items():
            p = fr.pt(*g.pts[n])
            best = None
            for ref in refs:
                c, d = ref_conn(ref, p)
                if c is not None and (best is None or d < best[1]):
                    best = (c, d)
            if best is None or best[1] > 1.0 * IN:
                miss.append((g.pts[n], best[1] / IN if best else None))
                stats["miss"].append((kind, [round(x, 1) for x in g.pts[n]], refs,
                                      round(best[1] / IN, 1) if best else None))
                continue
            o = best[0].Origin
            u, v = fr.to_uv(o)
            q = (u, v, (o.Z - fr.level.Elevation) / IN)
            if M._dist(q, g.pts[n]) > 0.25:
                stats["snaps"].append((kind, [round(x, 1) for x in g.pts[n]], [round(x, 1) for x in q], refs))
            g.pts[n] = q
        if miss:
            stats["unmatched"] += len(miss)
            notes.append(u"{0} {1} end(s) found no family connector within 1\"".format(len(miss), kind))
        g.simplify()
        made = []                                     # (elem, edge)
        for e in g.edges:
            a, b, dia, role, net = e
            pa, pb = fr.pt(*g.pts[a]), fr.pt(*g.pts[b])
            if pa.DistanceTo(pb) < 0.05 * IN:
                continue
            cls = SYSTEMS.get(net, "Sanitary")
            try:
                if kind == M.PIPE:
                    st, pt = psys.get(cls), ptypes.get(cls)
                    if st is None or pt is None:
                        raise Exception(u"no pipe type / system for " + cls)
                    el = Pipe.Create(doc, st.Id, pt.Id, lvl, pa, pb)
                    el.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM).Set(dia * IN)
                elif role == "flex" and ftype is not None:
                    st = dsys.get(cls)
                    # leave the duct end straight on (the flex bends round to the terminal)
                    t0 = None
                    for o in g.edges:
                        if o is not e and o[3] != "flex" and a in (o[0], o[1]):
                            q = g.pts[o[1] if o[0] == a else o[0]]
                            pq = fr.pt(*q)
                            t0 = XYZ(pa.X - pq.X, pa.Y - pq.Y, pa.Z - pq.Z)
                            break
                    if t0 is None or t0.GetLength() < 1e-6:
                        t0 = XYZ(pb.X - pa.X, pb.Y - pa.Y, 0.0)
                    t0 = t0.Normalize() if t0.GetLength() > 1e-6 else XYZ(1, 0, 0)
                    el = FlexDuct.Create(doc, st.Id, ftype.Id, lvl, t0, XYZ(0, 0, -1), List[XYZ]([pa, pb]))
                    el.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM).Set(dia * IN)
                else:
                    st = dsys.get(cls)
                    if st is None or dtype is None:
                        raise Exception(u"no duct type / system for " + cls)
                    el = Duct.Create(doc, st.Id, dtype.Id, lvl, pa, pb)
                    el.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM).Set(dia * IN)
                try:
                    el.LookupParameter("Comments").Set(u"ODI Kitchen: {0} {1}{2}".format(net, role, tag))
                except Exception:
                    pass
                made.append((el, e))
                ids.append(el.Id)
                stats["curves"] += 1
            except Exception as ex:
                stats["failed"] += 1
                if stats["failed"] <= 5:
                    notes.append(u"{0} {1} not drawn: {2}".format(net, role, ex))
        doc.Regenerate()
        at = {}
        for el, e in made:
            for n in (e[0], e[1]):
                c, d = nearest(el, fr.pt(*g.pts[n]), free=False)
                if c is not None and d < 0.1:
                    at.setdefault(n, []).append((c, e))
        caps, fits = [], []
        for n, cs in at.items():
            p = fr.pt(*g.pts[n])
            fam_cs = []
            for ref in g.attach.get(n, []):
                c, d = ref_conn(ref, p)
                if c is not None and d < 6.0 * IN:
                    fam_cs.append(c)
            try:
                f = _join(doc, [c for c, _e in cs], [e for _c, e in cs], fam_cs, g, n)
                if f is not None:
                    stats["fittings"] += 1
                    fits.append((f, cs[0][1]))
                    try:
                        f.LookupParameter("Comments").Set(u"ODI Kitchen: {0} fitting{1}".format(cs[0][1][4], tag))
                    except Exception:
                        pass
            except Exception as ex:
                stats["failed"] += 1
                if stats["failed"] <= 8:
                    notes.append(u"{0}: fitting at {1} not made ({2})".format(cs[0][1][4], M._fmt(g.pts[n]), ex))
            if g.ends.get(n) == "cap" and len(cs) == 1:
                caps.append(cs[0][0].Owner)
        # device-to-fixture joints with no pipe between (trap inlet at the floor sink outlet)
        for n, refs in g.attach.items():
            if n in at or len(refs) < 2:
                continue
            p = fr.pt(*g.pts[n])
            cs = [ref_conn(r, p)[0] for r in refs]
            cs = [c for c in cs if c is not None]
            if len(cs) >= 2:
                try:
                    cs[0].ConnectTo(cs[1])
                except Exception:
                    pass
        doc.Regenerate()
        for el in caps:
            try:
                if kind == M.PIPE:
                    PlumbingUtils.PlaceCapOnOpenEnds(doc, el.Id, el.GetTypeId())
                stats["caps"] += 1
            except Exception:
                pass
        if kind == M.PIPE:
            stats["_heal"] = (fits, list(insts.values()) + list(devs.values()), like, lvl, tag)
    _join_devices(doc, devs, insts, notes)
    notes.append(u"MEP: {curves} pipes/ducts, {fittings} fittings, {caps} caps{f}".format(
        f=u", {0} failed".format(stats["failed"]) if stats["failed"] else u"", **stats))
    return ids, stats


def heal(doc, stats):
    """Fittings that came out longer than planned leave no pipe, or a stub Revit drops, between two of them: ends that
    touch are connected, ends facing each other up to 3 in. apart get a short pipe. After the build is committed (the
    stubs go at commit), in its own transaction. Returns the ids of the pipes made."""
    got = stats.pop("_heal", None)
    if got is None:
        return []
    fits, others, like, lvl, tag = got
    fits = [(f, e) for f, e in fits if f.IsValidObject]
    ends = []
    for el, e in [(f, e) for f, e in fits] + [(o, None) for o in others]:
        for c in connectors(el):
            try:
                if c.IsConnected or str(c.Domain) != "DomainPiping":
                    continue
                ends.append((el, c, e))
            except Exception:
                continue
    made, used = [], set()
    for i, (el, c, e) in enumerate(ends):
        if e is None or i in used:
            continue
        o, z, best = c.Origin, c.CoordinateSystem.BasisZ, None
        for j, (el2, c2, _e2) in enumerate(ends):
            if j == i or j in used or el2.Id == el.Id:
                continue
            v = c2.Origin - o
            gap = v.GetLength()
            if gap > 3.0 * IN or c2.CoordinateSystem.BasisZ.DotProduct(z) > -0.99:
                continue
            if gap > 0.1 * IN and v.Normalize().DotProduct(z) < 0.99:
                continue                              # beside it or behind it, not in line
            if best is None or gap < best[0]:
                best = (gap, j, c2)
        if best is None:
            continue
        gap, j, c2 = best
        try:
            if gap <= 0.1 * IN:
                c.ConnectTo(c2)
            else:
                src = e
                p = Pipe.Create(doc, like[SYSTEMS.get(src[4], "Sanitary")], lvl, c, c2)
                p.LookupParameter("Comments").Set(u"ODI Kitchen: {0} {1}{2}".format(src[4], src[3], tag))
                made.append(p.Id)
            used.update((i, j))
            stats["healed"] = stats.get("healed", 0) + 1
        except Exception as ex:
            stats.setdefault("heal_err", []).append(u"{0}".format(ex))
    doc.Regenerate()
    return made


def _join_devices(doc, devs, insts, notes, tol=0.05 * IN):
    """Connect each device (P-trap) connector still free to a free fixture connector at the same point and facing
    it - a trap set straight on a floor sink outlet has no pipe between to make the joint."""
    others = []
    for el in list(insts.values()) + list(devs.values()):
        for c in connectors(el):
            try:
                if not c.IsConnected:
                    others.append((el, c))
            except Exception:
                pass
    for el in devs.values():
        for c in connectors(el):
            try:
                if c.IsConnected:
                    continue
                z = c.CoordinateSystem.BasisZ
            except Exception:
                continue
            for o_el, o in others:
                if o_el.Id == el.Id:
                    continue
                try:
                    if o.IsConnected or o.Origin.DistanceTo(c.Origin) > tol or \
                            o.CoordinateSystem.BasisZ.DotProduct(z) > -0.9:
                        continue
                    c.ConnectTo(o)
                    break
                except Exception as ex:
                    notes.append(u"P-trap joint at the fixture not made: {0}".format(ex))
                    break
    doc.Regenerate()


def _dir_from(c, g, e, n):
    """Unit direction of edge e leaving node n."""
    a, b = e[0], e[1]
    other = b if a == n else a
    d = M._unit(g.pts[n], g.pts[other])
    return XYZ(d[0], d[1], d[2])


def _join(doc, cs, es, fam_cs, g, n):
    """The fitting at a node, or None when the ends join without one."""
    k = len(cs)
    if k == 1:
        for fc in fam_cs:
            if not cs[0].IsConnected:
                cs[0].ConnectTo(fc)
        return None
    dirs = [_dir_from(c, g, e, n) for c, e in zip(cs, es)]
    if k == 2 and any(e[3] == "flex" for e in es):
        cs[0].ConnectTo(cs[1])                      # a flex leaves the duct end straight on: no fitting
        return None
    if k == 2:
        dot = dirs[0].DotProduct(dirs[1])
        if dot < -0.999:                            # straight on
            if abs(es[0][2] - es[1][2]) > 0.01:
                return doc.Create.NewTransitionFitting(cs[0], cs[1])
            try:
                return doc.Create.NewUnionFitting(cs[0], cs[1])
            except Exception:
                cs[0].ConnectTo(cs[1])
                return None
        return doc.Create.NewElbowFitting(cs[0], cs[1])
    if k == 3:
        for i in range(3):
            for j in range(i + 1, 3):
                if dirs[i].DotProduct(dirs[j]) < -0.97:
                    br = [x for x in range(3) if x not in (i, j)][0]
                    # the larger of the run first (a reducing tee takes the run sizes in order)
                    a, b = (i, j) if es[i][2] >= es[j][2] else (j, i)
                    return doc.Create.NewTeeFitting(cs[a], cs[b], cs[br])
        raise Exception(u"tee without a straight run")
    if k == 4:
        return doc.Create.NewCrossFitting(cs[0], cs[1], cs[2], cs[3])
    raise Exception(u"{0} pipes at one point".format(k))


# ---------------------------------------------------------------------------
# Ceiling
# ---------------------------------------------------------------------------
def ceiling_type(doc):
    cts = list(FilteredElementCollector(doc).OfClass(CeilingType))
    for t in cts:
        if _name(t) == CEILING_TYPE:
            return t
    src = None
    for w in ("2' x 4'", "2x4", "ACT", "Acoustic"):
        src = [t for t in cts if w.lower() in _name(t).lower()]
        if src:
            src = src[0]
            break
        src = None
    src = src or (cts[0] if cts else None)
    if src is None:
        return None
    try:
        return src.Duplicate(CEILING_TYPE)
    except Exception:
        return src


def build_ceiling(doc, sc, fr, notes):
    ct = ceiling_type(doc)
    if ct is None:
        notes.append(u"No ceiling type in the project: ceiling skipped.")
        return None
    from commkitchen import layout as L
    pts = [fr.pt(u, v) for u, v in L.outline(sc.cfg, sc.W, sc.D)]
    loop = CurveLoop()
    for a, b in zip(pts, pts[1:] + pts[:1]):
        loop.Append(Line.CreateBound(XYZ(a.X, a.Y, fr.level.Elevation), XYZ(b.X, b.Y, fr.level.Elevation)))
    try:
        c = Ceiling.Create(doc, List[CurveLoop]([loop]), ct.Id, fr.level.Id)
        p = c.get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
        if p is not None and not p.IsReadOnly:
            p.Set(sc.cfg.ceiling_h * IN)
        try:
            c.LookupParameter("Comments").Set(u"ODI Kitchen: washable, non-absorbent ceiling (FDA Food Code 6-201.11)")
        except Exception:
            pass
        return c
    except Exception as ex:
        notes.append(u"Ceiling not made: {0}".format(ex))
        return None
