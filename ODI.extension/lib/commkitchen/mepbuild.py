# -*- coding: utf-8 -*-
"""Build the MEP plan (mep.py) in Revit: pipes, ducts, flex ducts, fittings, P-traps, caps; and the kitchen
ceiling. Call inside a transaction; every failure is counted in the notes, never raised.

Types: drains and vents on a DWV pipe type, water on a copy named "ODI - CK Domestic Water", gas on a copy of a
steel type named "ODI - CK Gas - Black Steel"; the piping system types by classification (gas: "ODI - CK Natural
Gas", Other). Ducts on a round duct type with fittings, flex on a round flex type.
"""


import clr
import math
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInParameter,
    Ceiling,
    CeilingType,
    CurveLoop,
    ElementId,
    FilteredElementCollector,
    FillGrid,
    FillPattern,
    FillPatternElement,
    FillPatternHostOrientation,
    FillPatternTarget,
    Line,
    Material,
    SubTransaction,
    UV,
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
DRAINS = ("grease", "san", "indirect")
WYE_NAME = "ODI - Wye - DWV"                       # the shared 45 degree wye (odishared.dwvfit)
COMBO_FAMILY = "Wye Combination"                  # e.g. "Wye Combination with 8th Bend - PVC - Sch 40 - DWV"
LONG_SWEEP_FAMILY = "Long Sweep"                  # e.g. "Bend Long Sweep - PVC - Sch 40 - DWV"
GRID_LONG_IN = 48.0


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
        self.kind, self.fr = kind, fr
        self.pts, edges = M.merged(mp, kind)
        self.edges = [list(e) for e in edges]          # [a, b, dia, role, net]
        self.attach, self.ends = {}, {}
        self.taps = set()                               # nodes where a flex leaves a straight duct (a takeoff)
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
        """Join two straight same-size edges of one system at a node nothing else uses, or that only a flex leaves
        (a takeoff: the duct runs on through it, self.taps)."""
        changed = True
        while changed:
            changed = False
            adj = self.adj()
            for n, es in adj.items():
                if n in self.attach or n in self.ends:
                    continue
                tap = False
                if len(es) == 3 and self.kind == M.DUCT:
                    fl = [i for i in es if self.edges[i][3] == "flex"]
                    if len(fl) != 1:
                        continue
                    es = [i for i in es if i != fl[0]]
                    tap = True
                if len(es) != 2:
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
                if tap:
                    self.taps.add(n)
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
    stats = {"curves": 0, "fittings": 0, "failed": 0, "caps": 0, "unmatched": 0, "miss": [], "snaps": [], "_free": [], "_bad": [], "_fits": []}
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
    dwv = dwv_fittings(doc)
    stats["dwv"] = dict((k, v is not None) for k, v in dwv.items())
    like = dict((k, t.Id) for k, t in ptypes.items() if t is not None)
    dtype, ftype = duct_types(doc)
    dsys = duct_systems(doc)
    for kind in (M.PIPE, M.DUCT):
        g = Graph(mp, kind, fr)
        if not g.edges:
            continue
        stats["_free"] += [fr.pt(*g.pts[n]) for n, how in g.ends.items() if how != "cap"]      # meant to be open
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
                    if a in g.taps:
                        t0 = XYZ(0, 0, -1)          # out of the takeoff under the duct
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
                f = _join(doc, [c for c, _e in cs], [e for _c, e in cs], fam_cs, g, n, dwv)
                if f is not None:
                    stats["fittings"] += 1
                    fits.append((f, cs[0][1]))
                    stats["_fits"].append(f)
                    try:
                        f.LookupParameter("Comments").Set(u"ODI Kitchen: {0} fitting{1}".format(cs[0][1][4], tag))
                    except Exception:
                        pass
            except Exception as ex:
                stats["failed"] += 1
                stats["_bad"].append(p)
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
        for n in sorted(g.taps):                     # a flex off a straight duct: a takeoff on the duct
            p = fr.pt(*g.pts[n])
            try:
                fl = [el for el, e in made if e[3] == "flex" and n in (e[0], e[1])]
                ds = [el for el, e in made if e[3] != "flex" and
                      M._seg_dist(g.pts[n], g.pts[n], g.pts[e[0]], g.pts[e[1]]) < 0.1]
                if not fl or not ds:
                    raise Exception(u"no flex or duct there")
                c, d = nearest(fl[0], p)
                if c is None or d > 0.1 * IN:
                    raise Exception(u"no flex end there")
                f = doc.Create.NewTakeoffFitting(c, ds[0])
                stats["fittings"] += 1
                stats["_fits"].append(f)
                try:
                    f.LookupParameter("Comments").Set(u"ODI Kitchen: takeoff fitting{0}".format(tag))
                except Exception:
                    pass
            except Exception as ex:
                stats["failed"] += 1
                stats["_bad"].append(p)
                notes.append(u"takeoff at {0} not made ({1})".format(M._fmt(g.pts[n]), ex))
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
    return ids, stats


def places(pts, tol):
    """One point for each place: ends nearer to each other than tol are the two sides of one joint."""
    out = []
    for p in pts:
        if not any([p[0].DistanceTo(q[0]) <= tol for q in out]):
            out.append(p)
    return out


def count_open(elems, stats, fr, notes):
    """Every end of the pipes, ducts and fittings drawn that nothing is joined to, and that was not planned open, counts as
    failed and is named, then the summary line. After the last of them is committed: Revit drops stubs at the commit."""
    free, bad = stats.pop("_free", []), stats.pop("_bad", [])
    got, seen = [], set()
    for el in list(elems) + stats.pop("_fits", []):
        try:
            if el is None or not el.IsValidObject or el.Id in seen:
                continue
            seen.add(el.Id)
            cs = connectors(el)
        except Exception:
            continue
        for c in cs:
            try:
                if str(c.ConnectorType) != "End" or str(c.Domain) not in ("DomainPiping", "DomainHvac") or c.IsConnected:
                    continue
                o = c.Origin
            except Exception:
                continue
            if any([o.DistanceTo(p) <= 0.5 * IN for p in free]) or any([o.DistanceTo(p) <= 1.0 * IN for p in bad]):
                continue
            got.append((o, el))
    got = places(got, 1.0 * IN)
    stats["open"] = len(got)
    stats["failed"] += len(got)
    for o, el in got[:8]:
        try:
            what = el.LookupParameter("Comments").AsString() or u""
        except Exception:
            what = u""
        u, v = fr.to_uv(o)
        notes.append(u"{0}: an end is not joined at {1}".format(
            what.replace(u"ODI Kitchen: ", u"") or u"pipe or duct", M._fmt((u, v, (o.Z - fr.level.Elevation) / IN))))
    if len(got) > 8:
        notes.append(u"{0} more ends are not joined".format(len(got) - 8))
    notes.append(u"MEP: {curves} pipes/ducts, {fittings} fittings, {caps} caps{f}".format(
        f=u", {0} failed".format(stats["failed"]) if stats["failed"] else u"", **stats))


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
    """Unit direction of edge e leaving node n, in the model (a fitting is turned to it)."""
    a, b = e[0], e[1]
    other = b if a == n else a
    d = M._unit(g.pts[n], g.pts[other])
    h = g.fr.vec(d[0], d[1])
    return XYZ(h.X, h.Y, d[2])


def dwv_fittings(doc):
    """The drainage fittings IPC 706.3 asks for, where the project has them: {"wye": the ODI 45 degree wye symbol,
    "combo": a combination wye and 1/8 bend symbol, "sweep": a long sweep bend symbol} (None when missing)."""
    from Autodesk.Revit.DB import FamilySymbol
    out = {"wye": None, "combo": None, "sweep": None}
    for fs in FilteredElementCollector(doc).OfClass(FamilySymbol):
        try:
            fam = fs.Family.Name
        except Exception:
            continue
        if fam == WYE_NAME and out["wye"] is None:
            out["wye"] = fs
        elif COMBO_FAMILY in fam and "DWV" in fam and out["combo"] is None:
            out["combo"] = fs
        elif LONG_SWEEP_FAMILY in fam and "DWV" in fam and out["sweep"] is None:
            out["sweep"] = fs
    return out


def ensure_wye(doc):
    """Load the ODI wye before the MEP transaction: from the ADA restroom's _Resources when there (read only), else
    built by odishared.dwvfit in the temp folder. Outside a transaction. Returns a note, or None."""
    import os
    try:
        from odishared import dwvfit as DF, famkit as FK
    except Exception as ex:
        return u"45 degree wyes not available ({0}): branches get sanitary tees".format(ex)
    try:
        if FK.find_family(doc, WYE_NAME) is None:
            here = os.path.dirname(os.path.abspath(__file__))
            rfa = os.path.join(here, "..", "..", "ODI.tab", "01_MODELING.panel", "Restrooms.pulldown", "_Resources",
                               WYE_NAME + ".rfa")
            if os.path.isfile(rfa):
                FK.load_rfa(doc, os.path.normpath(rfa))
        DF.ensure_wye(doc, doc.Application, None)
        return None
    except Exception as ex:
        return u"45 degree wye not loaded ({0}): branches get sanitary tees".format(ex)


def _swap(doc, f, sym):
    """Change a fitting to another family's type of the same part; keep it when Revit refuses."""
    if f is None or sym is None:
        return f
    try:
        if not sym.IsActive:
            sym.Activate()
        f.ChangeTypeId(sym.Id)
        doc.Regenerate()
    except Exception:
        pass
    return f


def _wye(doc, sym, cs, es, dirs, run_up, run_dn, br):
    """The ODI wye at a 45 degree branch: its run along the flow (inlet upstream, outlet downstream), its branch back
    toward the inlet; the three pipes cut back to its connectors and joined."""
    from Autodesk.Revit.DB.Structure import StructuralType
    from odishared.dwvfit import orient
    p = cs[run_up].Origin
    x = dirs[run_dn].Normalize()
    d = dirs[br]
    y = (d - x.Multiply(d.DotProduct(x))).Normalize()
    if not sym.IsActive:
        sym.Activate()
    inst = doc.Create.NewFamilyInstance(p, sym, StructuralType.NonStructural)
    for nm, v in (("Nominal Radius", es[run_dn][2] / 2.0), ("Branch Diameter", es[br][2])):
        q = inst.LookupParameter(nm)
        if q is not None and not q.IsReadOnly:
            q.Set(v * IN)
    doc.Regenerate()
    orient(doc, inst, p, x, y)
    wc = connectors(inst)
    for i in (run_up, run_dn, br):
        want = p.Add(dirs[i].Multiply(0.4))       # toward that pipe
        c = min(wc, key=lambda w: w.Origin.DistanceTo(want))
        wc = [w for w in wc if w is not c]
        pipe = cs[i].Owner
        far = None
        for o in connectors(pipe):
            if o.Origin.DistanceTo(cs[i].Origin) > 1e-6:
                far = o.Origin
        if far is None or far.DistanceTo(c.Origin) < 0.25 * IN:
            raise Exception(u"no room for the wye")
        pipe.Location.Curve = Line.CreateBound(far, c.Origin) if \
            pipe.Location.Curve.GetEndPoint(0).DistanceTo(far) < 1e-6 else Line.CreateBound(c.Origin, far)
        doc.Regenerate()
        mine, _d = nearest(pipe, c.Origin)
        if mine is not None:
            mine.ConnectTo(c)
    return inst


def _join(doc, cs, es, fam_cs, g, n, dwv=None):
    """The fitting at a node, or None when the ends join without one. Drains (IPC 706.3, Table 706.3): a branch at 45
    degrees takes the ODI wye; a level branch into a level run, a combination wye and 1/8 bend; a bend from
    vertical to horizontal under 3", a long sweep; a sanitary tee only where a level branch meets a vertical run
    (its sweep down, toward the waste)."""
    dwv = dwv or {}
    k = len(cs)
    if k == 1:
        for fc in fam_cs:
            if not cs[0].IsConnected:
                cs[0].ConnectTo(fc)
        return None
    dirs = [_dir_from(c, g, e, n) for c, e in zip(cs, es)]
    drain = all(e[4] in DRAINS for e in es)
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
        f = doc.Create.NewElbowFitting(cs[0], cs[1])
        vert = [abs(d.Z) > 0.95 for d in dirs]
        if drain and vert[0] != vert[1] and min(es[0][2], es[1][2]) < 3.0 and abs(dot) < 0.1:
            f = _swap(doc, f, dwv.get("sweep"))    # vertical to horizontal under 3": long sweep
        return f
    if k == 3:
        for i in range(3):
            for j in range(i + 1, 3):
                if dirs[i].DotProduct(dirs[j]) < -0.97:
                    br = [x for x in range(3) if x not in (i, j)][0]
                    # which way the run flows: down its slope
                    up, dn = (i, j) if dirs[i].Z > dirs[j].Z else (j, i)
                    if drain and dwv.get("wye") is not None and 0.6 < dirs[br].DotProduct(dirs[up]) < 0.8 and \
                            abs(es[up][2] - es[dn][2]) < 0.01:
                        try:
                            return _wye(doc, dwv["wye"], cs, es, dirs, up, dn, br)
                        except Exception:
                            pass                    # falls back to the tee below
                    if drain and abs(es[i][2] - es[j][2]) < 0.01:
                        a, b = up, dn               # the downstream main second: the tee's sweep turns into the flow
                    else:
                        # the larger of the run first (a reducing tee takes the run sizes in order)
                        a, b = (i, j) if es[i][2] >= es[j][2] else (j, i)
                    f = doc.Create.NewTeeFitting(cs[a], cs[b], cs[br])
                    if drain and abs(dirs[br].Z) < 0.1 and abs(dirs[a].Z) < 0.5:
                        f = _swap(doc, f, dwv.get("combo"))   # level into level: no sanitary tee
                    return f
        raise Exception(u"tee without a straight run")
    if k == 4:
        return doc.Create.NewCrossFitting(cs[0], cs[1], cs[2], cs[3])
    raise Exception(u"{0} pipes at one point".format(k))


# ---------------------------------------------------------------------------
# Ceiling
# ---------------------------------------------------------------------------
def _unmarked(t):
    """A copied type without the Type Mark of the one it was copied from (Revit warns of duplicates)."""
    p = t.get_Parameter(BuiltInParameter.ALL_MODEL_TYPE_MARK)
    if p is not None and not p.IsReadOnly and p.AsString():
        p.Set(u"")
    return t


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
        return _unmarked(src.Duplicate(CEILING_TYPE))
    except Exception:
        return src


def grid_lines(c, fr):
    """(us, vs): where the ceiling's grid lines cross u and v, inches in the kitchen frame."""
    us, vs = set(), set()
    for ln in c.GetCeilingGridLines(False):
        a, b = fr.to_uv(ln.GetEndPoint(0)), fr.to_uv(ln.GetEndPoint(1))
        if abs(b[0] - a[0]) < abs(b[1] - a[1]):
            us.add(round(a[0], 1))
        else:
            vs.add(round(a[1], 1))
    return sorted(us), sorted(vs)


def _phase(xs, m):
    return (xs[0] % m) if xs else None


def _same(a, b, m):
    return a is not None and b is not None and min((a - b) % m, (b - a) % m) < 0.5


def grid_matches(c, fr, g):
    us, vs = grid_lines(c, fr)
    if len(us) < 2 or len(vs) < 2 or abs((us[1] - us[0]) - g.mu) > 0.5 or abs((vs[1] - vs[0]) - g.mv) > 0.5:
        return False
    return _same(_phase(us, g.mu), _phase(g.us, g.mu), g.mu) and _same(_phase(vs, g.mv), _phase(g.vs, g.mv), g.mv)


def _named(doc, cls, name):
    for e in FilteredElementCollector(doc).OfClass(cls):
        if _name(e) == name:
            return e
    return None


def grid_type(doc, base, turned, ou, ov):
    """A copy of the ceiling type whose 2x4 tile pattern is turned 90 degrees and / or moved (ou, ov inches along and
    across the ceiling's longest edge)."""
    name = u"{0} - grid {1}{2:g}, {3:g}".format(CEILING_TYPE, u"turned, " if turned else u"", round(ou * 2) / 2.0,
                                                round(ov * 2) / 2.0)
    got = _named(doc, CeilingType, name)
    if got is not None:
        return got
    cs = base.GetCompoundStructure()
    if cs is None or not cs.LayerCount:
        raise Exception(u"the ceiling type has no layers to give the tile pattern")
    lays = list(cs.GetLayers())
    li = len(lays) - 1
    for i, ly in enumerate(lays):
        m = base.Document.GetElement(ly.MaterialId)
        if m is not None and m.SurfaceForegroundPatternId != ElementId.InvalidElementId:
            li = i
    fpe = FillPatternElement.GetFillPatternElementByName(doc, FillPatternTarget.Model, name)
    if fpe is None:
        fp = FillPattern(name, FillPatternTarget.Model, FillPatternHostOrientation.ToHost)
        grids = []
        for ang, off in ((0.0, 4.0 if turned else 2.0), (math.pi / 2.0, 2.0 if turned else 4.0)):
            gr = FillGrid()
            gr.Angle, gr.Offset, gr.Origin = ang, off, UV(ou * IN, ov * IN)
            grids.append(gr)
        fp.SetFillGrids(List[FillGrid](grids))
        fpe = FillPatternElement.Create(doc, fp)
    mat = _named(doc, Material, name)
    if mat is None:
        m0 = doc.GetElement(lays[li].MaterialId)
        mat = m0.Duplicate(name) if m0 is not None else doc.GetElement(Material.Create(doc, name))
    mat.SurfaceForegroundPatternId = fpe.Id
    t = _unmarked(base.Duplicate(name))
    cs.SetMaterialId(li, mat.Id)
    t.SetCompoundStructure(cs)
    return t


def set_grid(doc, c, base, g, fr, notes):
    """Give the ceiling the tile pattern that puts its grid where the lights and diffusers were laid out. Revit puts a grid
    line on the middle of the ceiling and the 4 ft side along its longest edge: the pattern is turned and moved from
    there, and what Revit then shows is read back."""
    def use(t):
        c.ChangeTypeId(t.Id)
        doc.Regenerate()

    made = []

    def probe(turned):                              # where Revit puts that pattern's lines
        name = u"{0} - grid {1}0, 0".format(CEILING_TYPE, u"turned, " if turned else u"")
        if _named(doc, CeilingType, name) is None:
            made.append(name)
        use(grid_type(doc, base, turned, 0.0, 0.0))
        return grid_lines(c, fr)

    def tidy():                                     # the probes' types, patterns and materials nobody uses
        for name in made:
            t = _named(doc, CeilingType, name)
            if t is None or c.GetTypeId() == t.Id:
                continue
            for e in (t, _named(doc, Material, name), FillPatternElement.GetFillPatternElementByName(
                    doc, FillPatternTarget.Model, name)):
                if e is not None:
                    try:
                        doc.Delete(e.Id)
                    except Exception:
                        pass
    try:
        _set_grid(doc, c, base, g, fr, notes, use, probe)
    finally:
        tidy()


def _set_grid(doc, c, base, g, fr, notes, use, probe):
    us, vs = probe(False)
    if len(us) < 2 or len(vs) < 2:
        raise Exception(u"Revit shows no grid on it")
    turned = (abs((us[1] - us[0]) - GRID_LONG_IN) < 0.5) != g.long_u
    if turned:
        us, vs = probe(True)
    du = (_phase(g.us, g.mu) - _phase(us, g.mu)) % g.mu
    dv = (_phase(g.vs, g.mv) - _phase(vs, g.mv)) % g.mv
    seen = set()
    for a, b in ((du, dv), (dv, du)):
        for sa in (1, -1):
            for sb in (1, -1):
                o = (round(sa * a, 1), round(sb * b, 1))
                if o in seen:
                    continue
                seen.add(o)
                st = SubTransaction(doc)
                st.Start()
                try:
                    use(grid_type(doc, base, turned, o[0], o[1]))
                    if grid_matches(c, fr, g):
                        st.Commit()
                        return
                except Exception:
                    pass
                st.RollBack()
    notes.append(u"Ceiling grid: Revit did not put it where the lights are - align it in Revit")


def build_ceiling(doc, sc, fr, notes):
    ct = ceiling_type(doc)
    if ct is None:
        notes.append(u"No ceiling type in the project: ceiling skipped.")
        return None
    from commkitchen import layout as L
    if L.ceiling_grid(sc.cfg, sc.W, sc.D) is None:            # a hard ceiling
        hard = [t for t in FilteredElementCollector(doc).OfClass(CeilingType)
                if any([w in _name(t).lower() for w in ("gwb", "gypsum", "drywall")])]
        ct = hard[0] if hard else ct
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
        g = L.ceiling_grid(sc.cfg, sc.W, sc.D, sc.hood, sc.insts)
        if g is not None:
            try:
                set_grid(doc, c, ct, g, fr, notes)
            except Exception as ex:
                notes.append(u"Ceiling grid not lined up with the lights: {0}".format(ex))
        return c
    except Exception as ex:
        notes.append(u"Ceiling not made: {0}".format(ex))
        return None
