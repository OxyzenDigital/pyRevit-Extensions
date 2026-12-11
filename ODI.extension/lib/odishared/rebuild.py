# -*- coding: utf-8 -*-
"""Rebuild a vendor family as a clean one that works the same, with as few references as possible.

  read(doc, sym)   places the type, changes every length parameter in turn and records what moves: which parameters
                   really drive the size or a connection, and each piece as boxes / cylinders / extruded outlines whose
                   edges are linear in those parameters. Rolled back.
  build(app, rec)  a new family document from that record. A piece that stretches one way is extruded that way between
                   two formulas; only one that stretches two ways in plan gets reference planes.
The document in read() must be one to throw away (a blank project). Inches throughout. (Revit / IronPython.)"""

import math

from Autodesk.Revit import DB
from Autodesk.Revit.DB import (
    BuiltInParameter, ConnectorElement, ConnectorProfileType, CurveArray, CurveArrArray, CylindricalFace, Domain,
    FilteredElementCollector, GeometryInstance, GroupTypeId, Level, Line, Material, Options, PlanarFace, Plane,
    ReferenceArray, ReferencePlane, SketchPlane, Solid, SpecTypeId, StorageType, Transaction, TransactionStatus,
    Transform, ViewDetailLevel, ViewPlan, ViewType, XYZ)
from Autodesk.Revit.DB.Electrical import ElectricalSystemType
from Autodesk.Revit.DB.Mechanical import DuctSystemType
from Autodesk.Revit.DB.Plumbing import PipeSystemType
from Autodesk.Revit.DB.Structure import StructuralType

IN = 1.0 / 12.0
STEP = 3.0                     # how far a parameter is changed to see what it moves
SMALL = 1.25                   # a piece smaller than this each way is left out (knobs, screws)
MAX_PIECES = 60
SKIP = ("clear", "swing", "access", "maintenance", "symbol")       # subcategories that are not the thing itself
AX = (XYZ.BasisX, XYZ.BasisY, XYZ.BasisZ)
MATS = (("ODI - Stainless Steel", (192, 196, 200), 0), ("ODI - Black Steel", (55, 58, 62), 0),
        ("ODI - White", (240, 240, 236), 0), ("ODI - Red", (200, 30, 30), 0), ("ODI - Glass", (200, 220, 230), 40))
IDENTITY = (BuiltInParameter.ALL_MODEL_MANUFACTURER, BuiltInParameter.ALL_MODEL_MODEL,
            BuiltInParameter.ALL_MODEL_DESCRIPTION, BuiltInParameter.ALL_MODEL_URL)
ELEC = (BuiltInParameter.RBS_ELEC_NUMBER_OF_POLES, BuiltInParameter.RBS_ELEC_VOLTAGE,
        BuiltInParameter.RBS_ELEC_APPARENT_LOAD)


def _c(p, i):
    return (p.X, p.Y, p.Z)[i]


def name_of(e):
    return DB.Element.Name.__get__(e)


def _short(ex):
    return str(ex).split("\n")[0][:80]


# ---------------------------------------------------------------------------
# What is recorded
# ---------------------------------------------------------------------------
REF = [{}]                     # the driver values of the type being read or drawn: where a new Lin's v is measured


class Lin(object):
    """A position c + sum(k * parameter); v: its value at the type being read or drawn (REF)."""

    def __init__(self, v, k=None):
        self.v, self.k = v, dict((p, f) for p, f in (k or {}).items() if abs(f) > 1e-6)
        self.c = v - sum(f * REF[0].get(p, 0.0) for p, f in self.k.items())

    def at(self, vals):
        return self.c + sum(f * vals[p] for p, f in self.k.items())

    @property
    def key(self):
        return round(self.c, 3), tuple(sorted((p, round(f, 4)) for p, f in self.k.items()))

    def formula(self):
        """Revit formula."""
        c = self.c
        s = u""
        for p, f in sorted(self.k.items()):
            s += (u" - " if s else u"0' - ") if f < 0 else (u" + " if s else u"")
            s += u"[{0}]".format(p) + (u"" if abs(abs(f) - 1) < 1e-4 else u" * {0:.6f}".format(abs(f)))
        if not s:
            return u"{0:.5f}'".format(c * IN)
        if abs(c) > 1e-3:
            s += u" {0} {1:.5f}'".format(u"-" if c < 0 else u"+", abs(c) * IN)
        return s


def snap(f):
    """A measured factor as a plain fraction (1, 1/2, 1/3 ...), else as measured."""
    for n in (1, 2, 3, 4):
        if abs(f * n - round(f * n)) < 0.01:
            return round(f * n) / float(n)
    return round(f, 4)


class Piece(object):
    """kind: box, cyl, oct (round that moves: flat sides to lock) or prism. lim: [[lo, hi] x 3] of Lin. axis: of a cylinder / prism. loops: a prism's outline."""

    def __init__(self, kind, lim, mat=0, axis=2, loops=None):
        self.kind, self.lim, self.mat, self.axis, self.loops = kind, lim, mat, axis, loops

    def moving(self):
        return [i for i in range(3) if self.lim[i][0].k or self.lim[i][1].k]

    def size(self, i):
        return self.lim[i][1].v - self.lim[i][0].v


class Record(object):
    """What read() found. params: {driver: value}; inst: the drivers that are instance parameters; types: {name:
    {driver: value}}; ident: {type: identity texts}; info: [(name, data type, group, {type: value})]; frozen: the
    parameters that only move a detail; conns: [dict]; notes."""

    def __init__(self):
        self.name, self.category, self.base_type = u"", None, u""
        self.params, self.inst, self.types, self.ident, self.info, self.conn_at = {}, set(), {}, {}, [], {}
        self.groups, self.conns, self.notes, self.frozen = [], [], [], []


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------
class _Solid(object):
    def __init__(self, s, style):
        self.s, self.style, self.vol = s, style, s.Volume * 1728.0
        pts = [p for e in s.Edges for p in e.Tessellate()]
        self.lo = [min(_c(p, i) for p in pts) * 12.0 for i in range(3)]
        self.hi = [max(_c(p, i) for p in pts) * 12.0 for i in range(3)]
        self.flat = []                                    # (axis, position, area) of the faces square to an axis
        for f in s.Faces:
            if isinstance(f, PlanarFace):
                for i in range(3):
                    if abs(abs(_c(f.FaceNormal, i)) - 1.0) < 1e-4:
                        self.flat.append((i, _c(f.Origin, i) * 12.0, f.Area * 144.0))


def _solids(doc, elem):
    o = Options()
    o.DetailLevel = ViewDetailLevel.Fine
    out = []

    def walk(geo):
        for g in geo:
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid) and g.Volume > 1e-7 and g.Edges.Size:
                gs = doc.GetElement(g.GraphicsStyleId)
                style = (gs.GraphicsStyleCategory.Name if gs is not None else u"").lower()
                try:
                    parts = list(DB.SolidUtils.SplitVolumes(g))           # four legs drawn as one: four pieces
                except Exception:
                    parts = [g]
                out.extend(_Solid(s, style) for s in parts if s.Edges.Size)
    walk(elem.get_Geometry(o) or [])
    return [s for s in out if not any(w in s.style for w in SKIP)]


def connectors(elem):
    """[dict] of a placed family's connectors: at, dir, dom, system, dia (or w, h)."""
    try:
        cs = list(elem.MEPModel.ConnectorManager.Connectors)
    except Exception:
        return []
    out = []
    for c in sorted(cs, key=lambda c: c.Id):
        o = c.CoordinateSystem
        d = dict(at=[_c(o.Origin, i) * 12.0 for i in range(3)], dir=[_c(o.BasisZ, i) for i in range(3)])
        if c.Domain == Domain.DomainPiping:
            d.update(dom="pipe", system=str(c.PipeSystemType), dia=c.Radius * 24.0)
        elif c.Domain == Domain.DomainHvac:
            d.update(dom="duct", system=str(c.DuctSystemType))
            if c.Shape == ConnectorProfileType.Round:
                d["dia"] = c.Radius * 24.0
            else:
                d.update(w=c.Width * 12.0, h=c.Height * 12.0)
        elif c.Domain == Domain.DomainElectrical:
            d.update(dom="power", system=str(c.ElectricalSystemType))
        else:
            continue
        out.append(d)
    return out


class Snap(object):
    """The placed type as it stands now."""

    def __init__(self, doc, inst):
        self.solids, self.conns = _solids(doc, inst), connectors(inst)
        self.lo = [min([s.lo[i] for s in self.solids] or [0.0]) for i in range(3)]
        self.hi = [max([s.hi[i] for s in self.solids] or [0.0]) for i in range(3)]

    def vec(self):
        return self.lo + self.hi


def place(doc, sym):
    """An instance at the origin on the level nearest to it. Inside a transaction."""
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    lv = min(FilteredElementCollector(doc).OfClass(Level), key=lambda l: abs(l.Elevation))
    i = doc.Create.NewFamilyInstance(XYZ(0, 0, lv.Elevation), sym, lv, StructuralType.NonStructural)
    doc.Regenerate()
    return i


def _lengths(sym, inst):
    """[(parameter, on the instance)] of the lengths the user can set."""
    out, seen = [], set()
    for el, on in ((sym, False), (inst, True)):
        for p in el.Parameters:
            d = p.Definition
            if p.IsReadOnly or p.StorageType != StorageType.Double or d.Name in seen or p.Id.Value < 0:
                continue
            if d.GetDataType() == SpecTypeId.Length:
                seen.add(d.Name)
                out.append((d.Name, on))
    return out


def _flex(doc, sym, inst, name, on):
    """(change, Snap) with the parameter a few inches larger, or smaller; None when Revit refuses. Undone after."""
    for step in (STEP, -STEP, STEP / 3.0):
        t = DB.SubTransaction(doc)
        t.Start()
        try:
            p = (inst if on else sym).LookupParameter(name)
            if p.AsDouble() + step * IN >= 0 and p.Set(p.AsDouble() + step * IN):
                doc.Regenerate()
                return step, Snap(doc, inst)
        except Exception:
            pass
        finally:
            t.RollBack()
            doc.Regenerate()
    return None


def max_move(a, b):
    return max([abs(x - y) for x, y in zip(a, b)] or [0.0])


def conn_move(a, b):
    if len(a) != len(b):
        return 999.0
    return max([max_move(x["at"], y["at"]) for x, y in zip(a, b)] or [0.0])


def _colour(doc, s):
    for f in s.s.Faces:
        m = doc.GetElement(f.MaterialElementId)
        if m is not None:
            if m.Transparency > 25:
                return 4
            c = (m.Color.Red, m.Color.Green, m.Color.Blue) if m.Color.IsValid else (192, 196, 200)
            return min(range(4), key=lambda i: sum((x - y) ** 2 for x, y in zip(c, MATS[i][1])))
    return 0


def _prism(s):
    """(axis, outline) when the solid is one outline extruded along an axis, else None."""
    for ax in range(3):
        top = [f for f in s.s.Faces if isinstance(f, PlanarFace) and abs(abs(_c(f.FaceNormal, ax)) - 1.0) < 1e-4
               and abs(_c(f.Origin, ax) * 12.0 - s.hi[ax]) < 1e-3]
        if len(top) == 1 and abs(top[0].Area * 144.0 * (s.hi[ax] - s.lo[ax]) - s.vol) < 0.01 * s.vol:
            loops = [list(l) for l in top[0].GetEdgesAsCurveLoops()]
            if sum(len(l) for l in loops) <= 40:
                return ax, loops
    return None


def _boxes(s, limit, coord):
    """The solid as boxes between its own flat faces: [limits]. coord(axis, position) -> Lin."""
    grid = []
    for i in range(3):
        pos = {}
        for ax, p, area in s.flat:
            if ax == i and s.lo[i] + 0.03 < p < s.hi[i] - 0.03:
                pos.setdefault(round(p * 16), [0.0, p])[0] += area
        inner = sorted(v[1] for v in sorted(pos.values(), key=lambda v: -v[0])[:limit])
        grid.append([s.lo[i]] + inner + [s.hi[i]])
    full, thin, opt = set(), {}, DB.SolidCurveIntersectionOptions()
    for a in range(len(grid[0]) - 1):
        for b in range(len(grid[1]) - 1):
            segs = []
            for fx, fy in ((0.5, 0.5), (0.23, 0.31), (0.77, 0.69)):       # the middle may be a drain hole
                x = grid[0][a] + fx * (grid[0][a + 1] - grid[0][a])
                y = grid[1][b] + fy * (grid[1][b + 1] - grid[1][b])
                hit = s.s.IntersectWithCurve(
                    Line.CreateBound(XYZ(x, y, s.lo[2] - 1.0) * IN, XYZ(x, y, s.hi[2] + 1.0) * IN), opt)
                got = []
                for n in range(hit.SegmentCount):
                    c = hit.GetCurveSegment(n)
                    got.append(sorted((c.GetEndPoint(0).Z * 12.0, c.GetEndPoint(1).Z * 12.0)))
                if sum(v - u for u, v in got) > sum(v - u for u, v in segs):
                    segs = got
            for d in range(len(grid[2]) - 1):
                lo, hi = grid[2][d], grid[2][d + 1]
                if sum(max(0.0, min(hi, v) - max(lo, u)) for u, v in segs) > 0.5 * (hi - lo):
                    full.add((a, b, d))
            for u, v in segs:                                             # a sloped sheet fills no cell: as a flat plate
                if v - u > 0.02 and not any((a, b, d) in full and grid[2][d] < v and grid[2][d + 1] > u
                                            for d in range(len(grid[2]) - 1)):
                    thin.setdefault(b, []).append([a, a, b, b, u, v])

    def cells(p, q):
        return [(i, j, k) for i in range(p[0], q[0] + 1) for j in range(p[1], q[1] + 1) for k in range(p[2], q[2] + 1)]
    out = []
    while full:
        c0 = min(full)
        c1 = list(c0)
        for ax in range(3):
            while True:                                       # grow while the next layer is full
                p, q = list(c0), list(c1)
                p[ax] = q[ax] = c1[ax] + 1
                if not all(c in full for c in cells(p, q)):
                    break
                c1[ax] += 1
        full -= set(cells(c0, c1))
        out.append([[coord(i, grid[i][c0[i]]), coord(i, grid[i][c1[i] + 1])] for i in range(3)])
    plates = []
    for b in sorted(thin):
        row = []
        for p in sorted(thin[b]):                                         # along the row, then row to row
            m = [q for q in row if q[1] == p[0] - 1 and abs(q[4] - p[4]) < 1.0]
            if m:
                m[0][1] = p[1]
            else:
                row.append(p)
        for p in row:
            m = [q for q in plates if q[3] == p[2] - 1 and q[:2] == p[:2] and abs(q[4] - p[4]) < 1.0]
            if m:
                m[0][3] = p[3]
            else:
                plates.append(p)
    for a0, a1, b0, b1, u, v in plates:
        lo = coord(2, u)
        out.append([[coord(0, grid[0][a0]), coord(0, grid[0][a1 + 1])], [coord(1, grid[1][b0]), coord(1, grid[1][b1 + 1])],
                    [lo, Lin(v, lo.k)]])
    return out


def _slim(lim, fill):
    """A leg as one square bar: as thick as its volume says, not as its widest collar."""
    d = [b.v - a.v for a, b in lim]
    ax = d.index(max(d))
    if d[ax] < 4 * max(d[i] for i in range(3) if i != ax):
        return lim
    f = (1.0 - math.sqrt(max(fill, 0.1))) / 2.0
    return [lim[i] if i == ax else [Lin(lim[i][0].v + f * d[i], lim[i][0].k), Lin(lim[i][1].v - f * d[i], lim[i][1].k)]
            for i in range(3)]


def _cells(s, coord):
    """A shape without flat faces as a few boxes: its surface sorted in cells of a 4 x 4 x 4 grid."""
    cell = {}
    for f in s.s.Faces:
        m = f.Triangulate(0.5)
        for n in range(m.NumTriangles):
            q = [m.get_Triangle(n).get_Vertex(j) for j in range(3)]
            p = [[_c(v, i) * 12.0 for i in range(3)] for v in q]
            p += [[(p[a][i] + p[b][i]) / 2.0 for i in range(3)] for a, b in ((0, 1), (1, 2), (2, 0))]
            for v in p:
                k = tuple(min(3, int(4 * (v[i] - s.lo[i]) / max(1e-6, s.hi[i] - s.lo[i]))) for i in range(3))
                cell.setdefault(k, []).append(v)
    out = []
    for vs in cell.values():
        lim = [(min(v[i] for v in vs), max(v[i] for v in vs)) for i in range(3)]
        if min(b - a for a, b in lim) > 0.1:
            out.append([[coord(i, lim[i][0]), coord(i, lim[i][1])] for i in range(3)])
    return out


def _pieces(doc, s, moved):
    """[Piece] for one solid. moved: {driver: (change, the same solid with it changed)}."""
    def lin(v, get):
        return Lin(v, dict((p, snap((get(t) - v) / st)) for p, (st, t) in moved.items() if abs(get(t) - v) > 0.01))

    lim = [[lin(s.lo[i], lambda t: t.lo[i]), lin(s.hi[i], lambda t: t.hi[i])] for i in range(3)]
    same = all(len(t.flat) == len(s.flat) for _s, t in moved.values())

    def coord(i, p):
        for e, v in ((0, s.lo[i]), (1, s.hi[i])):
            if abs(p - v) < 0.01:
                return lim[i][e]
        for n, (ax, q, _a) in enumerate(s.flat):
            if same and ax == i and abs(q - p) < 1e-6:
                return lin(q, lambda t: t.flat[n][1])
        f = (p - s.lo[i]) / max(1e-6, s.hi[i] - s.lo[i])      # faces came out otherwise: in proportion
        return Lin(p, dict((k, (1 - f) * lim[i][0].k.get(k, 0.0) + f * lim[i][1].k.get(k, 0.0))
                           for k in set(lim[i][0].k) | set(lim[i][1].k)))

    d = [s.hi[i] - s.lo[i] for i in range(3)]
    mat, fill = _colour(doc, s), s.vol / max(1e-6, d[0] * d[1] * d[2])
    if fill > 0.9:
        return [Piece("box", lim, mat)]
    if 0.70 < fill < 0.82 and any(isinstance(f, CylindricalFace) for f in s.s.Faces):
        for ax in range(3):
            a, b = [i for i in range(3) if i != ax]
            if abs(d[a] - d[b]) < 0.03 * max(d[a], d[b]):
                if not (lim[a][0].k or lim[a][1].k or lim[b][0].k or lim[b][1].k):
                    return [Piece("cyl", lim, mat, ax)]
                return [Piece("oct", lim, mat, ax)]
    if max(d) > 4 * sorted(d)[1] and sorted(d)[1] < 3.0 and max(d) > 12 and fill > 0.25:
        rnd = any(isinstance(f, CylindricalFace) for f in s.s.Faces)
        return [Piece("oct" if rnd else "box", _slim(lim, fill / (0.83 if rnd else 1.0)), mat, d.index(max(d)))]
    pr = _prism(s)
    if pr is not None and not [i for i in range(3) if i != pr[0] and (lim[i][0].k or lim[i][1].k)]:
        return [Piece("prism", lim, mat, pr[0], pr[1])]
    got = _boxes(s, 16, coord)
    vol = sum((l[0][1].v - l[0][0].v) * (l[1][1].v - l[1][0].v) * (l[2][1].v - l[2][0].v) for l in got)
    if not 0.4 * s.vol < vol < 3.0 * s.vol:
        got = _cells(s, coord)                                # bent tube, cast shape
    if not got or (len(got) > 24 and fill > 0.45):
        return [Piece("box", _slim(lim, fill), mat)] if fill > 0.2 or max(d) < 5 else []

    def face(l):
        a = sorted(l[i][1].v - l[i][0].v for i in range(3))
        return -a[1] * a[2]
    got.sort(key=face)                                        # a thin bottom shows more than a thick bar
    got = got[:24]
    for i in range(3):                                        # a rounded or thin edge lost: stretch the nearest box to it
        for e in (0, 1):
            near = min(got, key=lambda l: abs(l[i][e].v - lim[i][e].v))
            if 0.01 < abs(near[i][e].v - lim[i][e].v) < 3.0:
                near[i][e] = lim[i][e]
    return [Piece("box", l, mat) for l in got]


def _inside(a, b):
    return all(b.lim[i][0].v - 0.02 <= a.lim[i][0].v and a.lim[i][1].v <= b.lim[i][1].v + 0.02 for i in range(3))


def tidy(pieces):
    """Without what is too small to see or hidden in a box, the largest first."""
    out = []
    ps = [p for p in pieces if max(p.size(i) for i in range(3)) >= SMALL and min(p.size(i) for i in range(3)) > 0.02]
    ps.sort(key=lambda p: -p.size(0) * p.size(1) * p.size(2))
    for p in ps:
        if not any(b.kind == "box" and _inside(p, b) for b in out):
            out.append(p)
    out.sort(key=lambda p: -sorted(p.size(i) for i in range(3))[1] * max(p.size(i) for i in range(3)))
    return out[:MAX_PIECES]


def _share(pieces):
    """Edges that move alike and lie within 1/4 in. of each other become one value: fewer formulas and planes."""
    for i in range(3):
        seen = []
        for p in pieces:
            for e in (0, 1):
                l, o = p.lim[i][e], p.lim[i][1 - e]
                if not l.k:
                    continue
                m = [m for m in seen if m.key[1] == l.key[1] and abs(m.v - l.v) < 0.3]
                if not m:
                    seen.append(l)
                elif (o.v - m[0].v if e == 0 else m[0].v - o.v) > 0.05:
                    p.lim[i][e] = m[0]


def electrical(fdoc, conns):
    """Volts, poles and load of the power connectors, from the vendor's family document."""
    ces = [c for c in FilteredElementCollector(fdoc).OfClass(ConnectorElement) if c.Domain == Domain.DomainElectrical]
    for c in conns:
        if c["dom"] == "power" and ces:
            ce = min(ces, key=lambda e: sum((_c(e.Origin, i) * 12.0 - c["at"][i]) ** 2 for i in range(3)))
            c["elec"] = []
            for b in ELEC:
                p = ce.get_Parameter(b)
                if p is not None and p.HasValue:
                    c["elec"].append((b, p.AsInteger() if p.StorageType == StorageType.Integer else p.AsDouble()))


def _info(sym, rec):
    """Data parameters worth keeping, those with a value: [(name, data type, group, value)]."""
    out = []
    for p in sym.Parameters:
        d = p.Definition
        if p.Id.Value < 0 or d.Name in rec.params or not p.HasValue or d.GetDataType() == SpecTypeId.Length:
            continue
        if p.StorageType == StorageType.String and p.AsString():
            out.append((d.Name, d.GetDataType(), d.GetGroupTypeId(), p.AsString()))
        elif p.StorageType == StorageType.Double and abs(p.AsDouble()) > 1e-9:
            out.append((d.Name, d.GetDataType(), d.GetGroupTypeId(), p.AsDouble()))
    return out


def _value(el, name):
    return el.LookupParameter(name).AsDouble() * 12.0


# ---------------------------------------------------------------------------
# Which parameters, which variants
# ---------------------------------------------------------------------------
def _drivers(doc, sym, inst, base, found):
    """(the parameters worth keeping, those that set the overall size): the one that sizes each axis best, and every type
    parameter whose value differs between the vendor's types - the types are why a family has parameters."""
    main, keep = set(), set()
    size = [base.hi[i] - base.lo[i] for i in range(3)]
    grow = dict((n, [abs(s.hi[i] - s.lo[i] - size[i]) / abs(st) for i in range(3)]) for n, _on, st, s in found)
    for i in range(3):
        best = sorted((abs(_value(inst if on else sym, n) - size[i]) > 0.13, -round(grow[n][i], 2),     # it IS the size
                       sum(1 for g in grow[n] if g > 0.05), on, len(n), n)
                      for n, on, _st, _s in found if grow[n][i] > 0.5)
        if best:
            main.add(best[0][-1])
    syms = [doc.GetElement(i) for i in sym.Family.GetFamilySymbolIds()]
    for n, on, _st, _s in found:
        if not on and len(set(round(y.LookupParameter(n).AsDouble(), 4) for y in syms)) > 1:
            keep.add(n)
    return keep | main, main


def _found(doc, sym, inst, base, names, notes):
    """[(name, on the instance, change, Snap)] of the parameters that move something; names: only these."""
    out = []
    for name, on in _lengths(sym, inst):
        if names is not None and name not in names:
            continue
        got = _flex(doc, sym, inst, name, on)
        if got is None:
            continue
        step, s = got
        if max_move(base.vec(), s.vec()) < 0.05 and conn_move(base.conns, s.conns) < 0.05 and \
                len(s.solids) == len(base.solids) and \
                not any(max_move(a.lo + a.hi, b.lo + b.hi) > 0.05 for a, b in zip(base.solids, s.solids)):
            continue
        if len(s.solids) != len(base.solids):
            if notes is not None:
                notes.append(u"{0} adds or removes parts: each size is a variant".format(name))
            continue
        out.append((name, on, step, s))
    return out


def _bound(base, found, i, e):
    """Lin of the overall size's side e (0 low, 1 high) on axis i."""
    get = (lambda s: s.lo[i]) if e == 0 else (lambda s: s.hi[i])
    v = get(base)
    return Lin(v, dict((n, snap((get(s) - v) / st)) for n, _on, st, s in found if abs(get(s) - v) > 0.01))


def _reach(pieces, base, found):
    """Stretch the outermost pieces to the overall size where a small part (a foot, a rolled edge) was left out."""
    for i in range(3):
        for e in (0, 1):
            l = _bound(base, found, i, e)
            near = (min if e == 0 else max)(p.lim[i][e].v for p in pieces)
            if 0.01 < abs(near - l.v) < 2.5:
                for p in pieces:
                    if abs(p.lim[i][e].v - near) < 0.05 and (p.kind == "box" or p.axis == i):
                        p.lim[i][e] = l


class Group(object):
    """One variant: pieces read from one type, and the types it is right for."""

    def __init__(self, pieces, ref):
        self.pieces, self.ref, self.types = pieces, ref, []


def _group(doc, base, found):
    """The pieces of the placed type. REF must hold its driver values."""
    moved = [{} for _s in base.solids]
    for name, _on, step, s in found:
        for m, a in zip(moved, s.solids):
            m[name] = (step, a)
    pieces = tidy([p for s, m in zip(base.solids, moved) for p in _pieces(doc, s, m)])
    _reach(pieces, base, found)
    _share(pieces)
    return pieces


def _fits(pieces, vals, now):
    """True when these pieces give the type's overall size and keep a thickness."""
    lo = [min(p.lim[i][0].at(vals) for p in pieces) for i in range(3)]
    hi = [max(p.lim[i][1].at(vals) for p in pieces) for i in range(3)]
    if max_move(lo + hi, now.vec()) > 0.55:
        return False
    return all(p.lim[i][1].at(vals) - p.lim[i][0].at(vals) > 0.02 for p in pieces for i in range(3))


# ---------------------------------------------------------------------------
# Connectors: one per system, where it is roughed in
# ---------------------------------------------------------------------------
def simple_connectors(base, found, notes):
    """The vendor's connectors as one per system: drains down where they drop, ducts up on top, the rest out of the back
    at the vendor's spread and height. [dict] with pos (Lin x 3), dir, dom, system, dia, at (vendor point, for the
    electrical data)."""
    if not base.conns:
        return []
    flexed = [(n, st, s) for n, _on, st, s in found if len(s.conns) == len(base.conns)]

    def lin(c_i, i):
        v = base.conns[c_i]["at"][i]
        return Lin(v, dict((n, snap((s.conns[c_i]["at"][i] - v) / st)) for n, st, s in flexed
                           if abs(s.conns[c_i]["at"][i] - v) > 0.01))

    def mean(ls):
        out = Lin(sum(l.v for l in ls) / len(ls))
        ks = set(p for l in ls for p in l.k)
        return Lin(out.v, dict((p, sum(l.k.get(p, 0.0) for l in ls) / len(ls)) for p in ks))

    def inside(l, i, inset=1.0):
        v = min(max(l.v, base.lo[i] + inset), base.hi[i] - inset)
        return l if abs(v - l.v) < 1e-6 else Lin(v, l.k)

    ys = [c["at"][1] for c in base.conns]
    back = 1 if abs(base.hi[1] - sum(ys) / len(ys)) <= abs(sum(ys) / len(ys) - base.lo[1]) else 0
    by = {}
    for n, c in enumerate(base.conns):
        by.setdefault((c["dom"], c["system"]), []).append(n)
    out = []
    for (dom, system), ns in sorted(by.items()):
        cs = [base.conns[n] for n in ns]
        down = sum(1 for c in cs if c["dir"][2] < -0.5) * 2 > len(cs)
        up = dom == "duct" and sum(1 for c in cs if c["dir"][2] > 0.5) * 2 > len(cs)
        x, y, z = [mean([lin(n, i) for n in ns]) for i in range(3)]
        if down:
            pos, d = [inside(x, 0), inside(y, 1), Lin(min(c["at"][2] for c in cs), z.k)], [0, 0, -1]
            pos[2] = min((lin(n, 2) for n in ns), key=lambda l: l.v)
        elif up:
            pos, d = [inside(x, 0), inside(y, 1), _bound(base, found, 2, 1)], [0, 0, 1]
        else:
            pos, d = [inside(x, 0), _bound(base, found, 1, back), inside(z, 2)], [0, 1 if back else -1, 0]
        big = max(cs, key=lambda c: (c.get("dia") or 0) + (c.get("w") or 0) * (c.get("h") or 0))
        c = dict(dom=dom, system=system, pos=pos, dir=d, dia=big.get("dia"), w=big.get("w"), h=big.get("h"), at=big["at"])
        out.append(c)
        if len(cs) > 1:
            notes.append(u"{0} {1} connectors made one".format(len(cs), system))
    return out


# ---------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------
MAX_VARIANTS = 8


def read(doc, sym):
    """Record of the family, all its types. Places and changes one, then rolls back."""
    rec, fam = Record(), sym.Family
    rec.name, rec.category, rec.base_type = fam.Name, fam.FamilyCategory.BuiltInCategory, name_of(sym)
    t = Transaction(doc, "Read family")
    t.Start()
    try:
        inst = place(doc, sym)
        base = Snap(doc, inst)
        if not base.solids:
            raise Exception(u"{0} has no solid geometry to read.".format(rec.name))
        found = _found(doc, sym, inst, base, None, rec.notes)
        keep, main = _drivers(doc, sym, inst, base, found)
        found = [f for f in found if f[0] in keep]
        rec.frozen = sorted(n for n, _on in _lengths(sym, inst) if n not in keep)
        for name, on, _st, _s in found:
            rec.params[name] = _value(inst if on else sym, name)
            if on:
                rec.inst.add(name)
        REF[0] = dict(rec.params)
        rec.groups = [Group(_group(doc, base, found), dict(rec.params))]
        rec.conns = simple_connectors(base, found, rec.notes)
        _types(doc, fam, inst, rec)
        for p in [p for p in rec.params if p not in main]:             # tells no types apart
            if len(set(round(v[p], 2) for v in rec.types.values())) < 2:
                _freeze(rec, p)
        _conn_params(rec)
    finally:
        REF[0] = {}
        t.RollBack()
    return rec


def _types(doc, fam, inst, rec):
    """Every type: on the variant whose pieces give it right, else on a new variant read from it."""
    info = {}
    for sid in sorted(fam.GetFamilySymbolIds(), key=lambda i: i != inst.GetTypeId()):
        s = doc.GetElement(sid)
        n = name_of(s)
        if not s.IsActive:
            s.Activate()
        if inst.GetTypeId() != sid:
            inst.ChangeTypeId(sid)
        doc.Regenerate()
        vals = dict((p, _value(inst if p in rec.inst else s, p)) for p in rec.params)
        now = Snap(doc, inst)
        g = [g for g in rec.groups if _fits(g.pieces, vals, now)]
        if not g and len(rec.groups) < MAX_VARIANTS:
            REF[0] = dict(vals)
            new = Group(_group(doc, now, _found(doc, s, inst, now, set(rec.params), None)), dict(vals))
            REF[0] = dict(rec.params)
            if _fits(new.pieces, vals, now):
                rec.groups.append(new)
                g = [new]
        if not g:
            rec.notes.append(u"type {0}: no variant gives its shape; drawn as the nearest".format(n))
            g = [min(rec.groups, key=lambda x: max_move(now.vec(), predict(x.pieces, vals)))]
        g[0].types.append(n)
        rec.types[n] = vals
        rec.conn_at[n] = [[l.v for l in c["pos"]] + [c["system"]] for c in simple_connectors(now, [], [])]
        rec.ident[n] = [s.get_Parameter(b).AsString() if s.get_Parameter(b) is not None else None for b in IDENTITY]
        for nm, dt, gr, v in _info(s, rec):
            info.setdefault(nm, (dt, gr, {}))[2][n] = v
    rec.info = [(n, dt, gr, v) for n, (dt, gr, v) in sorted(info.items())]


def _conn_params(rec):
    """A connector the types move otherwise than the parameters say gets its own location parameter, per type."""
    systems = [c["system"] for c in rec.conns]
    for n, at in rec.conn_at.items():
        if [a[3] for a in at] != systems:
            rec.notes.append(u"type {0} has other connectors; drawn with those of {1}".format(n, rec.base_type))
            rec.conn_at[n] = None
    for c in rec.conns:
        for i in range(3):
            l, j = c["pos"][i], systems.index(c["system"])
            got = dict((n, at[j][i]) for n, at in rec.conn_at.items() if at is not None)
            if all(abs(l.at(rec.types[n]) - v) < 0.3 for n, v in got.items()):
                continue
            name = u"ODI {0} {1}".format(c["system"], "XYZ"[i])
            rec.params[name] = got.get(rec.base_type, l.v)
            for n, v in rec.types.items():
                v[name] = got.get(n, l.at(v))
            c["pos"][i] = Lin(rec.params[name], {name: 1.0})
            c["pos"][i].c = 0.0


def _freeze(rec, p):
    """Take the parameter out: what it moved stays where it is at the base type."""
    for l in all_lins(rec):
        if p in l.k:
            l.c += l.k.pop(p) * rec.params[p]
    rec.params.pop(p)
    rec.frozen.append(p)
    for v in rec.types.values():
        v.pop(p)


def all_lins(rec):
    seen, out = set(), []
    for l in [l for g in rec.groups for q in g.pieces for pair in q.lim for l in pair] + \
            [l for c in rec.conns for l in c["pos"]]:
        if id(l) not in seen:
            seen.add(id(l))
            out.append(l)
    return out


def predict(pieces, vals):
    """Overall bounds of the pieces at these driver values."""
    return [min(p.lim[i][0].at(vals) for p in pieces) for i in range(3)] + \
           [max(p.lim[i][1].at(vals) for p in pieces) for i in range(3)]


def merged(rec):
    """[(Piece, set of variant numbers)]: a piece alike in several variants once."""
    out, at = [], {}
    for n, g in enumerate(rec.groups):
        for p in g.pieces:
            k = (p.kind, p.axis, tuple(l.key for pair in p.lim for l in pair))
            if p.kind != "prism" and k in at:
                out[at[k]][1].add(n)
            else:
                at[k] = len(out)
                out.append((p, set([n])))
    return out


# ---------------------------------------------------------------------------
# Building
# ---------------------------------------------------------------------------
class _Builder(object):
    def __init__(self, fdoc, rec):
        self.d, self.rec, self.fm = fdoc, rec, fdoc.FamilyManager
        self.P, self.F, self.planes, self.mats, self.n, self.vis, self.edge = {}, {}, {}, {}, 0, {}, {}
        self.sp = [SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(a, XYZ.Zero)) for a in AX]
        views = [v for v in FilteredElementCollector(fdoc).OfClass(DB.View) if not v.IsTemplate]
        self.views = [[v for v in views if v.ViewType == ViewType.FloorPlan][0]] * 2 + \
            [[v for v in views if v.ViewType == ViewType.Elevation and v.ViewDirection.IsAlmostEqualTo(-XYZ.BasisY)][0]]
        self.level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        self.vals = list(rec.types.values()) or [rec.params]

    def attempt(self, fn, what):
        """fn() or nothing at all of it, with a note."""
        st, had = DB.SubTransaction(self.d), (dict(self.F), dict(self.planes), dict(self.mats), dict(self.vis), dict(self.edge))
        st.Start()
        try:
            fn()
            st.Commit()
        except Exception as ex:
            st.RollBack()
            self.F, self.planes, self.mats, self.vis, self.edge = had
            self.rec.notes.append(u"{0}: {1}".format(what, _short(ex)))

    def param(self, l):
        """The family parameter holding this value (made once per value)."""
        if len(l.k) == 1 and abs(list(l.k.values())[0] - 1.0) < 1e-4 and abs(l.c) < 1e-3:
            return self.P[list(l.k)[0]]
        if l.key not in self.F:
            self.n += 1
            p = self.fm.AddParameter(u"odi_{0}".format(self.n), GroupTypeId.Constraints, SpecTypeId.Length,
                                     any(n in self.rec.inst for n in l.k))
            self.fm.Set(p, l.v * IN)                                      # the formula comes last: see formulas()
            self.F[l.key] = p, l
        return self.F[l.key][0]

    def formulas(self):
        """After everything is labelled: Revit refuses a label whose formula is a hair off the drawn length."""
        for p, l in self.F.values():
            self.fm.SetFormula(p, l.formula())

    def material(self, i):
        if i not in self.mats:
            n, rgb, tr = MATS[i]
            m = self.d.GetElement(Material.Create(self.d, n))
            m.Color, m.Transparency = DB.Color(*rgb), tr
            self.mats[i] = m.Id
        return self.mats[i]

    def centre(self, axis):
        if axis == 2:
            return self.level.GetPlaneReference()
        return [rp for rp in FilteredElementCollector(self.d).OfClass(ReferencePlane)
                if abs(abs(_c(rp.Normal, axis)) - 1.0) < 1e-6 and abs(_c(rp.BubbleEnd, axis)) < 1e-6][0].GetReference()

    def _apart(self, l, a):
        """True when edge l stays on one side of anchor a (a Lin, None: the centre) for every type."""
        d = (lambda v: l.at(v)) if a is None else (lambda v: l.at(v) - a.at(v))
        s = d(REF[0])
        return abs(s) > 0.05 and all(d(v) * s > 0.0025 for v in self.vals)

    def anchor(self, axis, l, also=()):
        """What to dimension the edge from: (None, None) the centre; (plane, Lin) another edge's plane; False: nothing."""
        if self._apart(l, None):
            return None, None
        for k, rp in sorted(self.planes.items()):
            if k[0] == axis and self._apart(l, self.edge[k]):
                return rp, self.edge[k]
        for a in also:
            if a is not l and self._apart(l, a) and self._apart(a, None):
                return "later", a
        return False

    def lockable(self, axis, l, also=()):
        """Cost of a plane for this edge: 0 when there is one, 1 for a new one, None when it cannot be dimensioned."""
        if (axis,) + l.key in self.planes:
            return 0
        return None if self.anchor(axis, l, also) is False else 1

    def plane(self, axis, l):
        """Reference plane of a moving edge, dimensioned from the centre plane (the level for heights)."""
        k = (axis,) + l.key
        if k not in self.planes:
            got = self.anchor(axis, l)
            if got is False or got[0] == "later":
                raise Exception("an edge that crosses the middle")
            rp0, a = got
            v, o, view = l.v * IN, 8.0 + 0.5 * len(self.planes), self.views[axis]
            if axis == 2:
                rp = self.d.FamilyCreate.NewReferencePlane(XYZ(-6, 0, v), XYZ(6, 0, v), XYZ.BasisY, view)
                ln = Line.CreateBound(XYZ(o, 0, -10), XYZ(o, 0, 10))
            elif axis == 0:
                rp = self.d.FamilyCreate.NewReferencePlane(XYZ(v, -6, 0), XYZ(v, 6, 0), XYZ.BasisZ, view)
                ln = Line.CreateBound(XYZ(-10, o, 0), XYZ(10, o, 0))
            else:
                rp = self.d.FamilyCreate.NewReferencePlane(XYZ(-6, v, 0), XYZ(6, v, 0), XYZ.BasisZ, view)
                ln = Line.CreateBound(XYZ(o, -10, 0), XYZ(o, 10, 0))
            self.d.Regenerate()
            refs = ReferenceArray()
            refs.Append(self.centre(axis) if rp0 is None else rp0.GetReference())
            refs.Append(rp.GetReference())
            d = l if a is None else Lin(l.v - a.v, dict((p, l.k.get(p, 0.0) - a.k.get(p, 0.0)) for p in set(l.k) | set(a.k)))
            self.d.FamilyCreate.NewDimension(view, ln, refs).FamilyLabel = self.param(
                d if d.v > 0 else Lin(-d.v, dict((p, -f) for p, f in d.k.items())))
            self.planes[k], self.edge[k] = rp, l
        return self.planes[k]

    def lock(self, ext, axis, l):
        rp, o = self.plane(axis, l), Options()
        o.ComputeReferences, o.View = True, self.views[axis]
        for g in ext.get_Geometry(o):
            for f in (g.Faces if isinstance(g, Solid) else []):
                if isinstance(f, PlanarFace) and abs(abs(_c(f.FaceNormal, axis)) - 1.0) < 1e-6 and \
                        abs(_c(f.Origin, axis) * 12.0 - l.v) < 1e-3:
                    self.d.FamilyCreate.NewAlignment(self.views[axis], rp.GetReference(), f.Reference).IsLocked = True
                    self.d.Regenerate()
                    return
        raise Exception("no face to lock")

    def along(self, p):
        """The axis to extrude along: the one that needs the fewest new reference planes."""
        mv = p.moving()
        best = None
        for ax in ([p.axis] if p.kind != "box" else [2, 0, 1]):
            cost = 0
            for i in mv:
                for l in (p.lim[i] if i != ax else ()):
                    if l.k:
                        c = self.lockable(i, l, p.lim[i])
                        cost = None if c is None or cost is None else cost + c
            if cost is not None and (best is None or cost < best[0]):
                best = cost, ax
        if best is None:
            raise Exception("no way to stretch it without crossing the middle")
        return best[1]

    def outline(self, p, ax):
        """The piece's outline on the plane through the origin, across its axis."""
        u, v = [(1, 2), (2, 0), (0, 1)][ax]
        prof = CurveArrArray()
        if p.kind == "prism":
            loops = []
            for l in p.loops:
                back = Transform.CreateTranslation(AX[ax] * -_c(l[0].GetEndPoint(0), ax))
                loops.append([c.CreateTransformed(back) for c in l])
        elif p.kind == "cyl":
            c = AX[u] * ((p.lim[u][0].v + p.lim[u][1].v) * IN / 2.0) + AX[v] * ((p.lim[v][0].v + p.lim[v][1].v) * IN / 2.0)
            loops = [[DB.Arc.Create(c, p.size(u) * IN / 2.0, a, a + math.pi, AX[u], AX[v]) for a in (0.0, math.pi)]]
        else:
            q = [(p.lim[u][a].v, p.lim[v][b].v) for a, b in ((0, 0), (1, 0), (1, 1), (0, 1))]
            if p.kind == "oct":                                # round, with flat sides to lock to the planes
                cu, cv = [p.size(u) * (1 - 1 / math.sqrt(2)) / 2.0, p.size(v) * (1 - 1 / math.sqrt(2)) / 2.0]
                (u0, v0), (u1, v1) = q[0], q[2]
                q = [(u0 + cu, v0), (u1 - cu, v0), (u1, v0 + cv), (u1, v1 - cv), (u1 - cu, v1), (u0 + cu, v1),
                     (u0, v1 - cv), (u0, v0 + cv)]
            q = [AX[u] * (a * IN) + AX[v] * (b * IN) for a, b in q]
            loops = [[Line.CreateBound(q[i], q[(i + 1) % len(q)]) for i in range(len(q))]]
        for l in loops:
            arr = CurveArray()
            for c in l:
                arr.Append(c)
            prof.Append(arr)
        return prof

    def piece(self, p, shown=None):
        mv, ax = p.moving(), self.along(p)
        lo, hi = p.lim[ax]
        ext = self.d.FamilyCreate.NewExtrusion(True, self.outline(p, ax), self.sp[ax], (hi.v - lo.v) * IN)
        e, s = [ext.get_Parameter(b) for b in (BuiltInParameter.EXTRUSION_END_PARAM, BuiltInParameter.EXTRUSION_START_PARAM)]
        e.Set(max(hi.v * IN, e.AsDouble(), lo.v * IN) + 1.0)
        s.Set(lo.v * IN)
        e.Set(hi.v * IN)
        self.d.Regenerate()
        for i in mv:                                          # those measured from the centre first, then from them
            for l in sorted((l for l in (p.lim[i] if i != ax else ()) if l.k), key=lambda l: self.anchor(i, l) is False):
                self.lock(ext, i, l)
        for q, l in ((e, hi), (s, lo)):
            if l.k:
                self.fm.AssociateElementParameterToFamilyParameter(q, self.param(l))
        ext.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(self.material(p.mat))
        if shown is not None:
            self.fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.IS_VISIBLE_PARAM),
                                                               self.shown(shown))
        return ext

    def shown(self, groups):
        """Yes/No parameter: on for the types of these variants."""
        k = tuple(sorted(groups))
        if k not in self.vis:
            if len(k) == 1:
                self.vis[k] = self.fm.AddParameter(u"ODI Variant {0}".format(k[0] + 1), GroupTypeId.Visibility,
                                                   SpecTypeId.Boolean.YesNo, False)
            else:
                p = self.fm.AddParameter(u"odi_show_{0}".format(len(self.vis) + 1), GroupTypeId.Visibility,
                                         SpecTypeId.Boolean.YesNo, False)
                f = u"[ODI Variant {0}]".format(k[0] + 1)
                for g in k[1:]:
                    self.shown([g])
                    f = u"or({0}, [ODI Variant {1}])".format(f, g + 1)
                self.shown([k[0]])
                self.later = getattr(self, "later", []) + [(p, f)]
                self.vis[k] = p
        return self.vis[k]

    def connector(self, c):
        """On the end of a small stub that stops where the connector goes."""
        i = max(range(3), key=lambda n: abs(c["dir"][n]))
        out = 1.0 if c["dir"][i] > 0 else -1.0
        r = 0.25
        lim = []
        for n in range(3):
            a, b = ((-r, 0.0) if out > 0 else (0.0, r)) if n == i else (-r, r)
            lim.append([Lin(c["pos"][n].v + a, c["pos"][n].k), Lin(c["pos"][n].v + b, c["pos"][n].k)])
        ext, o = self.piece(Piece("box", lim, 0, i)), Options()
        self.d.Regenerate()
        o.ComputeReferences = True
        ref = [f.Reference for g in ext.get_Geometry(o) if isinstance(g, Solid) for f in g.Faces
               if isinstance(f, PlanarFace) and _c(f.FaceNormal, i) * out > 0.99][0]
        if c["dom"] == "pipe":
            ce = ConnectorElement.CreatePipeConnector(self.d, getattr(PipeSystemType, c["system"]), ref)
        elif c["dom"] == "duct":
            ce = ConnectorElement.CreateDuctConnector(
                self.d, getattr(DuctSystemType, c["system"]),
                ConnectorProfileType.Round if c.get("dia") else ConnectorProfileType.Rectangular, ref)
        else:
            ce = ConnectorElement.CreateElectricalConnector(self.d, getattr(ElectricalSystemType, c["system"]), ref)
        sizes = ((BuiltInParameter.CONNECTOR_RADIUS, (c.get("dia") or 0.0) * IN / 2.0),
                 (BuiltInParameter.CONNECTOR_DIAMETER, (c.get("dia") or 0.0) * IN),
                 (BuiltInParameter.CONNECTOR_WIDTH, (c.get("w") or 0.0) * IN),
                 (BuiltInParameter.CONNECTOR_HEIGHT, (c.get("h") or 0.0) * IN))
        for b, v in list(sizes) + list(c.get("elec") or ()):
            q = ce.get_Parameter(b)
            if v and q is not None and not q.IsReadOnly:
                q.Set(v)


class _Unjoin(DB.IFailuresPreprocessor):
    """Takes Revit's own fix where pieces that touch were joined and then move apart."""

    def PreprocessFailures(self, fa):
        fixed = False
        for f in list(fa.GetFailureMessages()):
            if f.GetSeverity() == DB.FailureSeverity.Warning:
                fa.DeleteWarning(f)
            elif f.HasResolutionOfType(DB.FailureResolutionType.DetachElements):
                f.SetCurrentResolutionType(DB.FailureResolutionType.DetachElements)
                fa.ResolveFailure(f)
                fixed = True
        return DB.FailureProcessingResult.ProceedWithCommit if fixed else DB.FailureProcessingResult.Continue


def build(app, rec, template):
    """New family document (unsaved) from the record. rec.notes gets what could not be made."""
    REF[0] = dict(rec.params)
    for l in all_lins(rec):                                    # drawn at the base type
        l.v = l.at(rec.params)
    fdoc = app.NewFamilyDocument(template)
    t = Transaction(fdoc, "Rebuild family")
    try:
        t.Start()
        o = t.GetFailureHandlingOptions()
        o.SetFailuresPreprocessor(_Unjoin())
        t.SetFailureHandlingOptions(o)
        fdoc.OwnerFamily.FamilyCategory = DB.Category.GetCategory(fdoc, rec.category)
        b = _Builder(fdoc, rec)
        fm = b.fm
        fm.NewType(rec.base_type)
        for n in sorted(rec.params):
            b.P[n] = fm.get_Parameter(n) or fm.AddParameter(n, GroupTypeId.Geometry, SpecTypeId.Length, n in rec.inst)
            fm.Set(b.P[n], rec.params[n] * IN)
        many = len(rec.groups) > 1
        for p, gs in merged(rec):
            shown = gs if many and len(gs) < len(rec.groups) else None
            b.attempt(lambda: b.piece(p, shown), u"a {0} was left out".format(p.kind))
        for c in rec.conns:
            b.attempt(lambda: b.connector(c), u"the {0} connector was not made".format(c["system"]))
        b.formulas()
        for p, f in getattr(b, "later", []):
            fm.SetFormula(p, f)
        info = {}
        for n, dt, gr, _v in rec.info:
            def add():
                info[n] = fm.get_Parameter(n) or fm.AddParameter(n, gr, dt, False)
            b.attempt(add, u"{0} was not copied".format(n))
        for n in sorted(rec.types, key=lambda x: (x != rec.base_type, x)):
            if n != rec.base_type:
                fm.NewType(n)
            for p in rec.params:
                fm.Set(b.P[p], rec.types[n][p] * IN)
            for g, grp in enumerate(rec.groups):
                q = b.vis.get((g,))
                if q is not None:
                    fm.Set(q, 1 if n in grp.types else 0)
            for q, v in zip(IDENTITY, rec.ident[n]):
                if v and fm.get_Parameter(q) is not None:
                    fm.Set(fm.get_Parameter(q), v)
            for k, _dt, _gr, vals in rec.info:
                if n in vals and k in info and not info[k].IsDeterminedByFormula:
                    fm.Set(info[k], vals[n])
        fm.CurrentType = [x for x in fm.Types if x.Name == rec.base_type][0]
        fdoc.Regenerate()
        if t.Commit() != TransactionStatus.Committed:
            raise Exception("Revit did not accept the rebuilt family.")
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    finally:
        REF[0] = {}
    return fdoc
