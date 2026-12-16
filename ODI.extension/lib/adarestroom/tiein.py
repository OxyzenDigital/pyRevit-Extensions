# -*- coding: utf-8 -*-
"""Where a row's drain, vent and water networks leave the room (their tie-ins), and an Update that replaces only
what is inside them. (Revit / IronPython; the graph logic is pipegraph.py.)

Tie-in, one per system (san, vent, cw, hw): the point where the row's network becomes the single line leaving the
room - the drain's outlet end (building sewer), the vent riser's top, each water main's feed end. Stored on the
row's first room's frame marker after every build: point, the way out, size. A room placed before they were stored
gets them computed: from the fixtures out through the connectors, to where the network leaves.

Update, per system:
  1. the region: from the row's fixtures and the pieces tagged with the row's IDs, through connectors, up to the
     tie-in and no further; never into another room's pieces; an untagged pipe that leads elsewhere stays;
  2. a pipe you lengthened past the tie-in is cut there; the outer part becomes yours (untagged);
  3. the region and the row's loose pieces are deleted; the network is rebuilt, its end routed to the tie-in and
     joined to what continues there;
  4. the result is checked (pipegraph.clean) and the systems are named after the rooms."""

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ConnectorType,
    Domain,
    ElementId,
    FamilyInstance,
    FilteredElementCollector,
    Line,
    MEPSystem,
    Transaction,
    TransactionStatus,
    XYZ,
)

from adarestroom import builder as B
from adarestroom import pipegraph as G
from adarestroom import roommodel as RM
from adarestroom import roomscene as RS
from adarestroom import rules as R
from adarestroom import track as TR
from odishared import params as P

IN = B.IN
SYSTEMS = ("san", "vent", "cw", "hw")
LABEL = {"san": u"SAN", "vent": u"V", "cw": u"DCW", "hw": u"DHW"}
PST = {"Sanitary": "san", "Vent": "vent", "DomesticColdWater": "cw", "DomesticHotWater": "hw"}
FIXTURE_ROLES = ("wc", "lav", "urinal", "floor_drain", "mop_sink", "sink")
_KIND = {
    int(BuiltInCategory.OST_PipeCurves): "pipe",
    int(BuiltInCategory.OST_FlexPipeCurves): "pipe",
    int(BuiltInCategory.OST_PipeFitting): "fitting",
    int(BuiltInCategory.OST_PipeAccessory): "accessory",
}
MAX_NODES = 8000


# ---------------------------------------------------------------------------
# The graph from the model
# ---------------------------------------------------------------------------
def role_sys(role):
    """The system a role names; reducers and other auto fittings name none (their connectors say)."""
    role = role or ""
    if role in ("dwv_reducer", "sup_reducer"):
        return None
    if role.startswith("dwv_vent"):
        return "vent"
    if role.startswith("dwv_"):
        return "san"
    if role.startswith("sup_cw"):
        return "cw"
    if role.startswith("sup_hw"):
        return "hw"
    return None


def conn_sys(c):
    try:
        return PST.get(str(c.PipeSystemType))
    except Exception:
        return None


def is_system(e):
    return isinstance(e, MEPSystem)


def _pipe_conns(e):
    from adarestroom import dwv as DWV
    out = []
    for c in DWV._connectors(e):
        try:
            if c.Domain != Domain.DomainPiping or c.ConnectorType == ConnectorType.Logical:
                continue
        except Exception:
            continue
        out.append(c)
    return out


def _xyz(p):
    return (p.X, p.Y, p.Z)


def _kind(e, fixtures):
    if B.eid_val(e.Id) in fixtures:
        return "fixture"
    try:
        cat_id = B.eid_val(e.Category.Id) if e.Category is not None else None
    except Exception:
        cat_id = None
    if cat_id in _KIND:
        return _KIND[cat_id]
    if isinstance(e, FamilyInstance) and cat_id == int(BuiltInCategory.OST_PlumbingFixtures):
        return "fixture"
    return "other"


def node_of(e, fixtures):
    rid, role = B.parse_tag(e)
    kind = _kind(e, fixtures)
    conns = {}
    for c in _pipe_conns(e):
        refs = []
        try:
            for r in c.AllRefs:
                o = r.Owner
                if o is None or isinstance(o, MEPSystem) or o.Id == e.Id:
                    continue
                refs.append((B.eid_val(o.Id), r.Id))
        except Exception:
            pass
        try:
            out = _xyz(c.CoordinateSystem.BasisZ)
        except Exception:
            out = None
        conns[c.Id] = G.Conn(_xyz(c.Origin), conn_sys(c), refs, out)
    ends = None
    if kind == "pipe":
        try:
            crv = e.Location.Curve
            ends = (_xyz(crv.GetEndPoint(0)), _xyz(crv.GetEndPoint(1)))
        except Exception:
            ends = None
    sys = role_sys(role) if rid else None             # the role first (inside a build the connectors lag)
    if sys is None:
        got = set(c.sys for c in conns.values() if c.sys)
        sys = got.pop() if len(got) == 1 else None
    return G.Node(B.eid_val(e.Id), kind, rid or None, sys, role, conns, ends)


def build_graph(doc, start, rids, fixtures):
    """Graph of the pieces around the row: from `start` (element ids) out through connectors. Expanded through the
    row's fixtures, what is tagged with the row's IDs and untagged pipes / fittings / accessories; another room's
    pieces and other fixtures are added but not gone past."""
    rids, fixtures = set(rids), set(fixtures)
    g = G.Graph()
    todo = list(start)
    seen = set()
    while todo and len(g.nodes) < MAX_NODES:
        i = todo.pop()
        if i in seen:
            continue
        seen.add(i)
        e = doc.GetElement(ElementId(i)) if not isinstance(i, ElementId) else doc.GetElement(i)
        if e is None:
            continue
        n = g.add(node_of(e, fixtures))
        if n.kind == "fixture" and n.id not in fixtures:
            continue
        if n.rid is not None and n.rid not in rids:
            continue
        if n.kind == "other":
            continue
        for c in n.conns.values():
            for o, _oc in c.refs:
                if o not in seen:
                    todo.append(o)
    # refs to nodes never read (the walk stopped): keep the graph closed
    for n in list(g.nodes.values()):
        for c in n.conns.values():
            for o, _oc in c.refs:
                if g.node(o) is None:
                    g.add(G.Node(o, "other"))
    return g


def boundaries(g):
    """Drain / vent boundaries at the sanitary tees: an open drain connector and an open vent connector at one point."""
    opens = []
    for n in g.nodes.values():
        for c in n.conns.values():
            if not c.refs and (n.sys or c.sys):
                opens.append((c.pt, n.sys or c.sys))
    out = []
    for i in range(len(opens)):
        for j in range(i + 1, len(opens)):
            if set((opens[i][1], opens[j][1])) == set(("san", "vent")) and G._dist(opens[i][0], opens[j][0]) < G.TOL:
                out.append(opens[i][0])
    return out


# ---------------------------------------------------------------------------
# The row
# ---------------------------------------------------------------------------
class Row(object):
    """What tiein needs of a row of restroom Infos."""

    def __init__(self, doc, row, extra_rids=()):
        self.doc = doc
        self.infos = row
        self.rids = set(i.rid for i in row if i.rid) | set(r for r in extra_rids if r)
        self.ref = min(row, key=lambda i: B.eid_val(i.gid))
        self.fixtures = set()
        for inf in row:
            for mid in inf.member_ids:
                e = doc.GetElement(mid)
                if isinstance(e, FamilyInstance) and B.parse_tag(e)[1] in FIXTURE_ROLES:
                    self.fixtures.add(B.eid_val(e.Id))

    def ours(self, prefixes):
        """Ids of the pipes / fittings tagged with the row's IDs whose role starts with one of prefixes."""
        from System.Collections.Generic import List
        from Autodesk.Revit.DB import ElementMulticategoryFilter
        cats = List[BuiltInCategory]([BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting,
                                      BuiltInCategory.OST_PipeAccessory, BuiltInCategory.OST_FlexPipeCurves])
        out = []
        for e in FilteredElementCollector(self.doc).WherePasses(ElementMulticategoryFilter(cats)) \
                .WhereElementIsNotElementType():
            rid, role = B.parse_tag(e)
            if rid in self.rids and (role or "").startswith(prefixes):
                out.append(B.eid_val(e.Id))
        return out

    def loose(self):
        """Ids of the cleanouts an earlier version drew that are in no drain main any more: kept, in no network."""
        from adarestroom import vents as V
        return set(i for i, e in V.kept(self.doc, self.rids).items() if B.parse_tag(e)[1] == V.CLEANOUT)

    def marker(self):
        try:
            return self.doc.GetElement(self.ref.gid)
        except Exception:
            return None

    def stored(self):
        m = self.marker()
        return dict((TR.record(m) or {}).get("tieins") or {}) if m is not None else {}

    def store(self, ties):
        """Inside a transaction. ties: {sys: dict(pt, out, dia)} (feet, unit vector, inches)."""
        m = self.marker()
        if m is None:
            return
        rec = dict(TR.record(m) or {})
        have = dict(rec.get("tieins") or {})
        for k, t in ties.items():
            if t is not None:
                have[k] = {"pt": [round(x, 6) for x in t["pt"]], "out": [round(x, 6) for x in t["out"]],
                           "dia": t.get("dia")}
                if t.get("end"):                       # where your pipe ends once the fitting there is in
                    have[k]["end"] = [round(x, 6) for x in t["end"]]
        rec["tieins"] = have
        TR.set_record(m, rec)


PREFIX = {"san": ("dwv_",), "vent": ("dwv_",), "cw": ("sup_", "trap_primer"), "hw": ("sup_",)}   # trap_primer: the
# loose primer pipes earlier versions drew with the room


def _dia(e):
    try:
        p = e.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM)
        return round(p.AsDouble() * 12.0, 3) if p is not None else 0.0
    except Exception:
        return 0.0


def _tie_info(g, tie, doc):
    nid, cid = tie
    c = g.node(nid).conns[cid]
    e = doc.GetElement(ElementId(nid))
    return {"pt": c.pt, "out": c.out or (0.0, 0.0, 0.0), "dia": _dia(e) if e is not None else None,
            "node": nid, "conn": cid, "outside": list(c.refs)}


def _untag(e):
    for nm in (P.RESTROOM_ID, P.ITEM_KEY, P.ITEM_SOURCE, P.UNIT_ID, P.UNIT_NAME):
        try:
            P.set_value(e, nm, u"")
        except Exception:
            pass


def _break_at(doc, nid, pt, out):
    """Cut a pipe at pt; the part further out (along `out`) is untagged: past the tie-in it is yours. Returns the
    id of the outer part, or None."""
    from Autodesk.Revit.DB.Plumbing import PlumbingUtils
    try:
        new = PlumbingUtils.BreakCurve(doc, ElementId(nid), XYZ(*pt))
    except Exception:
        return None
    doc.Regenerate()
    best = None
    for i in (ElementId(nid), new):
        e = doc.GetElement(i)
        try:
            crv = e.Location.Curve
            mid = crv.Evaluate(0.5, True)
            s = (mid.X - pt[0]) * out[0] + (mid.Y - pt[1]) * out[1] + (mid.Z - pt[2]) * out[2]
            if best is None or s > best[0]:
                best = (s, e)
        except Exception:
            pass
    if best is not None:
        _untag(best[1])
        return B.eid_val(best[1].Id)
    return None


def find_ties(doc, row, systems, notes, cut_ok=True):
    """{sys: tie dict or None}, the graph, {sys: region} and kept pieces, for the row as it stands. Cuts a pipe you
    lengthened past a stored tie-in (cut_ok: inside a transaction)."""
    stored = row.stored()
    out, regions, kept = {}, {}, {}
    for attempt in (0, 1):
        ours = row.ours(tuple(set(p for s in systems for p in PREFIX[s])))
        loose = row.loose() if "san" in systems else ()
        g = build_graph(doc, list(row.fixtures) + ours, row.rids, row.fixtures)
        bnd = boundaries(g)
        cut = False
        for s in systems:
            seeds = list(row.fixtures) + [i for i in ours if g.node(i) is not None and g.node(i).sys == s and
                                          i not in loose]
            inside, k = G.region(g, seeds, row.rids, row.fixtures, None, s)
            inside = set(i for i in inside if g.node(i).sys in (s, None))
            tie = None
            st = stored.get(s)
            if st and st.get("pt"):
                tie = G.find_tie(g, inside, tuple(st.get("end") or st["pt"]))
                if tie is None and attempt == 0 and cut_ok:
                    p = G.pipe_through(g, inside, tuple(st["pt"]))
                    if p is not None and _break_at(doc, p, tuple(st["pt"]), tuple(st["out"])) is not None:
                        notes.append(u"{0}: the pipe you lengthened past the tie-in is cut there; the part beyond "
                                     u"is yours.".format(LABEL[s]))
                        cut = True
                        continue
                if tie is None:
                    tie = G.find_tie(g, inside, tuple(st["pt"]), 3.0 * IN)    # moved a little (a coupling)
                if tie is None:
                    notes.append(u"{0}: the stored tie-in is gone; it is found again from the pipes.".format(LABEL[s]))
            if tie is None:
                dia = {}
                for i in inside:
                    e = doc.GetElement(ElementId(i))
                    if g.node(i).kind == "pipe" and e is not None:
                        dia[i] = _dia(e)
                tie = G.pick_tie(g, G.exits(g, inside, row.fixtures, bnd), s, dia, row.fixtures)
            if tie is not None:
                inside, k = G.region(g, seeds, row.rids, row.fixtures, tie, s)
                inside = set(i for i in inside if g.node(i).sys in (s, None))
            out[s] = _tie_info(g, tie, doc) if tie is not None else None
            regions[s] = inside
            kept[s] = k
        if not cut:
            break
        doc.Regenerate()
    return out, g, regions, kept


def purge(doc, row, systems, notes, keep=()):
    """Inside a transaction. Delete each system's region (up to its tie-in) and the row's loose pieces of these
    systems. keep: ids that stay whatever they belong to (vents). Returns (ties {sys: dict}, deleted count, kept
    [(id, why)])."""
    from System.Collections.Generic import List
    ties, g, regions, kept = find_ties(doc, row, systems, notes)
    ours = set(row.ours(tuple(set(p for s in systems for p in PREFIX[s]))))
    dead = set()
    for s in systems:
        dead |= regions.get(s, set())
    for i in ours:                                     # loose pieces of the row's: in no region, still ours
        n = g.node(i)
        sy = (n.sys if n is not None else None) or role_sys(B.parse_tag(doc.GetElement(ElementId(i)))[1])
        if sy in systems or (sy is None and ("san" in systems or ("cw" in systems and "hw" in systems))):
            dead.add(i)
    dead -= row.fixtures | set(keep)
    ids = [ElementId(i) for i in dead if doc.GetElement(ElementId(i)) is not None]
    if ids:
        doc.Delete(List[ElementId](ids))
    doc.Regenerate()
    k = []
    for s in systems:
        k += [(i, w) for i, w in kept.get(s, ()) if i not in dead]
    return ties, len(ids), sorted(set(k))


# ---------------------------------------------------------------------------
# Routing the rebuilt network to the tie-in
# ---------------------------------------------------------------------------
def open_end_near(doc, pt, ids, tol=0.05):
    """An open pipe connector at pt among the elements ids (the new network)."""
    best = None
    for i in ids:
        e = doc.GetElement(i)
        for c in _pipe_conns(e) if e is not None else ():
            if c.IsConnected:
                continue
            d = c.Origin.DistanceTo(pt)
            if d < tol and (best is None or d < best[0]):
                best = (d, c)
    return best[1] if best else None


def continuation(doc, pt, exclude):
    """An open pipe connector at pt that is not part of the new network: the pipe going on past the tie-in."""
    from Autodesk.Revit.DB import BoundingBoxIntersectsFilter, Outline
    r = 0.1
    ol = Outline(XYZ(pt.X - r, pt.Y - r, pt.Z - r), XYZ(pt.X + r, pt.Y + r, pt.Z + r))
    ex = set(B.eid_val(i) for i in exclude)
    for e in FilteredElementCollector(doc).WherePasses(BoundingBoxIntersectsFilter(ol)).WhereElementIsNotElementType():
        if B.eid_val(e.Id) in ex:
            continue
        for c in _pipe_conns(e):
            if not c.IsConnected and c.Origin.DistanceTo(pt) < G.TOL:
                return c
    return None


def _axis_order(first, last):
    """Order of the axes (0 x / A, 1 y / P, 2 z) to go along: the end's own way first, the tie-in's last."""
    order = [first] + [a for a in (0, 1, 2) if a not in (first, last)] + ([last] if last != first else [])
    return order


def _main_axis(v, frame):
    comps = [abs(v.DotProduct(frame[0])), abs(v.DotProduct(frame[1])), abs(v.Z)]
    return comps.index(max(comps))


def route(net, start, tie_pt, tie_out, sys, dia, role, frame, slope=None):
    """Pipes and bends from the open connector `start` to tie_pt, along the room's axes (frame: (A, P) unit XYZ):
    first the way the end points, last the way the tie-in faces. A drain (slope: in per ft) falls along the way and
    drops at the last corner. Returns (the last pipe's connector at the tie-in, [problems])."""
    probs = []
    p0 = start.Origin
    d = tie_pt.Subtract(p0)
    if d.GetLength() < G.TOL:
        return start, probs
    A, Pv = frame
    first = _main_axis(start.CoordinateSystem.BasisZ, frame)
    last = _main_axis(XYZ(*tie_out), frame)
    comp = [d.DotProduct(A), d.DotProduct(Pv), d.Z]
    axes = [A, Pv, XYZ.BasisZ]
    back = comp[first] * axes[first].DotProduct(start.CoordinateSystem.BasisZ)
    if back < -G.TOL and _shorten(start, -back):          # a little behind the new end: end the pipe there
        p0 = start.Origin
        d = tie_pt.Subtract(p0)
        comp = [d.DotProduct(A), d.DotProduct(Pv), d.Z]
        back = 0.0
        if d.GetLength() < G.TOL:
            return start, probs
    if back < -G.TOL:
        probs.append(u"{0}: the tie-in lies back along the new pipe's end ({1:.1f}\"; end {2}, tie-in {3}) - left "
                     u"open, join it by hand".format(LABEL[sys], abs(comp[first]) / IN,
                                                     _fmt_pt(p0), _fmt_pt(tie_pt)))
        return None, probs
    pts = [p0]
    cur = p0
    order = _axis_order(first, last)
    if slope:                                          # horizontal first, falling; the drop at the end
        order = [a for a in order if a != 2] + [2]
        run = sum(abs(comp[a]) for a in (0, 1))
        fall = slope / 12.0 * run
        if d.Z > -fall + 0.5 * IN:
            probs.append(u"{0}: the tie-in is {1:.1f}\" higher than the drain can reach at {2:g}\"/ft - left "
                         u"open".format(LABEL[sys], (d.Z + fall) / IN, slope))
            return None, probs
        hz = 0.0
        for a in order[:-1]:
            if abs(comp[a]) < 1e-6:
                continue
            nxt = cur.Add(axes[a].Multiply(comp[a]))
            hz -= slope / 12.0 * abs(comp[a])
            nxt = XYZ(nxt.X, nxt.Y, p0.Z + hz)
            pts.append(nxt)
            cur = nxt
        if abs(tie_pt.Z - cur.Z) > G.TOL:
            pts.append(XYZ(cur.X, cur.Y, tie_pt.Z))
    else:
        for a in order:
            if abs(comp[a]) < 1e-6:
                continue
            cur = cur.Add(axes[a].Multiply(comp[a]))
            pts.append(cur)
    pts[-1] = tie_pt
    pts = [q for i, q in enumerate(pts) if i == 0 or q.DistanceTo(pts[i - 1]) > G.TOL]
    key = "vent" if sys == "vent" else ("san" if sys == "san" else sys)
    prev, pc = None, start
    for i in range(1, len(pts)):
        try:
            p = net.pipe(key, pc if i == 1 else pts[i - 1], pts[i], dia, role)
        except Exception as ex:
            probs.append(u"{0}: pipe to the tie-in not drawn ({1})".format(LABEL[sys], ex))
            return None, probs
        if p is None:
            continue
        if prev is not None:
            net.elbow_at(prev, p, pts[i - 1], role)
        prev = p
    if prev is None:
        return start, probs
    from adarestroom import dwv as DWV
    return DWV._near(prev, tie_pt), probs


SHORTEN_MAX = 6.0 * IN


def _shorten(c, by):
    """Pull the pipe end at connector c back by `by` feet (at most SHORTEN_MAX, leaving 2\" of pipe). True when
    done."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    from Autodesk.Revit.DB import LocationCurve
    e = c.Owner
    if not isinstance(e, Pipe) or by > SHORTEN_MAX:
        return False
    try:
        crv = e.Location.Curve
        a, b = crv.GetEndPoint(0), crv.GetEndPoint(1)
        if crv.Length < by + 2.0 * IN:
            return False
        if a.DistanceTo(c.Origin) < b.DistanceTo(c.Origin):
            a = a.Add(b.Subtract(a).Normalize().Multiply(by))
        else:
            b = b.Add(a.Subtract(b).Normalize().Multiply(by))
        e.Location.Curve = Line.CreateBound(a, b)
        e.Document.Regenerate()
        return True
    except Exception:
        return False


def _fmt_pt(p):
    return u"({0:.1f}, {1:.1f}, {2:.1f})".format(p.X / IN, p.Y / IN, p.Z / IN)


def settle(doc, regions, systems, fixtures=()):
    """One Revit system per network (see _merge). The pipes keep the system type dwv / supply gave them."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    for s in systems:
        if s not in ("cw", "hw"):
            continue                                   # dwv.settle_systems leaves one drain and one vent tree
        pipes = [doc.GetElement(ElementId(i)) for i in regions.get(s) or ()]
        pipes = [p for p in pipes if isinstance(p, Pipe)]
        _merge(doc, set(regions.get(s) or ()) | set(fixtures), pipes, s)
    doc.Regenerate()


def _merge(doc, mine, pipes, sys):
    """Revit can keep one connected network as several systems (one per branch it was drawn from). Keep the
    largest; a system wholly ours (pieces of `mine` only) is deleted and its fixtures join the kept one."""
    from Autodesk.Revit.DB import ConnectorSet
    sys_by = {}
    for p in pipes:
        try:
            m = p.MEPSystem
        except Exception:
            m = None
        if m is not None and PST.get(str(getattr(m, "SystemType", ""))) == sys:
            sys_by[B.eid_val(m.Id)] = m
    if len(sys_by) < 2:
        return
    def size(m):
        try:
            return m.PipingNetwork.Size
        except Exception:
            return 0
    keep = max(sys_by.values(), key=size)
    for k, m in sys_by.items():
        if m.Id != keep.Id:
            _absorb(doc, keep, m, mine)


def _absorb(doc, keep, m, mine):
    """Delete system m when it holds nothing but pieces of `mine`; its fixtures join `keep`. True when done."""
    from Autodesk.Revit.DB import ConnectorSet
    moved = []
    try:
        if any(B.eid_val(e.Id) not in mine for e in m.PipingNetwork):
            return False                               # holds pieces not ours: leave it
        for e in m.Elements:
            for c in _pipe_conns(e):
                try:
                    if c.MEPSystem is not None and c.MEPSystem.Id == m.Id:
                        moved.append(c)
                except Exception:
                    pass
        doc.Delete(m.Id)
    except Exception:
        return False
    doc.Regenerate()
    cs = ConnectorSet()
    for c in moved:
        try:
            if c.MEPSystem is None:
                cs.Insert(c)
        except Exception:
            pass
    if not cs.IsEmpty:
        try:
            keep.Add(cs)
        except Exception:
            pass
    return True


def join(doc, mine, other):
    """Join our end to the pipe going on: a coupling when they are in line, else a bend; plain connect as a last
    resort. Returns a problem text or None."""
    try:
        a, b = mine.CoordinateSystem.BasisZ, other.CoordinateSystem.BasisZ
        if isinstance(other.Owner, FamilyInstance):    # a fitting's hub: the pipe goes straight in
            mine.ConnectTo(other)
            return None
        if a.DotProduct(b) < -0.999:
            try:
                doc.Create.NewUnionFitting(mine, other)
                return None
            except Exception:
                mine.ConnectTo(other)
                return None
        doc.Create.NewElbowFitting(mine, other)
        return None
    except Exception as ex:
        return u"not joined to the pipe going on ({0})".format(ex)


# ---------------------------------------------------------------------------
# System names
# ---------------------------------------------------------------------------
def room_of(doc, inf):
    """(level short name, number, name) of the Room of a restroom Info: the Room the tool placed (tagged with the
    restroom's id: Rooms are not in its group), else one among its members, else the Room its fixtures stand in."""
    from Autodesk.Revit.DB import FilteredElementCollector, SpatialElement, FamilyInstance, LocationPoint
    from Autodesk.Revit.DB.Architecture import Room

    def label(e):
        lv = doc.GetElement(e.LevelId)
        return (G.level_short(B.elem_name(lv) if lv is not None else u""), e.Number or u"",
                e.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u"")
    rid = getattr(inf, "rid", None)
    if rid:
        for e in FilteredElementCollector(doc).OfClass(SpatialElement):
            if isinstance(e, Room) and e.Area > 1e-6 and B.parse_tag(e)[0] == rid:
                return label(e)
    for mid in inf.member_ids:
        e = doc.GetElement(mid)
        if isinstance(e, Room):
            return label(e)
    for mid in inf.member_ids:
        e = doc.GetElement(mid)
        if isinstance(e, FamilyInstance) and isinstance(e.Location, LocationPoint):
            try:
                r = doc.GetRoomAtPoint(e.Location.Point.Add(XYZ(0, 0, 0.5)))
            except Exception:
                r = None
            if r is not None:
                return label(r)
    lv = inf.level
    return (G.level_short(B.elem_name(lv) if lv is not None else u""), u"", u"")


def name_systems(doc, row, region_ids, systems, notes):
    """Name each system (see _name_systems); a failure is reported, never stops the build."""
    out = {}
    for s in systems:
        try:
            out.update(_name_systems(doc, row, region_ids, (s,), notes))
        except Exception as ex:
            out[s] = (u"", u"not named ({0})".format(ex))
    return out


def _name_systems(doc, row, region_ids, systems, notes):
    """Name the piping systems of the row's networks after its rooms; a system that holds pipes past the tie-in (a
    building main) keeps its name. Inside a transaction. Returns {sys: (name, how)}."""
    from Autodesk.Revit.DB.Plumbing import Pipe, PipingSystem
    rooms = [room_of(doc, inf) for inf in sorted(row.infos, key=lambda i: B.eid_val(i.gid))]
    allmine = set(row.fixtures)
    for v in region_ids.values():
        allmine |= set(v)
    taken = set()
    for s_ in FilteredElementCollector(doc).OfClass(PipingSystem):
        try:
            if all(B.eid_val(e.Id) in allmine for e in s_.PipingNetwork):
                continue                                   # the row's own (an earlier build's): its name is free
            taken.add(s_.Name)
        except Exception:
            pass
    out = {}
    for s in systems:
        ids = region_ids.get(s) or set()
        count, by = {}, {}
        for i in ids:
            e = doc.GetElement(ElementId(i))
            m = e.MEPSystem if isinstance(e, Pipe) else None
            if m is not None:
                count[B.eid_val(m.Id)] = count.get(B.eid_val(m.Id), 0) + 1
                by[B.eid_val(m.Id)] = m
        if not count:
            continue
        sysel = by[max(count, key=count.get)]          # the system holding most of the network
        mine = set(ids) | row.fixtures
        foreign = 0
        try:
            for e in sysel.PipingNetwork:
                if B.eid_val(e.Id) not in mine:
                    foreign += 1
        except Exception:
            pass
        if foreign:
            out[s] = (sysel.Name, u"joined to a building system ({0} pieces past the tie-in): its name kept".format(
                foreign))
            continue
        abbr = None
        try:
            st = doc.GetElement(sysel.GetTypeId())
            p = st.get_Parameter(BuiltInParameter.RBS_SYSTEM_ABBREVIATION_PARAM)
            abbr = p.AsString() if p is not None else None
        except Exception:
            pass
        name = G.system_name(abbr or LABEL[s], rooms)
        if sysel.Name == name:
            out[s] = (name, u"named")
            continue
        taken.discard(sysel.Name)
        kind = str(sysel.SystemType)
        for sid in list(FilteredElementCollector(doc).OfClass(PipingSystem).ToElementIds()):
            s_ = doc.GetElement(sid)
            if s_ is None or not s_.IsValidObject or sid == sysel.Id or s_.Name != name or \
                    str(s_.SystemType) != kind:
                continue
            if name not in taken:
                _absorb(doc, sysel, s_, allmine)         # an earlier build's system still holding the name
            elif _absorb(doc, s_, sysel, allmine):       # the earlier one goes on past the tie-in: ours joins it
                sysel = s_
                taken.discard(name)
            break
        if not sysel.IsValidObject:
            out[s] = (name, u"not named (its system was merged away)")
            continue
        if sysel.Name == name:
            out[s] = (name, u"named")
            continue
        name = G.unique(name, taken)
        try:
            sysel.Name = name
            taken.add(name)
            out[s] = (name, u"named")
        except Exception as ex:
            out[s] = (sysel.Name, u"not renamed ({0})".format(ex))
    return out


# ---------------------------------------------------------------------------
# Clean result
# ---------------------------------------------------------------------------
def unsystemed(doc, row, systems):
    """[(fixture id, sys, connector)]: the row's fixture connectors of these systems that are joined to a pipe but in
    no piping system (Revit leaves one so now and then; it then belongs to no network)."""
    from adarestroom import dwv as DWV
    out = []
    for fid in sorted(row.fixtures):
        e = doc.GetElement(ElementId(fid))
        if e is None:
            continue
        for c in DWV._connectors(e):
            s = conn_sys(c)
            if s not in systems:
                continue
            try:
                if c.IsConnected and c.MEPSystem is None:
                    out.append((fid, s, c))
            except Exception:
                pass
    return out


def _system_along(c, fid, limit=400):
    """The piping system of the nearest piece joined to connector c (through pipes and fittings), or None."""
    seen, todo = set([fid]), [c]
    while todo and len(seen) < limit:
        nxt = []
        for cc in todo:
            for r in cc.AllRefs:
                try:
                    o = r.Owner
                    if o is None or B.eid_val(o.Id) in seen:
                        continue
                    seen.add(B.eid_val(o.Id))
                    ms = getattr(o, "MEPSystem", None) or r.MEPSystem
                    if ms is None:
                        for c2 in _pipe_conns(o):
                            if c2.MEPSystem is not None:
                                ms = c2.MEPSystem
                                break
                    if ms is not None:
                        return ms
                    nxt += [c2 for c2 in _pipe_conns(o) if c2.IsConnected]
                except Exception:
                    pass
        todo = nxt
    return None


def adopt(doc, row, systems, notes):
    """Put each joined fixture connector that is in no system into the system of the pipe it is joined to. Inside a
    transaction. Returns how many were added."""
    from Autodesk.Revit.DB import ConnectorSet
    n = 0
    for fid, s, c in unsystemed(doc, row, systems):
        target = _system_along(c, fid)
        if target is None:
            notes.append(u"{0} connector of fixture {1} is joined but in no system, and nothing it is joined to is in "
                         u"one either.".format(LABEL[s], fid))
            continue
        try:
            cs = ConnectorSet()
            cs.Insert(c)
            target.Add(cs)
            n += 1
        except Exception as ex:
            notes.append(u"{0} connector of fixture {1} not put in {2}: {3}".format(LABEL[s], fid, target.Name, ex))
    if n:
        doc.Regenerate()
    return n


def check(doc, row, systems, names=None):
    """{sys: pipegraph.clean result}, kept pieces, and the tie-ins, for the row as it stands (read only)."""
    ties, g, regions, kept = find_ties(doc, row, systems, [], cut_ok=False)
    ours = set(row.ours(tuple(set(p for s in systems for p in PREFIX[s]))))
    bnd = boundaries(g)
    loose = row.loose() if "san" in systems else ()
    res = {}
    for s in systems:
        t = ties.get(s)
        tie = (t["node"], t["conn"]) if t else None
        mine = set(i for i in ours if g.node(i) is not None and g.node(i).sys == s and i not in loose)
        fx = set(f for f in row.fixtures if g.node(f) is not None and
                 any(c.sys == s for c in g.node(f).conns.values()))
        res[s] = G.clean(g, regions.get(s, set()), tie, bnd, fx, mine)
        res[s]["tie"] = t
        res[s]["no_system"] = [fid for fid, sy, _c in unsystemed(doc, row, (s,))]
        res[s]["pieces"] = len(regions.get(s, ()))
        res[s]["system"] = None
        for i in sorted(regions.get(s, ())):
            e = doc.GetElement(ElementId(i))
            sysel = getattr(e, "MEPSystem", None) if e is not None else None
            if sysel is not None:
                res[s]["system"] = sysel.Name
                break
    return res, sorted(set(k for s in systems for k in kept.get(s, ())))


def report_lines(res, kept, names=None):
    lines = []
    for s in SYSTEMS:
        if s not in res:
            continue
        r = res[s]
        nm = (names or {}).get(s)
        lines.append(u"  " + G.summary(r, LABEL[s]) + u" - {0} pieces{1}{2}".format(
            r["pieces"], u", tie-in found" if r.get("tie") else u", no tie-in",
            u"; system {0}{1}".format(nm[0], u"" if nm[1] == u"named" else u" (" + nm[1] + u")") if nm else u""))
    boundaries = [(i, w) for i, w in kept if w == G.BOUNDARY_NOTE]
    other_kept = [(i, w) for i, w in kept if w != G.BOUNDARY_NOTE]
    if boundaries:
        lines.append(u"  Tie-in boundary, kept in place: " + u", ".join(u"{0} ({1})".format(i, w) for i, w in boundaries[:8]))
    if other_kept:
        lines.append(u"  Kept, not ours to remove: " + u", ".join(u"{0} ({1})".format(i, w) for i, w in other_kept[:8]))
    return lines


def checks(res, kept, names=None):
    """rules.Check per system, for the Check tab."""
    out = []
    for s in SYSTEMS:
        if s not in res:
            continue
        r = res[s]
        ok = G.is_clean(r)
        nm = (names or {}).get(s)
        txt = G.summary(r, u"Pipes " + LABEL[s])
        if nm and nm[1] != u"named":
            txt += u"; " + nm[1]
        out.append(R.Check(ok, u"Pipes", txt, "warn"))
    warn_kept = [(i, w) for i, w in kept if w != G.BOUNDARY_NOTE]
    if warn_kept:
        out.append(R.Check(False, u"Pipes", u"{0} piece(s) of yours joined to the network stay: {1}".format(
            len(warn_kept), u", ".join(str(i) for i, _w in warn_kept[:6])), "warn"))
    return out


# ---------------------------------------------------------------------------
# Build steps (called by dwv / supply)
# ---------------------------------------------------------------------------
def tie_xyz(t):
    return XYZ(*t["pt"]) if t else None


def to_tie(net, start, t, sys, dia, role, slope=None):
    """Route the open connector `start` of the new network to tie-in t and join what goes on there. Problems go to
    net.failed."""
    if start is None or t is None:
        return
    rf = net.rf
    pt = tie_xyz(t)
    end, probs = route(net, start, pt, t["out"], sys, dia, role, (rf.A, rf.P), slope)
    net.failed += probs
    if end is None:
        return
    cont = continuation(net.doc, pt, net.ids)
    if cont is not None:
        p = join(net.doc, end, cont)
        if p:
            net.failed.append(u"{0}: {1}".format(LABEL[sys], p))


def finish(doc, row, systems, notes):
    """After a build, inside its transaction: store the tie-ins, one system per network, check the result.
    Returns dict(ties, clean, kept, lines). The systems are named afterwards (name_after)."""
    doc.Regenerate()
    ties, g, regions, kept = find_ties(doc, row, systems, [])      # a coupling at the tie-in moves it a little
    settle(doc, regions, systems, row.fixtures)
    row.store(dict((s, t) for s, t in ties.items() if t))
    res, kept2 = check(doc, row, systems)
    return {"ties": ties, "names": {}, "clean": res, "kept": kept2, "lines": report_lines(res, kept2)}


def name_after(doc, pairs, systems):
    """Name the systems once the build has committed (Revit settles its systems on commit, and a name given
    before may go with a system it folds away). pairs: [(Row, result dict)]; sets result names / clean_lines.
    Own transaction."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    t = Transaction(doc, "ODI pipe system names")
    t.Start()
    try:
        for row, r in pairs:
            notes = []
            regions = find_ties(doc, row, systems, [], cut_ok=False)[2]
            names = name_systems(doc, row, regions, systems, notes)
            adopt(doc, row, systems, notes)          # a fixture left in no system (a folded-away one's) joins its pipe's
            r["names"] = names
            r["clean"], kept2 = check(doc, row, systems)        # as it stands after the commit
            r["clean_lines"] = report_lines(r["clean"], kept2, names)
            r["notes"] = r.get("notes", []) + notes
        t.Commit()
    except Exception as ex:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        for _row, r in pairs:
            r.setdefault("notes", []).append(u"Pipe systems not named: {0}".format(ex))


def room_checks(doc, rid):
    """Check-tab results for the pipes of the row holding the restroom `rid` (read only)."""
    from adarestroom import dwv as DWV
    from adarestroom import vents as V
    infos = DWV._infos(doc)
    seeds = [B.eid_val(i.gid) for i in infos if i.rid == rid]
    out = []
    for r in DWV.row_infos(doc, infos, seeds):
        row = Row(doc, r)
        res, kept = check(doc, row, SYSTEMS)
        res = dict((s, x) for s, x in res.items() if x["pieces"])
        look = V.checks(doc, row)
        if "vent" in res:                                   # an open foot is a line of its own, with its vent
            foot = set(c.element_id for c in look)
            for k in ("open_ends", "fittings"):
                res["vent"][k] = [x for x in res["vent"][k] if (x[0] if isinstance(x, tuple) else x) not in foot]
            res["vent"]["overlaps"] = []
        out += look
        names = dict((s, (x["system"], u"named")) for s, x in res.items() if x.get("system"))
        out += checks(res, kept, names)
    return out


def fixture_connector_checks(doc, found):
    """Read the piping connector state of recognized existing fixtures."""
    from adarestroom import dwv as DWV
    records = []
    for f in found:
        if f.outside or f.key not in FIXTURE_ROLES:
            continue
        record = {"key": f.key, "name": f.name, "connectors": None}
        try:
            e = doc.GetElement(ElementId(f.elem_id))
            if e is None:
                raise ValueError(u"fixture no longer exists")
            conns = []
            for c in DWV._connectors(e):
                if c.Domain != Domain.DomainPiping or c.ConnectorType == ConnectorType.Logical:
                    continue
                connected = bool(c.IsConnected)
                conns.append({"system": conn_sys(c), "connected": connected,
                              "assigned": c.MEPSystem is not None if connected else None})
            record["connectors"] = conns
        except Exception as ex:
            record["error"] = u"{0}".format(ex)
        records.append(record)
    return RM.fixture_connector_checks(records)


def _direct_end(owner, connector):
    if connector.ConnectorType != ConnectorType.End or connector.Domain != Domain.DomainPiping or connector.IsConnected:
        return None
    system = conn_sys(connector)
    if system not in SYSTEMS or str(connector.Shape) != "Round" or connector.Radius <= 0:
        return None
    network = connector.MEPSystem
    return {"id": (B.eid_val(owner.Id), connector.Id), "system": system, "point": _xyz(connector.Origin),
            "direction": _xyz(connector.CoordinateSystem.BasisZ), "radius": connector.Radius,
            "network": B.eid_val(network.Id) if network is not None else None}


def direct_connection_plan(doc, room, found):
    """Find exact, unique fixture-to-pipe matches without changing any element."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    from adarestroom import dwv as DWV
    fixtures, pipes, issues = [], [], []
    for f in found:
        if f.outside or f.key not in FIXTURE_ROLES:
            continue
        e = doc.GetElement(ElementId(f.elem_id))
        if e is None:
            issues.append(u"{0}: fixture no longer exists".format(f.name))
            continue
        try:
            for c in DWV._connectors(e):
                end = _direct_end(e, c)
                if end is not None:
                    fixtures.append(end)
        except Exception as ex:
            issues.append(u"{0}: {1}".format(f.name, ex))
    for eid in RS.nearby_piping(doc, room):
        e = doc.GetElement(ElementId(eid))
        if not isinstance(e, Pipe):
            continue
        try:
            for c in DWV._connectors(e):
                end = _direct_end(e, c)
                if end is not None:
                    pipes.append(end)
        except Exception as ex:
            issues.append(u"Pipe {0}: {1}".format(eid, ex))
    pairs = G.matching_open_ends(fixtures, pipes)
    ends = dict((e["id"], e) for e in fixtures + pipes)
    def signature(e):
        return (e["id"], e["system"], e["network"], e["point"], e["direction"], e["radius"])
    return {"pairs": pairs, "issues": issues,
            "signature": [(signature(ends[f]), signature(ends[p])) for f, p in pairs]}


def _connector_by_id(doc, item):
    from adarestroom import dwv as DWV
    e = doc.GetElement(ElementId(item[0]))
    if e is None:
        raise ValueError(u"Element {0} no longer exists.".format(item[0]))
    for c in DWV._connectors(e):
        if c.Id == item[1]:
            return c
    raise ValueError(u"Connector {0} on element {1} no longer exists.".format(item[1], item[0]))


def apply_direct_connections(doc, room, found, preview):
    """Connect only the previewed exact matches, atomically; refuse movement or new pipes/fittings."""
    current = direct_connection_plan(doc, room, found)
    if current["issues"] or preview["issues"] or current["signature"] != preview["signature"]:
        raise ValueError(u"The connector preview changed or contains unreadable elements. Review it again.")
    if not current["pairs"]:
        raise ValueError(u"There are no unambiguous exact matches to connect.")

    def ids(cat):
        return set(B.eid_val(i) for i in
                   FilteredElementCollector(doc).OfCategory(cat).WhereElementIsNotElementType().ToElementIds())

    def position(fid):
        tr = doc.GetElement(ElementId(fid)).GetTransform()
        return tuple(_xyz(p) for p in (tr.Origin, tr.BasisX, tr.BasisY, tr.BasisZ))

    def curve(pid):
        crv = doc.GetElement(ElementId(pid)).Location.Curve
        return (_xyz(crv.GetEndPoint(0)), _xyz(crv.GetEndPoint(1)))

    cats = (BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting)
    before = [ids(cat) for cat in cats]
    fixture_positions = dict((f[0], position(f[0])) for f, _p in current["pairs"])
    pipe_curves = dict((p[0], curve(p[0])) for _f, p in current["pairs"])
    tx = Transaction(doc, u"ODI Restroom - connect matching pipe ends")
    if tx.Start() != TransactionStatus.Started:
        raise ValueError(u"Could not start the connection transaction.")
    try:
        for fixture, pipe in current["pairs"]:
            c, p = _connector_by_id(doc, fixture), _connector_by_id(doc, pipe)
            cpt, ppt = _xyz(c.Origin), _xyz(p.Origin)
            c.ConnectTo(p)
            doc.Regenerate()
            if not c.IsConnectedTo(p) or G._dist(cpt, _xyz(c.Origin)) > 1e-6 or \
                    G._dist(ppt, _xyz(p.Origin)) > 1e-6:
                raise ValueError(u"Connection could not be made without moving an end.")
        if [ids(cat) for cat in cats] != before or \
                any(position(fid) != pos for fid, pos in fixture_positions.items()) or \
                any(curve(pid) != pts for pid, pts in pipe_curves.items()):
            raise ValueError(u"Revit changed fixture or pipe geometry, or added a pipe or fitting; "
                             u"the repair was rolled back.")
        if tx.Commit() != TransactionStatus.Committed:
            raise ValueError(u"Revit did not commit the connection transaction.")
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return len(current["pairs"])
