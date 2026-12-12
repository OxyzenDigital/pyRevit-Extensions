# -*- coding: utf-8 -*-
"""Read a placed cooler from the model for the Check tab, and draw its pipes and clearance zones (sync).

read()  nothing is written: where the cooler's items stand, the roof, receptacle and air intakes around it, then
        asbuilt.evaluate. Works from the cooler context of builder.detect_existing_cooler_selection.
sync()  draws refrigerant.py's pipes and asbuilt.py's clearance zones for the cooler as it stands: after Place /
        Update and from the Check tab. They stay outside the group, tagged with the cooler's id, and are rebuilt only
        when the cooler, a setting or their number changed, so pipes you edited stay while nothing else moves.

Call in Revit's API context after builder.bind(). (Revit / IronPython.)
"""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BoundingBoxIntersectsFilter,
    BuiltInCategory,
    BuiltInParameter,
    CategoryType,
    Domain,
    ElementId,
    ElementIntersectsSolidFilter,
    FamilyInstance,
    FamilyInstanceFilter,
    FamilySymbol,
    FilteredElementCollector,
    Line,
    FindReferenceTarget,
    CurveLoop,
    GeometryCreationUtilities,
    GeometryInstance,
    Group,
    MEPSystemClassification,
    Options,
    Outline,
    ReferenceIntersector,
    ReferencePlane,
    Solid,
    Transaction,
    XYZ,
)
from Autodesk.Revit.DB.Plumbing import Pipe, PipeInsulation, PipeInsulationType, PipeType, PipingSystemType

from odishared import clearance as CL
from odishared import mepkit as MK
from odishared import sleeves as SL

from walkincooler import asbuilt as AB
from walkincooler import builder as B
from walkincooler import layout as LY
from walkincooler import rules as R
from walkincooler import shape as SH
from walkincooler.viewmodel import format_feet_inches

SOURCE = u"Walk-In Cooler"
NEAR_FT = 30.0
LINE_ROLE, ZONE_ROLE = "LINE", "CLEARANCE"
ROLES = ("SIDE_DOOR", "DOOR_SHELF", "SHELVING", "CEIL_LIGHT", "DOOR_LIGHT", "DOOR_OUTLET", "OCC_SENSOR", "EVAP",
         "COND_UNIT")
CIRCUITED = ("CEIL_LIGHT", "DOOR_LIGHT", "EVAP", "COND_UNIT")
NAMES = {"SIDE_DOOR": u"Entry door", "DOOR_SHELF": u"Camshelving", "SHELVING": u"Wire shelving",
         "CEIL_LIGHT": u"Ceiling light", "EVAP": u"Unit cooler", "COND_UNIT": u"Condensing unit"}
PIPE_TYPE = u"ODI - Refrigerant Copper (ACR)"
SYSTEMS = {"suction": u"ODI - Refrigerant Suction", "liquid": u"ODI - Refrigerant Liquid",
           "condensate": u"ODI - Condensate"}


class Reading(object):
    """A cooler as read: ctx, vm (its own settings), level, frame, found, built, what is drawn and what is due."""

    def __init__(self, ctx):
        self.ctx = ctx
        self.vm = self.level = self.frame = self.built = None
        self.found = []
        self.drawn = {LINE_ROLE: [], ZONE_ROLE: []}
        self.want = {}                    # role -> signature the drawn elements should carry
        self.watch = set()                # ids whose change makes this reading old
        self.missing = []                 # builder.missing_items: parts deleted since the cooler was built
        self.beside = []                  # builder.neighbours: the units standing against this one
        self.sleeves_due = False          # the pipes pass through other elements than their sleeves say

    def touched(self, doc, changed, gone):
        """True when a change can matter: to something read before, or to anything within NEAR_FT of the box."""
        if any(B.get_id_val(i) in self.watch for i in gone):
            return True
        p, f = self.built.plan, self.frame
        u0, v0, u1, v1 = p.extent()
        cs = [f.to_world(u, v) for u in (u0, u1) for v in (v0, v1)]
        x0, x1 = min(c.X for c in cs) - NEAR_FT, max(c.X for c in cs) + NEAR_FT
        y0, y1 = min(c.Y for c in cs) - NEAR_FT, max(c.Y for c in cs) + NEAR_FT
        for i in changed:
            if B.get_id_val(i) in self.watch:
                return True
            el = doc.GetElement(i)
            bb = el.get_BoundingBox(None) if el is not None and el.Category is not None else None
            if bb is not None and bb.Max.X > x0 and bb.Min.X < x1 and bb.Max.Y > y0 and bb.Min.Y < y1:
                return True
        return False

    def due(self, role):
        """None when the pipes / zones match the cooler; else u"missing" or u"out of date"."""
        els, want = self.drawn[role], self.want.get(role)
        if not want:
            return u"out of date" if els else None
        if not els:
            return u"missing"
        tag = "{0}-{1}".format(want, len(els))
        if role == LINE_ROLE and self.sleeves_due:
            return u"out of date"
        return None if all(B._parse_cooler_sig(e) == tag for e in els) else u"out of date"


# ---------------------------------------------------------------------------------------------------------------------
# Reading
# ---------------------------------------------------------------------------------------------------------------------
def _corners(bb, tr=None):
    for x in (bb.Min.X, bb.Max.X):
        for y in (bb.Min.Y, bb.Max.Y):
            for z in (bb.Min.Z, bb.Max.Z):
                yield XYZ(x, y, z) if tr is None else tr.OfPoint(XYZ(x, y, z))


def _light_corners(geom, tr):
    """Corners of the boxes round a light fixture's solids without its light source, in model coordinates."""
    out = []
    for g in geom:
        if isinstance(g, GeometryInstance):
            out += _light_corners(g.GetSymbolGeometry(), tr.Multiply(g.Transform))
        elif isinstance(g, Solid) and g.Faces.Size:
            st = B.doc.GetElement(g.GraphicsStyleId)
            if st is None or "light source" not in st.GraphicsStyleCategory.Name.lower():
                bb = g.GetBoundingBox()
                out += _corners(bb, tr.Multiply(bb.Transform))
    return out


def _extents(el, frame):
    """(rect, z0, z1) in the cooler frame; tight for a rotated family instance. None when it has no geometry."""
    pts = None
    if isinstance(el, FamilyInstance):
        try:
            g = el.GetOriginalGeometry(Options())
            if el.Category.Id == ElementId(BuiltInCategory.OST_LightingFixtures):
                pts = _light_corners(g, el.GetTransform())
            else:
                bb = g.GetBoundingBox()
                if bb.Max.X > bb.Min.X:
                    pts = list(_corners(bb, el.GetTransform().Multiply(bb.Transform)))
        except Exception:
            pts = None
    if not pts:
        bb = el.get_BoundingBox(None)
        if bb is None:
            return None
        pts = list(_corners(bb))
    rel = [p - frame.origin for p in pts]
    us = [r.DotProduct(frame.right_vec) for r in rel]
    vs = [r.DotProduct(frame.back_vec) for r in rel]
    zs = [r.Z for r in rel]
    return LY.Rect(min(us), min(vs), max(us), max(vs)), min(zs), max(zs)


def _shelf_in(el):
    p = el.LookupParameter("Bottom Shelf Elevation")
    if p is None:
        sym = B.doc.GetElement(el.GetTypeId())
        p = sym.LookupParameter("Bottom Shelf Elevation") if sym is not None else None
    return p.AsDouble() * 12.0 if p is not None else None


def _found(el, role, frame):
    ext = _extents(el, frame)
    if ext is None:
        return None
    f = AB.Found(role, B.get_id_val(el.Id), *ext)
    f.wing = B.wing_of(el)
    f.type_name = B.get_element_name(B.doc.GetElement(el.GetTypeId()))
    f.label = NAMES.get(role, role) + (u": " + f.type_name if role != "SIDE_DOOR" and f.type_name else u"")
    try:
        fo = el.FacingOrientation
        f.facing = (fo.DotProduct(frame.right_vec), fo.DotProduct(frame.back_vec))
    except Exception:
        pass
    if role in CIRCUITED:
        systems = B._systems_of(el)
        f.circuit = bool(systems)
        for s in systems:
            try:
                f.rating = float(s.Rating)
            except Exception:
                pass
    if role in ("DOOR_SHELF", "SHELVING"):
        f.shelf_in = _shelf_in(el)
    return f


def _instances_named(words, cats):
    """Family instances of the categories whose family or type name has one of the words."""
    out = []
    for cat in cats:
        for s in FilteredElementCollector(B.doc).OfCategory(cat).OfClass(FamilySymbol):
            name = (u"{0} {1}".format(s.FamilyName, B.get_element_name(s))).lower()
            if any(w in name for w in words):
                out.extend(FilteredElementCollector(B.doc).WherePasses(FamilyInstanceFilter(B.doc, s.Id)))
    return out


SINK_WORDS = ("floor sink", "floor drain", "hub drain", "mop sink")


def _sink(r):
    """(u, v, name) in the unit's frame of the floor sink the drain runs to: the one picked in the window, else the
    nearest in the model. None when the drain does not go to a sink, or there is none."""
    if r.vm.SelectedDrainDrop.key != "sink":
        return None
    C = BuiltInCategory
    el, uid = None, getattr(r.vm, "drain_sink", None)
    if uid:
        try:
            el = B.doc.GetElement(uid)
        except Exception:
            el = None
    fr = r.frame

    def uv(e):
        pt = B._get_element_xy(e)
        if pt is None:
            return None
        rel = pt - fr.origin
        return rel.DotProduct(fr.right_vec), rel.DotProduct(fr.back_vec)

    if el is None or uv(el) is None:
        w = LY.plan_from(r.vm).wings[0]
        own = set(B.get_id_val(i) for i in list(r.ctx["delete_ids"]) + list(r.ctx["extra_ids"]))
        best = None
        for e in _instances_named(SINK_WORDS, (C.OST_PlumbingFixtures, C.OST_GenericModel, C.OST_SpecialityEquipment,
                                               C.OST_PipeAccessory, C.OST_MechanicalEquipment)):
            p = uv(e)
            if p is None or B.get_id_val(e.Id) in own:
                continue
            far = max(0.0, -p[0], p[0] - w.length) + max(0.0, -p[1], p[1] - w.depth)
            key = (not (p[1] > w.depth or far == 0.0), far)         # one the drain can reach first: behind or inside
            if best is None or key < best[0]:
                best = (key, e)
        el = best[1] if best else None
    if el is None:
        return None
    try:
        name = el.Symbol.FamilyName
    except Exception:
        name = u"the picked element"
    r.watch.add(B.get_id_val(el.Id))
    return uv(el) + (name,)


def _condensate_pipes(cooler_id):
    out = []
    for e in B.tagged_elements(cooler_id):
        if not isinstance(e, Pipe) or B._parse_cooler_tag(e)[1] != LINE_ROLE:
            continue
        try:
            p = e.get_Parameter(BuiltInParameter.RBS_PIPING_SYSTEM_TYPE_PARAM)
            if u"condensate" in (p.AsValueString() or u"").lower():
                c = e.Location.Curve
                out.append((c.GetEndPoint(0), c.GetEndPoint(1)))
        except Exception:
            continue
    return out


def _main_drop(pipes):
    """(top, low) of the longest pipe straight down: the drop to the trap."""
    best = None
    for a, b in pipes:
        if abs(a.X - b.X) + abs(a.Y - b.Y) > 1e-3:
            continue
        top, low = (a, b) if a.Z > b.Z else (b, a)
        if best is None or top.Z - low.Z > best[0].Z - best[1].Z:
            best = (top, low)
    return best


def _drain_fed(r):
    """{side: name} of the units beside whose drain tees into this unit's drop."""
    out = {}
    mine = [n for n in r.beside if n["shared"] == "mine" and n["side"] in ("Left", "Right")]
    drop = _main_drop(_condensate_pipes(r.ctx["cooler_id"])) if mine else None
    if drop is None:
        return out
    top, low = drop
    for n in mine:
        for a, b in _condensate_pipes(n["their_id"]):
            if any(abs(q.X - top.X) + abs(q.Y - top.Y) < 0.05 and low.Z - 1e-3 <= q.Z <= top.Z + 1e-3 for q in (a, b)):
                out[n["side"]] = n["their_name"]
                break
    return out


def _drain_joins(r):
    """{side: (u, v, top z, low z, name, cooler id)} of the drain drop of the unit beside this one, where this unit's side panel
    is that unit's (it lost its own when they came to share one): this drain tees into it. z above this unit's level."""
    out = {}
    for n in r.beside:
        if n["shared"] != "theirs" or n["side"] not in ("Left", "Right"):
            continue
        pipes = _condensate_pipes(n["their_id"])
        best = _main_drop(pipes)
        if best is not None:                    # a drop already cut for a wye is still one drop: all of it counts
            top, low = best
            for a, b in pipes:
                if abs(a.X - b.X) + abs(a.Y - b.Y) < 1e-3 and abs(a.X - top.X) + abs(a.Y - top.Y) < 0.02:
                    top = max((top, a, b), key=lambda q: q.Z)
                    low = min((low, a, b), key=lambda q: q.Z)
            best = (top, low)
            rel = best[0] - r.frame.origin
            out[n["side"]] = (rel.DotProduct(r.frame.right_vec), rel.DotProduct(r.frame.back_vec),
                              best[0].Z - r.level.Elevation, best[1].Z - r.level.Elevation, n["their_name"],
                              n["their_id"])
    return out


WYE_FAMILY = "ODI - Wye - DWV"      # odishared.dwvfit


def _wye_due(r):
    """The drain is planned into the drop of the unit beside, and its wye there is missing or not joined to all
    three pipes (that unit's drain was drawn again since): the pipes are due."""
    if not any(n.tee for n in r.built.nets):
        return False
    for e in r.drawn[LINE_ROLE]:
        try:
            if e.Symbol.FamilyName == WYE_FAMILY:
                return not all(c.IsConnected for c in MK.connectors(e))
        except Exception:
            continue
    return True


def ensure_wye(doc):
    """The ODI wye in the project, before the transaction that draws the pipes: the ADA Restroom's _Resources copy
    when it is there (read only), else built by odishared.dwvfit in the temp folder. Returns a note, or None."""
    import os
    try:
        from odishared import dwvfit as DF, famkit as FK
        if FK.find_family(doc, WYE_FAMILY) is None:
            here = os.path.dirname(os.path.abspath(__file__))
            rfa = os.path.normpath(os.path.join(here, "..", "..", "ODI.tab", "01_MODELING.panel", "Restrooms.pulldown",
                                                "_Resources", WYE_FAMILY + ".rfa"))
            if os.path.isfile(rfa):
                FK.load_rfa(doc, rfa)
        DF.ensure_wye(doc, doc.Application, None)
        return None
    except Exception as ex:
        return u"The wye for the shared drain was not loaded ({0}): the drain ends at the other drop.".format(ex)


def _wye_symbol(doc):
    from Autodesk.Revit.DB import FamilySymbol
    for s in FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(BuiltInCategory.OST_PipeFitting):
        if s.FamilyName == WYE_FAMILY:
            return s
    return None


def _ends(pipe):
    c = pipe.Location.Curve
    return c.GetEndPoint(0), c.GetEndPoint(1)


def _vertical_at(pipes, p):
    out = []
    for e in pipes:
        a, b = _ends(e)
        if abs(a.X - b.X) + abs(a.Y - b.Y) < 1e-3 and abs(a.X - p.X) + abs(a.Y - p.Y) < 0.02:
            out.append(e)
    return sorted(out, key=lambda e: -max(q.Z for q in _ends(e)))


def _recount(cooler_id, delta):
    """The other unit's pipes stay "drawn as planned" when its drop is cut for a wye (one piece more) or mended (one
    less): the number of pieces in their signature follows."""
    for e in B.tagged_elements(cooler_id):
        if B._parse_cooler_tag(e)[1] != LINE_ROLE:
            continue
        head, _s, n = (B._parse_cooler_sig(e) or u"").rpartition("-")
        if head and n.isdigit():
            B._tag_element(e, cooler_id, LINE_ROLE, "{0}-{1}".format(head, int(n) + delta), B.wing_of(e))


def _mend(doc, pieces, cooler_id=None):
    """One pipe again where a drop was cut for a wye that is gone: the upper piece runs down to the lower one's end
    and takes over what that end was joined to."""
    while len(pieces) > 1:
        up, low = pieces[0], pieces[1]
        top = max(_ends(up), key=lambda q: q.Z)
        bottom = min(_ends(low), key=lambda q: q.Z)
        others = []
        for c in MK.connectors(low):
            if abs(c.Origin.Z - bottom.Z) < 1e-3:
                others = [o for o in c.AllRefs if o.Owner.Id != low.Id]
        doc.Delete(low.Id)
        if cooler_id:
            _recount(cooler_id, -1)
        up.Location.Curve = Line.CreateBound(top, bottom)
        doc.Regenerate()
        mine = MK.nearest(up, bottom)[0]
        for o in others:
            try:
                mine.ConnectTo(o)
            except Exception:
                pass
        pieces = [up] + pieces[2:]
    return pieces[0] if pieces else None


def _wye_into(doc, r, net, made, notes):
    """The drain's last leg into a wye cut into the drop of the unit beside (inside the caller's transaction)."""
    from Autodesk.Revit.DB.Plumbing import PlumbingUtils
    from Autodesk.Revit.DB.Structure import StructuralType
    from odishared.dwvfit import orient
    (pu, pv, pz), (qu, qv, qz), their = net.tee
    P = r.frame.to_world(pu, pv, r.level.Elevation + pz)
    Q = r.frame.to_world(qu, qv, r.level.Elevation + qz)
    sym = _wye_symbol(doc)
    branch = next((e for e in made if isinstance(e, Pipe) and min(q.DistanceTo(P) for q in _ends(e)) < 0.01), None)
    drops = _vertical_at([e for e in B.tagged_elements(their) if isinstance(e, Pipe)], P) if their else []
    host = _mend(doc, drops, their) if drops else None
    if sym is None or branch is None or host is None:
        notes.append(u"Drain: the wye into the other unit's drop was not made; the pipe ends at that drop.")
        return
    a, b = _ends(host)
    if not (min(a.Z, b.Z) + 2.0 / 12.0 < P.Z < max(a.Z, b.Z) - 2.0 / 12.0):
        notes.append(u"Drain: the other unit's drop does not reach the wye's height; the pipe ends beside it.")
        return
    comment = host.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS).AsString()
    other = doc.GetElement(PlumbingUtils.BreakCurve(doc, host.Id, P))
    if other is not None and comment:
        p = other.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if not p.AsString():
            p.Set(comment)                          # the new piece is still the other unit's
        _recount(their, 1)
    pieces = _vertical_at([host, other], P)
    if len(pieces) != 2:
        notes.append(u"Drain: the other unit's drop could not be cut for the wye.")
        return
    upper, lower = pieces
    if not sym.IsActive:
        sym.Activate()
    inst = doc.Create.NewFamilyInstance(P, sym, StructuralType.NonStructural)
    for nm, v in (("Nominal Radius", 0.5 * host.Diameter), ("Branch Diameter", branch.Diameter)):
        q = inst.LookupParameter(nm)
        if q is not None and not q.IsReadOnly:
            q.Set(v)
    doc.Regenerate()
    y = XYZ(Q.X - P.X, Q.Y - P.Y, 0.0).Normalize()
    orient(doc, inst, P, XYZ(0.0, 0.0, -1.0), y)
    wc = MK.connectors(inst)
    for pipe, toward in ((upper, P + XYZ(0, 0, 0.4)), (lower, P - XYZ(0, 0, 0.4)), (branch, P + (Q - P).Normalize() * 0.4)):
        c = min(wc, key=lambda w: w.Origin.DistanceTo(toward))
        wc = [w for w in wc if w is not c]
        e0, e1 = _ends(pipe)
        far = e0 if e0.DistanceTo(P) > e1.DistanceTo(P) else e1
        pipe.Location.Curve = Line.CreateBound(far, c.Origin) if far is e0 else Line.CreateBound(c.Origin, far)
        doc.Regenerate()
        mine = MK.nearest(pipe, c.Origin)[0]
        if mine is not None:
            mine.ConnectTo(c)
    made.append(inst)


def _accessory_edge(net, need_ft):
    """(start, end) indices of the liquid net's edge for the accessories, flow from start to end: of the edges long
    enough, the one nearest the condensing unit (its higher end highest; the longer when even). None when none is."""
    best = None
    for i, j, _s in net.edges:
        p, q = net.pts[i], net.pts[j]
        length = sum((a - b) ** 2 for a, b in zip(p, q)) ** 0.5
        if length < need_ft:
            continue
        s, e = (i, j) if p[2] >= q[2] else (j, i)
        key = (round(max(p[2], q[2]), 3), length)
        if best is None or key > best[0]:
            best = (key, s, e)
    return best[1:] if best else None


def _on(pipe, p, tol=1e-3):
    a, b = _ends(pipe)
    return abs(a.DistanceTo(p) + p.DistanceTo(b) - a.DistanceTo(b)) < tol


def _accessories(doc, r, net, made, notes):
    """The filter-drier, sight glass and solenoid valve in series on the liquid line (accessory_family), on its
    straight run nearest the condensing unit, in flow order (inside the caller's transaction)."""
    from Autodesk.Revit.DB import FamilySymbol
    from Autodesk.Revit.DB.Plumbing import PlumbingUtils
    from Autodesk.Revit.DB.Structure import StructuralType
    from odishared.dwvfit import orient
    from walkincooler import accessory_family as AF
    IN_ = 1.0 / 12.0
    edge = _accessory_edge(net, (AF.START_IN + AF.run_length_in() + 6.0) * IN_)
    if edge is None:
        notes.append(u"Liquid line: no straight run long enough for the filter-drier, sight glass and valve.")
        return
    S = r.frame.to_world(net.pts[edge[0]][0], net.pts[edge[0]][1], r.level.Elevation + net.pts[edge[0]][2])
    E = r.frame.to_world(net.pts[edge[1]][0], net.pts[edge[1]][1], r.level.Elevation + net.pts[edge[1]][2])
    d = (E - S).Normalize()
    pipe = next((e for e in made if isinstance(e, Pipe) and _on(e, S) and _on(e, E)), None)
    syms = {}
    for s in FilteredElementCollector(doc).OfClass(FamilySymbol).OfCategory(BuiltInCategory.OST_PipeAccessory):
        syms.setdefault(s.FamilyName, s)
    if pipe is None or any(a[0] not in syms for a in AF.ACCESSORIES):
        notes.append(u"Liquid line: the filter-drier, sight glass and valve were not placed (no family or no pipe).")
        return
    side = XYZ(-d.Y, d.X, 0.0) if abs(d.Z) < 0.99 else XYZ(1.0, 0.0, 0.0)
    side = side.Normalize()
    at = AF.START_IN
    placed = []
    for name, _t, length, _w, _h, _rgb in AF.ACCESSORIES:
        c = S + d * ((at + 0.5 * length) * IN_)
        at += length + AF.GAP_IN
        if not _on(pipe, c):
            break
        other = doc.GetElement(PlumbingUtils.BreakCurve(doc, pipe.Id, c))
        made.append(other)
        up, down = (pipe, other) if min(q.DistanceTo(S) for q in _ends(pipe)) < min(q.DistanceTo(S) for q in _ends(other)) \
            else (other, pipe)
        sym = syms[name]
        if not sym.IsActive:
            sym.Activate()
        inst = doc.Create.NewFamilyInstance(c, sym, StructuralType.NonStructural)
        q = inst.LookupParameter("Nominal Radius")
        if q is not None and not q.IsReadOnly:
            q.Set(0.5 * pipe.Diameter)
        doc.Regenerate()
        orient(doc, inst, c, d, side)
        wc = MK.connectors(inst)
        for piece, toward in ((up, c - d * 0.5), (down, c + d * 0.5)):
            con = min(wc, key=lambda w: w.Origin.DistanceTo(toward))
            e0, e1 = _ends(piece)
            far = e0 if e0.DistanceTo(c) > e1.DistanceTo(c) else e1
            piece.Location.Curve = Line.CreateBound(far, con.Origin) if far is e0 else Line.CreateBound(con.Origin, far)
            doc.Regenerate()
            mine = MK.nearest(piece, con.Origin)[0]
            if mine is not None:
                mine.ConnectTo(con)
        made.append(inst)
        placed.append(name)
        pipe = down
    if len(placed) < len(AF.ACCESSORIES):
        notes.append(u"Liquid line: only {0} of the accessories fit on the run.".format(len(placed)))


def _sleeves_due(r):
    """True when the drawn pipes need other sleeves than they have: a wall, floor or ceiling was built across them, or
    one they passed through is gone or has moved. The pipes are then due, and are drawn again with their sleeves."""
    els = r.drawn[LINE_ROLE]
    pipes = [e for e in els if isinstance(e, Pipe)]
    if not pipes:
        return False
    try:
        have = sorted(e.ApplicationDataId for e in els if getattr(e, "ApplicationId", None) == SL.APP_ID)
        return have != sorted(sp.sig for sp in SL.specs(B.doc, pipes))
    except Exception:
        return False


def _gap(p, pts):
    """Plan distance from a point to the nearest of pts (a rectangle's corners and middle)."""
    return min(((p.X - q.X) ** 2 + (p.Y - q.Y) ** 2) ** 0.5 for q in pts)


def _to_segment(q, a, b):
    dx, dy = b.X - a.X, b.Y - a.Y
    n = dx * dx + dy * dy
    t = 0.0 if n < 1e-12 else max(0.0, min(1.0, ((q.X - a.X) * dx + (q.Y - a.Y) * dy) / n))
    return ((q.X - a.X - t * dx) ** 2 + (q.Y - a.Y - t * dy) ** 2) ** 0.5


def _roof_edge(roof, centre, pts):
    """Plan distance from pts to the nearest outer edge of the roof's top face(s), or None."""
    v3 = B._view3d()
    if v3 is None:
        return None
    try:
        hit = ReferenceIntersector(roof.Id, FindReferenceTarget.Face, v3).FindNearest(
            XYZ(centre.X, centre.Y, centre.Z + 20.0), XYZ(0.0, 0.0, -1.0))
        face = roof.GetGeometryObjectFromReference(hit.GetReference())
        best = None
        for loop in face.EdgeLoops:
            for e in loop:
                other = [e.GetFace(0), e.GetFace(1)]
                if all(o is not None and o.FaceNormal.Z > 0.5 for o in other):      # a ridge or valley, not an edge
                    continue
                seg = list(e.Tessellate())
                for a, b in zip(seg, seg[1:]):
                    d = min(_to_segment(q, a, b) for q in pts)
                    best = d if best is None else min(best, d)
        return best
    except Exception:
        return None


def _site(r):
    frame, level, ctx = r.frame, r.level, r.ctx
    s = AB.Site()
    for i in ctx["extra_ids"] + ctx["delete_ids"]:
        rp = B.doc.GetElement(i)
        if isinstance(rp, ReferencePlane) and rp.Name.startswith(B.roof_plane_name(u"").rstrip()):
            s.roof_plane_z = rp.GetPlane().Origin.Z - level.Elevation
    p = LY.plan_from(r.vm)
    C = BuiltInCategory
    for t in _instances_named(("thermometer", "temperature alarm"),
                              (C.OST_MechanicalEquipment, C.OST_GenericModel, C.OST_SpecialityEquipment)):
        pt = B._get_element_xy(t)
        if pt is not None:
            rel = pt - frame.origin
            if p.holds(rel.DotProduct(frame.right_vec), rel.DotProduct(frame.back_vec)):
                s.thermometer = True
    cu = next((f for f in r.found if f.role == "COND_UNIT"), None)
    if cu is None:
        return s
    if s.roof_plane_z is None:
        s.roof_plane_z = cu.z0
    for c in MK.connectors(B.doc.GetElement(ElementId(cu.id))):
        if c.Domain == Domain.DomainPiping and c.CoordinateSystem.BasisZ.Z < -0.9:      # down, inside the curb
            rel = c.Origin - frame.origin
            s.cu_ports.append((rel.DotProduct(frame.right_vec), rel.DotProduct(frame.back_vec),
                               c.Origin.Z - level.Elevation))
    q, mid_u, mid_v = cu.rect, 0.5 * (cu.rect.u0 + cu.rect.u1), 0.5 * (cu.rect.v0 + cu.rect.v1)
    pts = [frame.to_world(u, v) for u in (q.u0, mid_u, q.u1) for v in (q.v0, mid_v, q.v1)]
    top = level.Elevation + p.height + p.panel_t
    z, roof = B.find_roof_above(frame, 2.0 * mid_u, 2.0 * mid_v, top)          # straight above the box at the unit
    if roof is not None:
        s.roof_z, s.roof_name = z - level.Elevation, B.get_element_name(roof)
        s.roof_edge_ft = _roof_edge(roof, frame.to_world(mid_u, mid_v, z), pts)
        r.watch.add(B.get_id_val(roof.Id))
    roof_z = level.Elevation + s.roof_plane_z
    for words, cats, attr in (
            (("receptacle", "outlet", "gfci", "duplex"), (C.OST_ElectricalFixtures,), "receptacle_ft"),
            (("intake", "outside air", "outdoor air"), (C.OST_DuctTerminal, C.OST_MechanicalEquipment), "intake_ft")):
        for el in _instances_named(words, cats):
            pt = B._get_element_xy(el)
            if pt is None or not -1.0 < pt.Z - roof_z < 8.0 or B._parse_cooler_tag(el)[0]:     # not a box-top outlet
                continue
            d = _gap(pt, pts)
            if d <= 100.0 and (getattr(s, attr) is None or d < getattr(s, attr)):
                setattr(s, attr, d)
            r.watch.add(B.get_id_val(el.Id))
    return s


NOT_SOLID = (BuiltInCategory.OST_Rooms, BuiltInCategory.OST_MEPSpaces, BuiltInCategory.OST_Areas,
             BuiltInCategory.OST_Mass)


def _blocked(r, cooler_vals):
    """callable(ZoneSpec) -> names of what other elements stand in it."""
    skip = set(B.get_id_val(ElementId(c)) for c in NOT_SOLID)
    m = 1.0 / 12.0                                              # touching its edge is not in it

    def go(z):
        q, z0 = z.rect, r.level.Elevation + z.z0 + m
        h = z.z1 - z.z0 - 2 * m
        if q.w <= 3 * m or q.d <= 3 * m or h <= m:
            return []
        loop = r.frame.make_rect_curveloop(q.u0 + m, q.v0 + m, q.u1 - m, q.v1 - m, z0)
        loops = List[CurveLoop]()
        loops.Add(loop)
        solid = GeometryCreationUtilities.CreateExtrusionGeometry(loops, XYZ.BasisZ, h)
        ps = [c.GetEndPoint(0) for c in loop]
        box = Outline(XYZ(min(p.X for p in ps), min(p.Y for p in ps), z0),
                      XYZ(max(p.X for p in ps), max(p.Y for p in ps), z0 + h))
        names = []
        for e in FilteredElementCollector(B.doc).WhereElementIsNotElementType().WherePasses(
                BoundingBoxIntersectsFilter(box)).WherePasses(ElementIntersectsSolidFilter(solid)):
            cat = e.Category
            if (cat is None or cat.CategoryType != CategoryType.Model or B.get_id_val(cat.Id) in skip
                    or B.get_id_val(e.Id) in cooler_vals or CL.is_zone(e)):
                continue
            r.watch.add(B.get_id_val(e.Id))
            n = u"{0} ({1})".format(cat.Name, B.get_element_name(e) or B.get_id_val(e.Id))
            if n not in names:
                names.append(n)
        return names[:4]
    return go


def find(ids):
    """Context of the placed cooler that one of the elements belongs to, or None (never an untagged wall or group)."""
    for i in ids or ():
        el = B.doc.GetElement(i)
        if el is None:
            continue
        grp = el if isinstance(el, Group) else B.doc.GetElement(el.GroupId)
        if B._parse_cooler_tag(el)[0] or (isinstance(grp, Group) and any(
                B._parse_cooler_tag(B.doc.GetElement(m))[0] for m in grp.GetMemberIds())):
            return B.detect_existing_cooler_selection([i])
    return None


def read(ctx, check=True):
    """Reading of the cooler in ctx (builder.detect_existing_cooler_selection). check=False leaves out the clash
    check: for a caller that only draws or fixes and shows no findings."""
    r = Reading(ctx)
    cid = ctx["cooler_id"]
    if cid not in B._unit_names:
        nm = B.PM.get_text(ctx["door_wall"], B.PM.UNIT_NAME)
        if nm:
            B._unit_names[cid] = nm
    r.vm, _n = B.new_viewmodel(ctx, B.cached_family_options())
    r.vm.keep_door_layout = B.kept_layout_l(ctx["l"]) if ctx.get("l") else {
        "left": ctx.get("bank_left_jamb"), "old_clear_w": ctx.get("old_clear_w"), "side_door_v": ctx.get("side_door_v")}
    r.level = B.doc.GetElement(ctx["door_wall"].LevelId) or B.get_active_level(B.doc.ActiveView)
    r.frame = B.resolve_cooler_frame(r.vm, ctx["door_start_pt"], r.level, ctx["right_vec"], ctx["back_vec"], ctx)
    ids = list(ctx["delete_ids"]) + list(ctx["extra_ids"])
    r.watch = set(B.get_id_val(i) for i in ids)
    if ctx.get("group") is not None:
        r.watch.add(B.get_id_val(ctx["group"].Id))
    cooler_vals = set(r.watch)
    for i in ids:
        el = B.doc.GetElement(i)
        role = B._parse_cooler_tag(el)[1]
        if role in r.drawn:
            r.drawn[role].append(el)
        elif role in ROLES:
            f = _found(el, role, r.frame)
            if f is not None:
                r.found.append(f)
    r.sleeves_due = _sleeves_due(r)
    r.beside = B.neighbours(ctx)
    r.vm.beside = dict((n["side"], n["their_id"]) for n in r.beside)
    r.vm.beside_names = dict((n["side"], n["their_name"]) for n in r.beside)
    r.vm.drain_join = _drain_joins(r)
    r.vm.drain_fed = _drain_fed(r)
    r.vm.sink = _sink(r)
    r.built = AB.evaluate(r.vm, r.found, _site(r), _blocked(r, cooler_vals))
    r.sleeves_due = r.sleeves_due or _wye_due(r)
    b, fr = r.built, r.frame
    at = [B._rnd(x) for x in (fr.origin.X, fr.origin.Y, fr.origin.Z, fr.right_vec.X, fr.right_vec.Y)]
    if b.nets and r.vm.AddLines:
        r.want[LINE_ROLE] = B._sig(at, [(n.system, [[B._rnd(x) for x in p] for p in n.pts], n.edges) for n in b.nets])
    if b.zones and r.vm.AddClearances:
        r.want[ZONE_ROLE] = B._sig(at, [(z.name, z.owner.id, z.status, [B._rnd(x) for x in (
            z.rect.u0, z.rect.v0, z.rect.u1, z.rect.v1, z.z0, z.z1)]) for z in b.zones])
    for n in r.beside:
        if n["shared"] is None:
            b.findings.append(R.Finding(
                "beside_" + n["role"], R.WARN, u"Two panels back to back with {0}".format(n["their_name"]),
                u"One panel is enough between two units. Share keeps the thicker one (a freezer's).", None,
                (u"Share one panel", {"share": [B.get_id_val(n["mine"].Id), B.get_id_val(n["theirs"].Id)]})))
        else:
            door = any(f.role == "SIDE_DOOR" for f in r.found)
            can = n["side"] != "Back" and not r.built.plan.is_l and (
                r.vm.SelectedSideDoor is None or r.vm.SelectedSideDoor.wall != n["side"] or not door)
            b.findings.append(R.Finding(
                "shared_" + n["role"], R.INFO, u"Shares its {0} panel with {1}".format(n["side"].lower(), n["their_name"]),
                u"The panel is that unit's and is counted once. Each unit's drain comes down at the end chosen for it.",
                None, (u"Enter through it", {"enter": n["side"]}) if can else None))
    if SH.has_cave(r.vm):
        cave = [w for w in b.plan.wings if w.cave]
        cooled = any(f.role == "EVAP" and _in_cave(f, cave) for f in r.found)
        b.findings.append(R.Finding(
            "cave", R.INFO if cooled else R.WARN,
            u"Beer cave: customers walk in" + (u"" if cooled else u"; no unit cooler is inside it"),
            u"Customer door 36 in clear, opens from inside without a key (safety release), level floor with no step, "
            u"5 ft turning space inside, lighted, the partition panels keep customers out of the stock side."
            + (u"" if cooled else u" Move a unit cooler into the cave or leave an air opening in a partition."), None))
    _changed_by_hand(r, ctx)
    if check:
        from walkincooler import clash
        b.findings.extend(clash.findings(r, ctx))
    r.missing = B.missing_items(ctx)
    for role, have, want in r.missing:
        n = want - have
        b.findings.append(R.Finding(
            "missing_" + role, R.FAIL, u"{0} {1}{2} missing".format(n, B.ROLE_NAMES[role], u"s" if n > 1 else u""),
            u"{0} of {1} in the model. Add makes {2} again where the layout has {2}; parts you moved stay where "
            u"they are.".format(have, want, u"them" if n > 1 else u"it"), None, (u"Add", {"add_missing": role})))
    for role, what in ((LINE_ROLE, u"Refrigerant and condensate pipes"), (ZONE_ROLE, u"Clearance zones")):
        due = r.due(role)
        if due:
            b.findings.append(R.Finding("due_" + role, R.WARN, u"{0} are {1}".format(what, due),
                                        u"Update pipes and clearances to match the cooler as it stands.", None))
    b.findings.sort(key=lambda f: R.ORDER[f.status])
    return r


def _changed_by_hand(r, ctx):
    """Findings for what differs from the design as the tool would build it, each with the choice to put it back
    or to leave it: ceiling lights lying across the aisle, parts moved away from their place."""
    b, fr = r.built, r.frame
    accepted = set(getattr(r.vm, "accepted", None) or [])
    try:
        across = B.lights_across(B._unit_parts(ctx, ("CEIL_LIGHT",)), B._wing_along(fr, r.vm))
    except Exception:
        across = []
    if across:
        n, left = len(across), "lights_across" in accepted
        b.findings.append(R.Finding(
            "lights_across", R.INFO if left else R.WARN,
            u"{0} ceiling light{1} across the aisle{2}".format(n, u" lies" if n == 1 else u"s lie",
                                                              u" (left so)" if left else u""),
            u"A linear fixture in a cooler is mounted with its length along the aisle, in a row over it: the light "
            u"then reaches both shelf faces and the whole length of the aisle. Across the aisle its ends are over the "
            u"shelves. Recommended: turn them. Leave them only where a fixture has to clear something on the ceiling.",
            "light_rows", (u"Turn along the aisle", {"turn_lights": True}),
            None if left else (u"Leave them", {"accept": "lights_across"})))
        b.findings[-1].left = left
    try:
        moved = B.moved_now(ctx, fr)
    except Exception:
        moved = []
    if moved:
        names, out_of_box, off_aisle = {}, 0, 0
        for m in moved:
            names[m["role"]] = names.get(m["role"], 0) + 1
            u, v = B._local(m["at"], fr)
            if not b.plan.holds(u, v):
                out_of_box += 1
            elif m["role"] == "CEIL_LIGHT" and not any(
                    w.aisle is not None and w.rect_uv(w.aisle).contains(u, v) for w in b.plan.wings):
                off_aisle += 1
        what = u", ".join(u"{0} {1}{2}".format(n, B.ROLE_NAMES[k], u"s" if n > 1 else u"")
                          for k, n in sorted(names.items()))
        bad = out_of_box + off_aisle
        left = "moved" in accepted
        why = []
        if out_of_box:
            why.append(u"{0} now outside the box".format(out_of_box))
        if off_aisle:
            why.append(u"{0} light{1} no longer over the aisle".format(off_aisle, u"" if off_aisle == 1 else u"s"))
        b.findings.append(R.Finding(
            "moved", R.WARN if bad and not left else R.INFO,
            u"Moved by hand: {0}".format(what),
            (u"Recommended: put them back ({0}).".format(u"; ".join(why)) if bad else
             u"Recommended: leave them. They are inside the box and Update keeps them where they are.")
            + u" Put back returns every moved part to where the layout had it.", None,
            (u"Put back as designed", {"reset_moves": True}),
            (u"Leave them", {"accept": "moved"}) if bad and not left else None))
        b.findings[-1].left = left and bool(bad)


# ---------------------------------------------------------------------------------------------------------------------
# Drawing
# ---------------------------------------------------------------------------------------------------------------------
def _in_cave(f, wings):
    """The found part stands in the beer cave: on the corner side of both partitions."""
    u, v = 0.5 * (f.rect.u0 + f.rect.u1), 0.5 * (f.rect.v0 + f.rect.v1)
    for w in wings:
        a = w.to_ab(u, v)[0]
        if (a > w.cave[0]) == (w.corner == "Left"):
            return False
    return True


def _pipe_kit(doc):
    types = list(FilteredElementCollector(doc).OfClass(PipeType))
    src = MK.pick(types, (PIPE_TYPE, "Copper", "Domestic", "Standard"), MK.has_fittings)
    if src is None:
        raise Exception(u"the project has no pipe type")
    have = dict((MK.name_of(s), s) for s in FilteredElementCollector(doc).OfClass(PipingSystemType))
    systems = {}
    for key, name in SYSTEMS.items():
        systems[key] = have.get(name) or PipingSystemType.Create(doc, MEPSystemClassification.OtherPipe, name)
    return MK.copy_type(doc, src, PIPE_TYPE), systems


def _connect_units(doc, r, ends, pts):
    """Connect the lines' open ends to the connections of the unit coolers and the condensing unit that they end on
    (families made before these connections have none). Returns how many were connected."""
    outlets = [c for f in r.found if f.role in ("EVAP", "COND_UNIT")
               for c in MK.connectors(doc.GetElement(ElementId(f.id))) if c.Domain == Domain.DomainPiping]
    done = 0
    for n, es in ends.items():
        for c in outlets:
            if len(es) == 1 and not c.IsConnected and c.Origin.DistanceTo(pts[n]) < 0.02:
                try:
                    end = MK.nearest(es[0][0], pts[n])[0]
                    try:
                        c.Radius = end.Radius               # the connection takes the line's size
                    except Exception:
                        pass
                    end.ConnectTo(c)
                    done += 1
                except Exception:
                    pass
    return done


INSULATION = {"suction": (0.75, 1.0), "condensate": (0.0, 0.5)}     # inches on a cooler's, a freezer's line


def _insulate(doc, r, net, made, notes):
    """Insulation on the suction line (and on a freezer's drain, which is heat traced)."""
    inches = INSULATION.get(net.system, (0.0, 0.0))[1 if r.built.design.bt.frozen else 0]
    if not inches:
        return
    kind = FilteredElementCollector(doc).OfClass(PipeInsulationType).FirstElementId()
    if kind == ElementId.InvalidElementId:
        notes.append(u"{0} line not insulated: the project has no pipe insulation type.".format(net.system.capitalize()))
        return
    n = 0
    for el in made:
        try:
            ins = PipeInsulation.Create(doc, el.Id, kind, inches / 12.0)
            B.PM.stamp_unit(ins, B.unit_id(r.ctx["cooler_id"]), B._unit_names.get(r.ctx["cooler_id"]))
            n += 1
        except Exception:
            pass
    if n:
        notes.append(u"{0} line insulated, {1:g}\".".format(net.system.capitalize(), inches))


def _name_system(r, net, made, k):
    """The line's piping system carries the unit's name, so every unit has systems of its own."""
    name = u"{0} {1}{2}".format(B.unit_id(r.ctx["cooler_id"]), net.system.capitalize(), u" {0}".format(k + 1) if k else u"")
    for el in made:
        try:
            ms = el.MEPSystem
            if ms is not None and ms.Name != name:
                ms.Name = name
            if ms is not None:
                B.PM.stamp_unit(ms, B.unit_id(r.ctx["cooler_id"]), B._unit_names.get(r.ctx["cooler_id"]))
                return
        except Exception:
            pass


def _draw_net(doc, r, net, ptype, system, notes):
    """The net's pipes and fittings; returns the elements made."""
    pts = [r.frame.to_world(u, v, r.level.Elevation + z) for u, v, z in net.pts]
    made, ends, missed = [], {}, 0
    for i, j, size in net.edges:
        el = Pipe.Create(doc, system.Id, ptype.Id, r.level.Id, pts[i], pts[j])
        el.get_Parameter(BuiltInParameter.RBS_PIPE_DIAMETER_PARAM).Set(size / 12.0)
        made.append(el)
        for a, b in ((i, j), (j, i)):
            v = (pts[b] - pts[a]).Normalize()
            ends.setdefault(a, []).append((el, (v.X, v.Y, v.Z)))
    doc.Regenerate()
    for n, es in ends.items():
        if len(es) < 2:
            continue
        try:
            cs = [MK.nearest(el, pts[n])[0] for el, _d in es]
            made.append(MK.join(doc, cs, [d for _e, d in es]))
        except Exception:
            missed += 1
    n = _connect_units(doc, r, ends, pts)
    if net.tee:
        try:
            _wye_into(doc, r, net, made, notes)
        except Exception as ex:
            notes.append(u"Drain: the wye into the other unit's drop was not made ({0}).".format(ex))
    if net.system == "liquid":
        try:
            _accessories(doc, r, net, made, notes)
        except Exception as ex:
            notes.append(u"Liquid line: the filter-drier, sight glass and valve were not placed ({0}).".format(ex))
    if net.system != "condensate":
        want = len([f for f in r.found if f.role == "EVAP" and f.wing == net.wing]) + 1
        if n < want:
            notes.append(u"{0} line: {1} of {2} ends connected to the equipment.".format(net.system.capitalize(), n, want))
    doc.Regenerate()
    _insulate(doc, r, net, list(made), notes)
    have = set(B.get_id_val(e.Id) for e in made if e is not None)
    made += [e for e in _pipe_network(doc, [e for e in made if e is not None], _unit_equipment(doc, r))
             if B.get_id_val(e.Id) not in have and _of_net(e, made)]
    if missed:
        notes.append(u"{0} line: {1} fitting(s) not made; the pipe ends meet there.".format(
            net.system.capitalize(), missed))
    return made


def _of_net(el, made):
    """el is joined to this net (not to another line of the same unit that ends on the same equipment)."""
    mine = set(B.get_id_val(e.Id) for e in made if e is not None)
    for c in MK.connectors(el):
        try:
            for ref in c.AllRefs:
                if B.get_id_val(ref.Owner.Id) in mine:
                    return True
        except Exception:
            pass
    return False


def _tag_all(els, r, role):
    els = [e for e in els if e is not None and e.IsValidObject]
    for e in els:
        B._tag_element(e, r.ctx["cooler_id"], role, "{0}-{1}".format(r.want[role], len(els)))
    return len(els)


def _cl_zone(r, z):
    q = z.rect
    c = r.frame.to_world(0.5 * (q.u0 + q.u1), 0.5 * (q.v0 + q.v1))
    return CL.Zone(z.name, z.kind, (c.X, c.Y), q.w * 12.0, q.d * 12.0, (z.z1 - z.z0) * 12.0, angle=r.frame.rot_angle,
                   owner=NAMES.get(z.owner.role, u"Cooler"), owner_key=z.key, owner_id=z.owner.id, code=z.code,
                   source=SOURCE, status=z.status, offset=z.z0 * 12.0)


def _pipe_network(doc, seeds, equipment):
    """The seeds and the fittings joined straight to them or to the equipment's pipe connections: the ones Revit adds
    by itself (a reducer beside an elbow) are not in what the tool made. One step only, so a pipe somebody else
    connected to the unit is never taken."""
    C = BuiltInCategory
    pipe_cats = set(B.get_id_val(ElementId(c)) for c in (C.OST_PipeFitting,))
    stop = set(B.get_id_val(e.Id) for e in equipment)
    seen, todo = {}, []

    def reach(owner_el):
        for c in MK.connectors(owner_el):
            try:
                if c.Domain != Domain.DomainPiping:
                    continue
                for ref in c.AllRefs:
                    o = ref.Owner
                    k = B.get_id_val(o.Id)
                    if (k in seen or k in stop or o.Category is None
                            or B.get_id_val(o.Category.Id) not in pipe_cats):
                        continue
                    seen[k] = o
            except Exception:
                pass
    for e in seeds:
        if e is not None and e.IsValidObject:
            seen[B.get_id_val(e.Id)] = e
            todo.append(e)
    for e in equipment + todo:
        reach(e)
    return list(seen.values())


def _unit_equipment(doc, r):
    return [e for e in (doc.GetElement(ElementId(f.id)) for f in r.found if f.role in ("EVAP", "COND_UNIT"))
            if e is not None]


def _replace(doc, r, role):
    els = [e for e in r.drawn[role] if e.IsValidObject]
    if role == LINE_ROLE:                       # with what is joined to them and to the unit's equipment
        own = [e for e in els if isinstance(e, Pipe) or (e.Category is not None and B.get_id_val(e.Category.Id) ==
                                                        B.get_id_val(ElementId(BuiltInCategory.OST_PipeFitting)))]
        if own or els:
            have = set(B.get_id_val(e.Id) for e in els)
            els += [e for e in _pipe_network(doc, own, _unit_equipment(doc, r)) if B.get_id_val(e.Id) not in have]
    old = List[ElementId]([e.Id for e in els])
    if old.Count:
        doc.Delete(old)


def sync(r):
    """Draw what is due of the pipes and clearance zones of a fresh reading. Returns what was done, as lines of text."""
    doc, out = B.doc, []
    if r.due(LINE_ROLE) or r.due(ZONE_ROLE):
        B.ensure_unit_params()
    if r.due(LINE_ROLE):
        if any(n.tee for n in r.built.nets) and r.want.get(LINE_ROLE):
            note = ensure_wye(doc)
            if note:
                out.append(note)
        if r.want.get(LINE_ROLE) and any(n.system == "liquid" for n in r.built.nets):
            try:
                from walkincooler import accessory_family as AF
                out += AF.ensure(doc, doc.Application, B._RESOURCES_DIR)
            except Exception as ex:
                out.append(u"Line accessories not loaded ({0}).".format(ex))
        del MK.DROPPED[:]
        with Transaction(doc, "Walk-In Cooler: refrigerant lines") as t:
            t.Start()
            MK.quiet(t)
            _replace(doc, r, LINE_ROLE)
            made = []
            if r.want.get(LINE_ROLE):
                try:
                    ptype, systems = _pipe_kit(doc)
                    seen = {}
                    for net in r.built.nets:
                        part = _draw_net(doc, r, net, ptype, systems[net.system], out)
                        _name_system(r, net, part, seen.get(net.system, 0))
                        seen[net.system] = seen.get(net.system, 0) + 1
                        made += part
                except Exception as ex:
                    out.append(u"Pipes not drawn: {0}.".format(ex))
                try:                                        # a sleeve wherever a pipe passes through a panel
                    doc.Regenerate()
                    slv, count = SL.place(doc, [e for e in made if isinstance(e, Pipe)])
                    for ds, text in slv:
                        B.PM.stamp_unit(ds, B.unit_id(r.ctx["cooler_id"]), B._unit_names.get(r.ctx["cooler_id"]))
                        made.append(ds)
                    if slv:
                        out.append(u"Pipe sleeves: {0} ({1}).".format(len(slv), u", ".join(
                            u"{0} {1}".format(n, k) for k, n in sorted(count.items()))))
                except Exception as ex:
                    out.append(u"Pipe sleeves not placed: {0}.".format(ex))
                _tag_all(made, r, LINE_ROLE)
            t.Commit()
        if made:
            out.append(u"Pipes: {0}.".format(u", ".join(pipe_text(r.built))))
        if MK.DROPPED:
            out.append(u"{0} piece(s) of pipe were too short for their fittings and left out.".format(len(MK.DROPPED)))
    if r.due(ZONE_ROLE):
        kit = CL.get_kit(doc, out) if r.want.get(ZONE_ROLE) else None
        with Transaction(doc, "Walk-In Cooler: clearances") as t:
            t.Start()
            _replace(doc, r, ZONE_ROLE)
            made = []
            if kit is not None:
                CL.place_all(doc, kit, r.level, [_cl_zone(r, z) for z in r.built.zones], out, made)
                _tag_all(made, r, ZONE_ROLE)
            t.Commit()
        if made:
            out.append(u"Clearance zones: {0}.".format(len(made)))
    return out


def pipe_text(built):
    """Short descriptions of the pipes: sizes and lengths."""
    out = []
    for n in built.nets:
        size = u"{0} {1:g}\" OD".format(n.system, n.od_in) if n.system != "condensate" else u"condensate drain 3/4\""
        out.append(size + AB.wing_name(built.plan.wings[n.wing]) + u", " + format_feet_inches(n.length()))
    return out
