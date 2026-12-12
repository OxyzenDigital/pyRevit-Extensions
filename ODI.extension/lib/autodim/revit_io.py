# -*- coding: utf-8 -*-
"""Auto Dimension, Revit side: read grids / elements from a plan view, create the planned dims."""

from Autodesk.Revit.DB import (BuiltInCategory, BuiltInParameter, DatumEnds, ElementOnPhaseStatus, DatumExtentType, Dimension,
                               DimensionStyleType, DimensionType, ElementId, FamilyInstance,
                               FamilyInstanceReferenceType, FilteredElementCollector, Grid, HostObjectUtils,
                               Line, LocationCurve, LocationPoint, PlanarFace, Reference, ReferenceArray,
                               ShellLayerType, SubTransaction, ViewPlan, ViewType, Wall, WallFunction, WallKind,
                               XYZ)

from autodim import planner as PL

PLAN_TYPES = (ViewType.FloorPlan, ViewType.CeilingPlan, ViewType.EngineeringPlan, ViewType.AreaPlan)


def eid(e_id):
    """ElementId -> int on every Revit version (IntegerValue went away in 2026)."""
    try:
        return int(e_id.Value)
    except AttributeError:
        return int(e_id.IntegerValue)


def is_plan(view):
    return isinstance(view, ViewPlan) and view.ViewType in PLAN_TYPES and not view.IsTemplate


def _text(elem, name):
    p = elem.LookupParameter(name)
    try:
        return (p.AsString() or u"") if p else u""
    except Exception:
        return u""


def view_info(view, odi_param):
    """(discipline, sub-discipline, name, ODI Dim Rules) for rules.detect_discipline."""
    return (str(view.Discipline) if hasattr(view, "Discipline") else "",
            _text(view, "Sub-Discipline"), view.Name, _text(view, odi_param))


def parent_scale(doc, view):
    """Scale of the view this one refers back to (a callout's parent), or None."""
    name = _text(view, "Parent View")
    if not name:
        return None
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if not v.IsTemplate and v.Name == name:
            return v.Scale
    return None


def is_ceiling(view):
    return view.ViewType == ViewType.CeilingPlan


def level_name(view):
    return view.GenLevel.Name if view.GenLevel else u""


def view_z(view):
    lvl = view.GenLevel
    return lvl.Elevation if lvl else 0.0


# ---------------------------------------------------------------------------
# Linked models (03_Engine.md section 21)
# ---------------------------------------------------------------------------
# Grids, walls, doors, windows, structure and other families in a loaded Revit link the view shows are read like the
# host's own. Each is wrapped in a LinkedElem: its id is made unique (link k: (k + 1) * LINK_BASE + its id in the link),
# its points, directions and box are in host coordinates and its references are link references a host dimension
# can hold (Reference.CreateLinkReference).
LINK_BASE = 10 ** 12
_LINKED = {}        # synthetic id -> LinkedElem
_LINK_K = {}        # link instance id -> k


class _LinkedId(object):
    def __init__(self, v):
        self.Value = self.IntegerValue = v


class LinkedElem(object):
    """A linked model's element as the host sees it. Anything not overridden is the linked element's own."""

    def __init__(self, li, elem, k=None):
        if k is None:
            k = _LINK_K.setdefault(eid(li.Id), len(_LINK_K))
        self.link, self.elem, self.k = li, elem, k
        self.tf = li.GetTotalTransform()
        self.Id = _LinkedId((k + 1) * LINK_BASE + eid(elem.Id))
        _LINKED[self.Id.Value] = self

    def __getattr__(self, name):
        return getattr(self.elem, name)

    def ref(self, r):
        return r.CreateLinkReference(self.link) if r is not None else None

    def GetReferences(self, t):
        return [self.ref(r) for r in self.elem.GetReferences(t)]

    def GetTransform(self):
        return self.tf.Multiply(self.elem.GetTransform())

    def point(self, p):
        return self.tf.OfPoint(p)

    def vector(self, v):
        return self.tf.OfVector(v)

    @property
    def Host(self):
        h = getattr(self.elem, "Host", None)
        return LinkedElem(self.link, h, self.k) if h is not None else None

    @property
    def Orientation(self):
        return self.tf.OfVector(self.elem.Orientation)

    def curve(self):
        """Its location curve (a grid's line) in host coordinates, or None."""
        c = self.elem.Curve if isinstance(self.elem, Grid) else getattr(self.elem.Location, "Curve", None)
        return c.CreateTransformed(self.tf) if c is not None else None

    def get_Geometry(self, opt):
        """Its geometry moved into host coordinates (points only: the faces keep the link's own references; use
        ref() on them). The options' view, a host view, cannot apply to the link and is dropped."""
        from Autodesk.Revit.DB import Options
        o = Options()
        o.ComputeReferences = opt.ComputeReferences
        o.IncludeNonVisibleObjects = opt.IncludeNonVisibleObjects
        try:
            o.DetailLevel = opt.DetailLevel
        except Exception:
            pass
        g = self.elem.get_Geometry(o)
        return g.GetTransformed(self.tf) if g is not None else None

    def get_BoundingBox(self, view):
        from Autodesk.Revit.DB import BoundingBoxXYZ
        bb = self.elem.get_BoundingBox(None)
        if bb is None:
            return None
        pts = [self.tf.OfPoint(XYZ(x, y, z)) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)
               for z in (bb.Min.Z, bb.Max.Z)]
        out = BoundingBoxXYZ()
        out.Min = XYZ(min(p.X for p in pts), min(p.Y for p in pts), min(p.Z for p in pts))
        out.Max = XYZ(max(p.X for p in pts), max(p.Y for p in pts), max(p.Z for p in pts))
        return out


def is_linked(e):
    return isinstance(e, LinkedElem)


def real(e):
    """The Revit element itself (a linked one unwrapped)."""
    return e.elem if isinstance(e, LinkedElem) else e


def element(doc, i):
    """The element with this id: a host element, or a linked one (read in this run, else found again in its link
    from the id: link k = i // LINK_BASE - 1)."""
    e = _LINKED.get(i)
    if e is not None:
        return e
    if i < LINK_BASE:
        return doc.GetElement(to_id(i))
    from Autodesk.Revit.DB import RevitLinkInstance
    if not _LINK_K:
        for li in FilteredElementCollector(doc).OfClass(RevitLinkInstance):
            _LINK_K.setdefault(eid(li.Id), len(_LINK_K))
    k, j = divmod(i, LINK_BASE)
    for lid, kk in _LINK_K.items():
        if kk != k - 1:
            continue
        li = doc.GetElement(to_id(lid))
        ld = li.GetLinkDocument() if li is not None else None
        le = ld.GetElement(to_id(j)) if ld is not None else None
        return LinkedElem(li, le, kk) if le is not None else None
    return None


def ref_id(r):
    """The id a dimension's reference measures: the host element's, or for a link reference the linked
    element's synthetic id (the same id read_* gives it), so coverage matches both."""
    try:
        le = r.LinkedElementId
        if le is not None and eid(le) > 0:
            k = _LINK_K.setdefault(eid(r.ElementId), len(_LINK_K))
            return (k + 1) * LINK_BASE + eid(le)
    except Exception:
        pass
    return eid(r.ElementId)


def view_links(doc, view):
    """The loaded Revit links the view shows: [RevitLinkInstance]."""
    from Autodesk.Revit.DB import RevitLinkInstance
    out = []
    try:
        lc = doc.Settings.Categories.get_Item(BuiltInCategory.OST_RvtLinks)
        if lc is not None and view.GetCategoryHidden(lc.Id):
            return out
    except Exception:
        pass
    for li in FilteredElementCollector(doc, view.Id).OfClass(RevitLinkInstance):
        try:
            if li.GetLinkDocument() is None or li.IsHidden(view):
                continue
        except Exception:
            continue
        _LINK_K.setdefault(eid(li.Id), len(_LINK_K))
        out.append(li)
    return out


def _view_outline(doc, view, li):
    """The view's plan extent and depth (crop and view range) as a BoundingBoxIntersectsFilter in the link's
    coordinates, or None when the view has no level."""
    from Autodesk.Revit.DB import BoundingBoxIntersectsFilter, Outline, PlanViewPlane
    lvl = view.GenLevel
    if lvl is None:
        return None
    z = lvl.Elevation
    lo, hi = z - 4.0, z + 10.0
    try:
        vr = view.GetViewRange()
        top = doc.GetElement(vr.GetLevelId(PlanViewPlane.TopClipPlane))
        bot = doc.GetElement(vr.GetLevelId(PlanViewPlane.ViewDepthPlane))
        if top is not None:
            hi = top.Elevation + vr.GetOffset(PlanViewPlane.TopClipPlane)
        if bot is not None:
            lo = bot.Elevation + vr.GetOffset(PlanViewPlane.ViewDepthPlane)
    except Exception:
        pass
    big = 1.0e6
    x0, y0, x1, y1 = -big, -big, big, big
    if view.CropBoxActive:
        cb = view.CropBox
        pts = [cb.Transform.OfPoint(XYZ(x, y, 0)) for x in (cb.Min.X, cb.Max.X) for y in (cb.Min.Y, cb.Max.Y)]
        x0, y0 = min(p.X for p in pts), min(p.Y for p in pts)
        x1, y1 = max(p.X for p in pts), max(p.Y for p in pts)
    inv = li.GetTotalTransform().Inverse
    pts = [inv.OfPoint(XYZ(x, y, zz)) for x in (x0, x1) for y in (y0, y1) for zz in (min(lo, hi), max(lo, hi))]
    ol = Outline(XYZ(min(p.X for p in pts), min(p.Y for p in pts), min(p.Z for p in pts)),
                 XYZ(max(p.X for p in pts), max(p.Y for p in pts), max(p.Z for p in pts)))
    return BoundingBoxIntersectsFilter(ol)


def link_collector(doc, view, li):
    """A collector of the link's elements the view shows. Revit's own (host view + link) collector first; where it
    finds nothing (a view Revit has not drawn yet), the link's elements within the view's crop and range."""
    try:
        col = FilteredElementCollector(doc, view.Id, li.Id)
        if col.WhereElementIsNotElementType().GetElementCount():
            return FilteredElementCollector(doc, view.Id, li.Id)
    except Exception:
        pass
    flt = _view_outline(doc, view, li)
    col = FilteredElementCollector(li.GetLinkDocument())
    return col.WherePasses(flt) if flt is not None else col


def linked_in_view(doc, view, cls=None, bic=None):
    """[LinkedElem] of the given class / category in the links the view shows."""
    out = []
    for li in view_links(doc, view):
        col = link_collector(doc, view, li)
        if bic is not None:
            col = col.OfCategory(bic)
        col = col.WhereElementIsNotElementType()
        if cls is not None:
            col = col.OfClass(cls)
        out += [LinkedElem(li, e) for e in col]
    return out


def linked_grids(doc, view):
    """[LinkedElem] of the grids of the links the view shows. Grids are datums: all of them, not only those in the
    view's range."""
    out = []
    for li in view_links(doc, view):
        out += [LinkedElem(li, g) for g in FilteredElementCollector(li.GetLinkDocument()).OfClass(Grid)]
    return out


def read_arc_grids(doc, view):
    """Host arc grids the view shows -> ([PL.ArcGrid], {id: grid})."""
    from Autodesk.Revit.DB import Arc
    import math
    out, by_id = [], {}
    for g in FilteredElementCollector(doc, view.Id).OfClass(Grid):
        try:
            curves = list(g.GetCurvesInView(DatumExtentType.ViewSpecific, view))
            crv = curves[0] if curves else g.Curve
        except Exception:
            crv = g.Curve
        if not isinstance(crv, Arc):
            continue
        c = crv.Center
        e0, e1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
        a0 = math.atan2(e0.Y - c.Y, e0.X - c.X)
        a1 = math.atan2(e1.Y - c.Y, e1.X - c.X)
        if crv.Normal.Z < 0:
            a0, a1 = a1, a0
        while a1 <= a0:
            a1 += 2 * math.pi
        out.append(PL.ArcGrid(eid(g.Id), (c.X, c.Y), crv.Radius, a0, a1, g.Name))
        by_id[eid(g.Id)] = g
    return out, by_id


def _style_type(doc, style):
    for t in FilteredElementCollector(doc).OfClass(DimensionType):
        try:
            if t.StyleType == style:
                return t
        except Exception:
            continue
    return None


def place_curved(doc, view, grids, grid_by_id, off_ft, z):
    """Curved grids and walls (decided 2026-12-11): concentric arc grids on a radial string, each pair of radial
    grids by angle (planner.arc_grid_dims), and each curved wall's radius (its interior face). Call inside a
    transaction. Returns (made, notes)."""
    from Autodesk.Revit.DB import AngularDimension, Arc, RadialDimension
    from System.Collections.Generic import List
    arcs, arc_by_id = read_arc_grids(doc, view)
    made, notes = 0, []
    ang_t = _style_type(doc, DimensionStyleType.Angular)
    for x in PL.arc_grid_dims(arcs, [g for g in grids if not getattr(g, "linked", False)], off_ft):
        try:
            if x["kind"] == "radial":
                arr = ReferenceArray()
                for i in x["refs"]:
                    arr.Append(Reference(arc_by_id[i]))
                (x0, y0), (x1, y1) = x["p0"], x["p1"]
                d = doc.Create.NewDimension(view, Line.CreateBound(XYZ(x0, y0, z), XYZ(x1, y1, z)), arr)
            else:
                if ang_t is None:
                    notes.append(u"No angular dimension type in the project: radial grids not dimensioned")
                    break
                refs = List[Reference]()
                for i in x["refs"]:
                    refs.Add(Reference(grid_by_id[i]))
                c = XYZ(x["c"][0], x["c"][1], z)
                arc = Arc.Create(c, x["r"], x["a0"], x["a1"], XYZ.BasisX, XYZ.BasisY)
                d = AngularDimension.Create(doc, view, arc, refs, ang_t)
            if d is not None:
                made += 1
        except Exception as ex:
            notes.append(u"Curved grids: {0} string not placed ({1})".format(x["kind"], ex))
    for w in FilteredElementCollector(doc, view.Id).OfClass(Wall):
        crv = getattr(w.Location, "Curve", None)
        if crv is None or isinstance(crv, Line) or not is_new(w, view):
            continue
        d = None
        try:
            for side in (ShellLayerType.Interior, ShellLayerType.Exterior):
                for r in HostObjectUtils.GetSideFaces(w, side):
                    try:
                        d = RadialDimension.Create(doc, view, r, False)
                    except Exception:
                        d = None
                    if d is not None:
                        break
                if d is not None:
                    break
        except Exception:
            d = None
        if d is not None:
            made += 1
        else:
            notes.append(u"Curved wall {0}: no face Revit takes a radius to".format(eid(w.Id)))
    return made, notes


def _same_line(a0, a1, b0, b1, tol=1.0 / 96):
    """Do the two plan segments lie on one line (within tol)?"""
    u = PL.unit((a1[0] - a0[0], a1[1] - a0[1]))
    v = PL.unit((b1[0] - b0[0], b1[1] - b0[1]))
    if not PL.parallel(u, v, 1e-3):
        return False
    return abs(u[0] * (b0[1] - a0[1]) - u[1] * (b0[0] - a0[0])) < tol


def grid_reference(doc, g):
    """A grid's reference for a host dimension. A linked grid's plain Reference cannot hold one; its line's can."""
    if isinstance(g, LinkedElem):
        s = g.ref(Reference(g.elem)).ConvertToStableRepresentation(doc)
        return Reference.ParseFromStableRepresentation(doc, s + u":0:LINEAR")
    return Reference(g)


# ---------------------------------------------------------------------------
# Read
# ---------------------------------------------------------------------------
def read_grids(doc, view):
    """Straight grids visible in the view, with their in-view ends and bubbles. Arc grids are skipped."""
    out, by_id, skipped = [], {}, 0
    for g in FilteredElementCollector(doc, view.Id).OfClass(Grid):
        try:
            curves = list(g.GetCurvesInView(DatumExtentType.ViewSpecific, view))
            crv = curves[0] if curves else g.Curve
        except Exception:
            crv = g.Curve
        if not isinstance(crv, Line):
            skipped += 1
            continue
        p0, p1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
        try:
            b0 = g.IsBubbleVisibleInView(DatumEnds.End0, view)
            b1 = g.IsBubbleVisibleInView(DatumEnds.End1, view)
        except Exception:
            b0 = b1 = True
        gl = PL.GridLine(eid(g.Id), (p0.X, p0.Y), (p1.X, p1.Y), b0, b1, g.Name)
        out.append(gl)
        by_id[gl.id] = g
    # linked grids, unless the host has the same grid (copy / monitor)
    for g in linked_grids(doc, view):
        crv = g.curve()
        if not isinstance(crv, Line):
            skipped += 1
            continue
        p0, p1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
        if any(_same_line(h.p0, h.p1, (p0.X, p0.Y), (p1.X, p1.Y)) for h in out if not getattr(h, "linked", False)):
            continue
        gl = PL.GridLine(g.Id.Value, (p0.X, p0.Y), (p1.X, p1.Y), True, True, g.Name)
        gl.linked = True
        out.append(gl)
        by_id[gl.id] = g
    return out, by_id, skipped


def read_items(doc, view, categories):
    """Family instances of the given BuiltInCategory names visible in the view."""
    out, by_id = [], {}
    for name in categories:
        bic = getattr(BuiltInCategory, name, None)
        if bic is None:
            continue
        col = list(FilteredElementCollector(doc, view.Id).OfCategory(bic)
                   .WhereElementIsNotElementType().OfClass(FamilyInstance))
        col += linked_in_view(doc, view, FamilyInstance, bic)
        for inst in col:
            if not is_new(inst, view):
                continue                        # existing to remain / demolished: not set out here
            tr = inst.GetTransform()
            it = PL.Item(eid(inst.Id), (tr.Origin.X, tr.Origin.Y),
                         (tr.BasisX.X, tr.BasisX.Y), (tr.BasisY.X, tr.BasisY.Y), name)
            out.append(it)
            by_id[it.id] = inst
    return out, by_id


def item_context(doc, view, items, by_id):
    """Set room, room_area and z_lo on lean items from their Revit elements: the room (in the view's phase) at
    the element's bounding-box centre, and the element's bottom above the view's level. Returns the count set."""
    from Autodesk.Revit.DB import BoundingBoxXYZ
    try:
        phase = doc.GetElement(view.get_Parameter(BuiltInParameter.VIEW_PHASE).AsElementId())
    except Exception:
        phase = None
    try:
        z0 = view.GenLevel.Elevation
    except Exception:
        z0 = 0.0
    from Autodesk.Revit.DB import SpatialElementBoundaryOptions
    n, bounds = 0, {}
    for it in items:
        e = by_id.get(it.id)
        if e is None:
            continue
        try:
            bb = e.get_BoundingBox(None)
        except Exception:
            bb = None
        if bb is None:
            continue
        it.z_lo = bb.Min.Z - z0
        it.size = max(bb.Max.X - bb.Min.X, bb.Max.Y - bb.Min.Y)
        try:
            host = e.Host
            it.ceiling = host is not None and host.Category is not None and                 host.Category.Id.Value == int(BuiltInCategory.OST_Ceilings)
            if host is not None and hasattr(host, "Orientation") and hasattr(host, "WallType"):
                it.host_n = (host.Orientation.X, host.Orientation.Y)
            elif host is not None:
                # face-based (hung on a wall face, wall backing or other model face): its Z axis is the face normal
                bz = e.GetTransform().BasisZ
                if abs(bz.Z) < 0.01:
                    it.host_n = (bz.X, bz.Y)
        except Exception:
            pass
        p = XYZ((bb.Min.X + bb.Max.X) / 2.0, (bb.Min.Y + bb.Max.Y) / 2.0, z0 + 1.0)
        try:
            room = doc.GetRoomAtPoint(p, phase) if phase is not None else doc.GetRoomAtPoint(p)
        except Exception:
            room = None
        if room is not None and room.Area > 0:
            it.room, it.room_area = eid(room.Id), room.Area
            rid = it.room
            if rid not in bounds:
                ws = set()
                try:
                    for loop in room.GetBoundarySegments(SpatialElementBoundaryOptions()):
                        for sg in loop:
                            ws.add(eid(sg.ElementId))
                except Exception:
                    ws = None
                bounds[rid] = ws
            it.room_walls = bounds[rid]
        n += 1
    return n


def existing_dims(doc, view):
    """(key, a, b) for every linear dimension already in the view, for planner.drop_existing (in the view's frame
    in elevations and sections)."""
    frame = view_frame(view)
    out = []
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv = d.Curve
            refs = d.References
        except Exception:
            continue
        if crv is None or refs is None or not isinstance(crv, Line):
            continue
        ids = frozenset(ref_id(r) for r in refs)
        o, v = crv.Origin, crv.Direction
        out.append((ids, to2d(frame, o), to2d(frame, o.Add(v))))
    return out


def existing_records(doc, view):
    """Every linear dimension in the view for planner.reconcile: (id, key, a, b, [(segment index, override)])."""
    frame = view_frame(view)
    out = []
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv = d.Curve
            refs = d.References
        except Exception:
            continue
        if crv is None or refs is None or not isinstance(crv, Line):
            continue
        overs = []
        try:
            segs = [d.Segments.get_Item(i) for i in range(d.NumberOfSegments)] if d.NumberOfSegments > 1 else [d]
            for i, s in enumerate(segs):
                if s.ValueOverride:
                    overs.append((i, s.ValueOverride))
        except Exception:
            pass
        o, v = crv.Origin, crv.Direction
        out.append((eid(d.Id), frozenset(ref_id(r) for r in refs), to2d(frame, o), to2d(frame, o.Add(v)), overs))
    return out


def do_reconcile(doc, view, acts):
    """Carry out planner.reconcile's actions (inside the Apply transaction). Returns the lines listing each
    change: what was done to which dimension."""
    from Autodesk.Revit.DB import ElementTransformUtils
    lines = []
    gone = set()
    frame = view_frame(view)
    for act, did, data in acts:
        d = doc.GetElement(to_id(did))
        if d is None or did in gone:
            continue
        try:
            txt = d.ValueString if d.NumberOfSegments <= 1 else u"{0} segments".format(d.NumberOfSegments)
        except Exception:
            txt = u""
        try:
            if act == "move":
                v = _n3(frame, PL.unit(data)).Multiply((data[0] ** 2 + data[1] ** 2) ** 0.5)
                ElementTransformUtils.MoveElement(doc, d.Id, v)
                lines.append(u"Moved dimension {0} ({1}) onto the planned line".format(did, txt))
            elif act in ("duplicate", "rebuild"):
                doc.Delete(d.Id)
                gone.add(did)
                lines.append(u"Took out dimension {0} ({1}): {2}".format(
                    did, txt, u"a copy of {0}".format(data) if act == "duplicate" else u"rebuilt as a fuller string"))
            elif act == "correct":
                seg = d.Segments.get_Item(data) if d.NumberOfSegments > 1 else d
                was = seg.ValueOverride
                seg.ValueOverride = u""
                lines.append(u"Dimension {0}: typed value {1} cleared, it reads {2} again".format(
                    did, was, seg.ValueString))
        except Exception as ex:
            lines.append(u"Could not {0} dimension {1}: {2}".format(act, did, ex))
    return lines


def dim_kinds(doc, view):
    """Every linear dimension in the view for lean.off_purpose: [{"id", "kinds" (what it references: "wall",
    "grid", "door", "item", "other"), "note" (its Above / Below / Prefix / Suffix text), "text" (its values as
    shown), "pt" (the middle of its line, in plan)}]. A reference into a linked model is read in the link."""
    from Autodesk.Revit.DB import FamilyInstance, Grid, Level, RevitLinkInstance, Wall
    shell_cats = set(int(c) for c in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows,
                                      BuiltInCategory.OST_CurtainWallPanels, BuiltInCategory.OST_CurtainWallMullions))

    def kind(e):
        if e is None:
            return "other"
        if isinstance(e, Wall):
            return "wall"
        if isinstance(e, (Grid, Level)):
            return "grid"
        try:
            cat = e.Category.Id.Value if e.Category is not None else None
        except Exception:
            cat = None
        if cat in shell_cats:
            return "door" if isinstance(e, FamilyInstance) else "wall"
        return "item" if isinstance(e, FamilyInstance) else "other"
    out = []
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv, refs = d.Curve, d.References
            if refs is None or not isinstance(crv, Line):
                continue
            kinds = set()
            for r in refs:
                e = doc.GetElement(r.ElementId)
                if isinstance(e, RevitLinkInstance) and r.LinkedElementId != ElementId.InvalidElementId:
                    ld = e.GetLinkDocument()
                    e = ld.GetElement(r.LinkedElementId) if ld is not None else None
                kinds.add(kind(e))
            segs = list(d.Segments) if d.NumberOfSegments > 1 else [d]
            note = u" ".join((s_.Below or u"") + u" " + (s_.Above or u"") + u" " + (s_.Prefix or u"") + u" " +
                             (s_.Suffix or u"") for s_ in segs)
            text = u", ".join(s_.ValueString or u"" for s_ in segs[:3]) + (u", ..." if len(segs) > 3 else u"")
            o = d.Origin if d.NumberOfSegments <= 1 else segs[len(segs) // 2].Origin
            out.append({"id": eid(d.Id), "kinds": sorted(kinds), "note": note, "text": text, "pt": (o.X, o.Y)})
        except Exception:
            continue
    return out


def given_dims(doc, view):
    """[(element id, (dx, dy))] for each element a linear dimension in the view already measures, and its
    direction: the engine counts those as located (lean.build given). What the dimension's notes locate counts
    too, so running the tool again adds nothing it placed before:
      TYP.        every instance of the same family type as a referenced instance;
      n @ spacing the elements of the same category between that segment's ends (located by the count)."""
    from Autodesk.Revit.DB import FamilyInstance
    out = []
    insts = None
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv = d.Curve
            refs = d.References
        except Exception:
            continue
        if crv is None or refs is None or not isinstance(crv, Line):
            continue
        v = crv.Direction
        vv = (v.X, v.Y)
        ids = [ref_id(r) for r in refs]
        for k in ids:
            out.append((k, vv))
        segs = list(d.Segments) if d.NumberOfSegments > 1 else [d]
        texts = [((s_.Below or u"") + u" " + (s_.Above or u"") + u" " + (s_.Suffix or u"")).upper() for s_ in segs]
        typ = any(u"TYP" in t for t in texts)
        reps = [k for k, s_ in enumerate(segs) if u"@" in (s_.ValueOverride or u"")]
        if not typ and not reps:
            continue
        if insts is None:
            insts = ([e for e in FilteredElementCollector(doc, view.Id).OfClass(FamilyInstance)] +
                     linked_in_view(doc, view, FamilyInstance))
        els = [e for e in (element(doc, i) for i in ids) if e is not None]

        def sym(e):                                 # a type id, kept apart per model (ids repeat across links)
            return (getattr(e, "k", None), eid(e.Symbol.Id))
        if typ:
            syms = set(sym(e) for e in els if isinstance(real(e), FamilyInstance))
            for e in insts:
                if sym(e) in syms:
                    out.append((eid(e.Id), vv))
        if reps:
            o = crv.Origin
            cats = set(e.Category.Id.Value for e in els if e is not None and e.Category is not None)
            if d.NumberOfSegments > 1:
                ends = [(segs[k].Origin - o).DotProduct(v) for k in reps]
                halfs = [(segs[k].Value or 0.0) / 2.0 for k in reps]
                spans = [(c - h, c + h) for c, h in zip(ends, halfs)]
            else:
                c = (d.Origin - o).DotProduct(v)
                spans = [(c - d.Value / 2.0, c + d.Value / 2.0)]
            for e in insts:
                if e.Category is None or e.Category.Id.Value not in cats:
                    continue
                lp = getattr(e.Location, "Point", None)
                if lp is None:
                    continue
                if is_linked(e):
                    lp = e.point(lp)
                q = lp - o
                t = q.DotProduct(v)
                perp = (q - v.Multiply(t))
                if (perp.X ** 2 + perp.Y ** 2) ** 0.5 > 10.0:
                    continue
                if any(a + 1.0 / 96 < t < b - 1.0 / 96 for a, b in spans):
                    out.append((eid(e.Id), vv))
    return out


def oc_noted(doc, view):
    """True when a text note in the view already gives a spacing on centre (O.C.)."""
    from Autodesk.Revit.DB import TextNote
    for t in FilteredElementCollector(doc, view.Id).OfClass(TextNote):
        txt = (t.Text or u"").upper().replace(u" ", u"")
        if u"O.C." in txt or u"ONCENT" in txt:
            return True
    return False


def sheet_point(vp, view, p2):
    """A point of the view (its 2D: plan XY, or the elevation / section frame) on the sheet the viewport is on.
    Revit's projection-to-sheet transform takes the view's crop coordinates on paper (model feet / scale);
    viewports without one (legends) go by the box centre."""
    fr = view_frame(view)
    cb = view.CropBox
    q = cb.Transform.Inverse.OfPoint(_pt3(fr, p2, 0.0))
    s = float(view.Scale or 1)
    if vp.HasViewportTransforms():
        return vp.GetProjectionToSheetTransform().OfPoint(XYZ(q.X / s, q.Y / s, 0.0))
    bc = vp.GetBoxCenter()
    cx, cy = (cb.Min.X + cb.Max.X) / 2.0, (cb.Min.Y + cb.Max.Y) / 2.0
    return XYZ(bc.X + (q.X - cx) / s, bc.Y + (q.Y - cy) / s, 0.0)


def from_sheet(vp, view, s):
    """A sheet point back in the view's model space (sheet_point's inverse): where an activated viewport's
    window zooms."""
    cb = view.CropBox
    sc = float(view.Scale or 1)
    if vp.HasViewportTransforms():
        q = vp.GetProjectionToSheetTransform().Inverse.OfPoint(s)
        return cb.Transform.OfPoint(XYZ(q.X * sc, q.Y * sc, 0.0))
    bc = vp.GetBoxCenter()
    cx, cy = (cb.Min.X + cb.Max.X) / 2.0, (cb.Min.Y + cb.Max.Y) / 2.0
    return cb.Transform.OfPoint(XYZ(cx + (s.X - bc.X) * sc, cy + (s.Y - bc.Y) * sc, 0.0))


def elements_box(doc, view, ids):
    """The 2D box (view frame) of the elements as the view shows them, or None."""
    fr = view_frame(view)
    bs = []
    for i in ids:
        e = element(doc, i)
        b = box2d(fr, e.get_BoundingBox(view)) if e is not None else None
        if b is not None:
            bs.append(b)
    if not bs:
        return None
    return (min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs))


_CFG = "ODI_AutoDimension"


def _cfg_key(doc):
    import re
    return "dimtype_" + re.sub(r"[^A-Za-z0-9]", "_", doc.Title or u"project")


def chosen_dim_type(doc):
    """The dimension type picked in the window for this project ("" = none picked: the rule set's, else the
    project's default)."""
    try:
        from pyrevit import script
        return script.get_config(_CFG).get_option(_cfg_key(doc), u"") or u""
    except Exception:
        return u""


def choose_dim_type(doc, name):
    """Save the window's pick for this project ("" clears it)."""
    from pyrevit import script
    cfg = script.get_config(_CFG)
    setattr(cfg, _cfg_key(doc), name or u"")
    script.save_config()


def _type_label(t):
    try:
        return t.LookupParameter("Type Name").AsString() or t.Name
    except Exception:
        return getattr(t, "Name", u"")


def linear_dim_types(doc):
    """Names of the project's linear dimension types, sorted."""
    out = []
    for t in FilteredElementCollector(doc).OfClass(DimensionType):
        try:
            nm = _type_label(t)
            arc = u"ARC LENGTH" in ((t.FamilyName or u"") + u" " + (nm or u"")).upper()
            if t.StyleType == DimensionStyleType.Linear and not arc:
                out.append(nm)
        except Exception:
            continue
    return sorted(set(x for x in out if x))


def default_dim_type_name(doc, rule_name=u""):
    """What strings are placed with when nothing is picked: the rule set's type, else the project's default."""
    if rule_name and find_dim_type(doc, rule_name, use_choice=False) is not None:
        return rule_name
    try:
        from Autodesk.Revit.DB import ElementTypeGroup
        t = doc.GetElement(doc.GetDefaultElementTypeId(ElementTypeGroup.LinearDimensionType))
        return _type_label(t) if t is not None else u""
    except Exception:
        return u""


def dim_type_usage(doc, view):
    """{type name: [dimension ids]} for the linear dimensions in the view."""
    from Autodesk.Revit.DB import DimensionShape
    out = {}
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            if d.DimensionShape != DimensionShape.Linear:
                continue
            t = doc.GetElement(d.GetTypeId())
        except Exception:
            continue
        out.setdefault(_type_label(t) if t is not None else u"?", []).append(eid(d.Id))
    return out


def find_dim_type(doc, name, use_choice=True):
    """The linear dimension type to place strings with: the one picked in the window for this project, else
    `name` (the rule set's), else None (Revit's default)."""
    if use_choice:
        name = chosen_dim_type(doc) or name
    if not name:
        return None
    for t in FilteredElementCollector(doc).OfClass(DimensionType):
        try:
            if t.StyleType == DimensionStyleType.Linear and t.LookupParameter("Type Name").AsString() == name:
                return t
        except Exception:
            continue
    return None


def dim_type_by_words(doc, words):
    """The first linear dimension type (by name) whose name has one of words, or None."""
    if not words:
        return None
    for name in linear_dim_types(doc):
        if any(w in name.upper() for w in words):
            return find_dim_type(doc, name, use_choice=False)
    return None


def ruleset_dim_type(doc, rs):
    """What a rule set's strings are placed with: the window's pick, else the rule set's named type, else the
    project's type its words name (structural), else None (Revit's default)."""
    t = find_dim_type(doc, rs.dim_type)
    if t is None and not chosen_dim_type(doc):
        t = dim_type_by_words(doc, getattr(rs, "dim_words", ()))
    return t


# ---------------------------------------------------------------------------
# Write
# ---------------------------------------------------------------------------
_INST_REF = {
    "LR": FamilyInstanceReferenceType.CenterLeftRight,
    "FB": FamilyInstanceReferenceType.CenterFrontBack,
    "C": FamilyInstanceReferenceType.CenterLeftRight,
    "L": FamilyInstanceReferenceType.Left,
    "R": FamilyInstanceReferenceType.Right,
    "TB": FamilyInstanceReferenceType.CenterElevation,
    "T": FamilyInstanceReferenceType.Top,
    "B": FamilyInstanceReferenceType.Bottom,
}
NEAR_FT = 0.25              # plans: an item's own plane or face this near its planned position will do (create)
FRAME_REACH_FT = 0.75       # elevations: an item's box edge (trim, frame) to its own plane (sill, head, side)


def read_rows(doc, items, by_id, min_n=3, tol=0.05):
    """Set .row on lean items that are arrays of equal elements in a line (a banquet table row family): line-based
    families or families named ARRAY. The members are found in the geometry: three or more solids of the same
    volume whose centres lie on one line at equal spacing (the largest such group, e.g. the table tops).
    Returns the number of rows read."""
    from autodim import lean as LN
    from Autodesk.Revit.DB import GeometryInstance, Options, Solid
    n_rows = 0
    for it in items:
        e = by_id.get(it.id)
        if e is None:
            continue
        name = (it.label or u"").upper()
        if not (isinstance(e.Location, LocationCurve) or u"ARRAY" in name):
            continue
        solids = []

        def walk(geo):
            for o in geo:
                if isinstance(o, GeometryInstance):
                    walk(o.GetInstanceGeometry())
                elif isinstance(o, Solid) and o.Volume > 1e-4:
                    c = o.ComputeCentroid()
                    solids.append((o.Volume, (c.X, c.Y)))
        try:
            walk(e.get_Geometry(Options()))
        except Exception:
            continue
        groups = {}
        for v, c in solids:
            groups.setdefault(round(v, 3), []).append(c)
        for v in sorted(groups, reverse=True):
            pts = groups[v]
            if len(pts) < min_n:
                continue
            a = min(pts)
            b = max(pts, key=lambda p: (p[0] - a[0]) ** 2 + (p[1] - a[1]) ** 2)
            L = ((b[0] - a[0]) ** 2 + (b[1] - a[1]) ** 2) ** 0.5
            if L < 1e-3:
                continue
            ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
            if any(abs(-(p[0] - a[0]) * uy + (p[1] - a[1]) * ux) > tol for p in pts):
                continue
            pts = sorted(pts, key=lambda p: (p[0] - a[0]) * ux + (p[1] - a[1]) * uy)
            gaps = [((q[0] - p[0]) ** 2 + (q[1] - p[1]) ** 2) ** 0.5 for p, q in zip(pts, pts[1:])]
            if max(gaps) - min(gaps) > tol:
                continue
            it.row = LN.Row(pts, sum(gaps) / len(gaps))
            n_rows += 1
            break
    return n_rows


def item_planes(items, by_id):
    """Set no_center ("LR" / "FB": centre planes the family lacks) and box (its outline in plan, the corners of
    its solids' convex hull) on lean items. An L-shaped countertop has neither centre plane: the engine then
    measures it at a face. Returns the number of items lacking a plane."""
    from Autodesk.Revit.DB import GeometryInstance, Options, Solid
    n = 0
    for it in items:
        e = by_id.get(it.id)
        if not isinstance(real(e), FamilyInstance):
            continue
        miss = tuple(k for k, t in (("LR", FamilyInstanceReferenceType.CenterLeftRight),
                                    ("FB", FamilyInstanceReferenceType.CenterFrontBack))
                     if not list(e.GetReferences(t)))
        if not miss:
            continue
        pts = []

        def walk(geo):
            for o in geo:
                if isinstance(o, GeometryInstance):
                    walk(o.GetInstanceGeometry())
                elif isinstance(o, Solid) and o.Volume > 1e-6:
                    for ed in o.Edges:
                        for p in (ed.AsCurve().GetEndPoint(0), ed.AsCurve().GetEndPoint(1)):
                            pts.append((round(p.X, 6), round(p.Y, 6)))
        try:
            walk(e.get_Geometry(Options()))
        except Exception:
            pts = []
        it.no_center = miss
        it.box = _hull(list(set(pts))) if pts else None
        n += 1
    return n


def item_extents(items, by_id):
    """Set ext = (x0, y0, x1, y1) on lean items: the plan extent of the element's solids (a banquet array runs
    to its chair backs; clearance circles and other lines do not count), for planner.aisle_dims. Only elements
    whose family axes lie along the project's X / Y are read: a clear width across a turned element is not a
    plain X or Y distance. Returns the number set."""
    from Autodesk.Revit.DB import GeometryInstance, Options, Solid
    n = 0
    for it in items:
        it.ext = None
        e = by_id.get(it.id)
        if not isinstance(real(e), FamilyInstance) or min(abs(it.bx[0]), abs(it.bx[1])) > 1e-3:
            continue
        box = [None, None, None, None]

        def walk(geo):
            for o in geo:
                if isinstance(o, GeometryInstance):
                    walk(o.GetInstanceGeometry())
                elif isinstance(o, Solid) and o.Volume > 1e-6:
                    for ed in o.Edges:
                        crv = ed.AsCurve()
                        for p in list(crv.Tessellate()):
                            if box[0] is None:
                                box[0], box[1], box[2], box[3] = p.X, p.Y, p.X, p.Y
                            else:
                                box[0], box[1] = min(box[0], p.X), min(box[1], p.Y)
                                box[2], box[3] = max(box[2], p.X), max(box[3], p.Y)
        try:
            walk(e.get_Geometry(Options()))
        except Exception:
            continue
        if box[0] is not None:
            it.ext = tuple(box)
            n += 1
    return n


def _hull(pts):
    """Convex hull of 2D points (monotone chain)."""
    pts = sorted(pts)
    if len(pts) < 3:
        return pts

    def cross(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])
    lo, hi = [], []
    for p in pts:
        while len(lo) >= 2 and cross(lo[-2], lo[-1], p) <= 0:
            lo.pop()
        lo.append(p)
    for p in reversed(pts):
        while len(hi) >= 2 and cross(hi[-2], hi[-1], p) <= 0:
            hi.pop()
        hi.append(p)
    return lo[:-1] + hi[:-1]


def face_reference(doc, view, inst, pos, nrm, z=0.0, tol=1.0 / 64, frame=None):
    """A reference on the element's face at `pos` along nrm: a family plane there (Left, Right, Front, Back or
    any other, found by probe_reference), else a planar face of its geometry across nrm. Ceilings, walls, roofs
    and floors have no family planes: their faces only."""
    ref = probe_reference(doc, view, inst, pos, nrm, z, tol, frame) if hasattr(inst, "GetReferences") else None
    if ref is not None:
        return ref
    N = _n3(frame, nrm)
    from Autodesk.Revit.DB import GeometryInstance, Options, PlanarFace, Solid
    opt = Options()
    opt.ComputeReferences = True
    lk = inst if isinstance(inst, LinkedElem) else None
    if lk is None:
        opt.View = view
    best = []

    def walk(geo, tr):
        for o in geo:
            if isinstance(o, GeometryInstance):
                # the family's own (symbol) faces: Revit keeps a dimension to them; references read from the
                # instance geometry are often dropped when the transaction commits
                walk(o.GetSymbolGeometry(), o.Transform if tr is None else tr.Multiply(o.Transform))
            elif isinstance(o, Solid):
                for f in o.Faces:
                    if not isinstance(f, PlanarFace) or f.Reference is None:
                        continue
                    fn = f.FaceNormal if tr is None else tr.OfVector(f.FaceNormal)
                    fo = f.Origin if tr is None else tr.OfPoint(f.Origin)
                    fn = lk.vector(fn) if lk else fn
                    if abs(fn.DotProduct(N)) < 0.999:
                        continue
                    d = abs(_pos(frame, lk.point(fo) if lk else fo, nrm) - pos)
                    if d <= tol:
                        best.append((d, -f.Area, lk.ref(f.Reference) if lk else f.Reference))
    walk((lk.elem if lk else inst).get_Geometry(opt), None)
    best.sort(key=lambda b: (b[0], b[1]))
    return best[0][2] if best else None


def plane_at(doc, ref, pos, nrm, tol=1.0 / 64, frame=None):
    """True when the reference is a plane across the plan direction nrm at pos (read from a temporary sketch plane
    made on it, rolled back)."""
    from Autodesk.Revit.DB import SketchPlane
    st = SubTransaction(doc)
    st.Start()
    try:
        pl = SketchPlane.Create(doc, ref).GetPlane()
        return abs(pl.Normal.DotProduct(_n3(frame, nrm))) >= 0.999 and abs(_pos(frame, pl.Origin, nrm) - pos) <= tol
    except Exception:
        return False
    finally:
        st.RollBack()


class DropBadDims(object):
    """A failures preprocessor for the apply transaction: a dimension Revit cannot keep (a reference that became
    invalid) is deleted and reported instead of rolling back the whole apply. Other errors are left to Revit."""

    def __init__(self):
        self.dropped = []

    def make(self):
        from Autodesk.Revit.DB import IFailuresPreprocessor, FailureProcessingResult, FailureSeverity
        owner = self

        class _P(IFailuresPreprocessor):
            def PreprocessFailures(self, fa):
                for f in fa.GetFailureMessages():
                    if f.GetSeverity() == FailureSeverity.Warning:
                        continue
                    if u"dimension reference" in (f.GetDescriptionText() or u"") and f.HasResolutions():
                        owner.dropped += [i.Value for i in f.GetFailingElementIds() if i.Value > 0]
                        fa.ResolveFailure(f)
                return FailureProcessingResult.Continue
        return _P()


_PROBED = {}
_INST_REF_ALL = (FamilyInstanceReferenceType.CenterLeftRight, FamilyInstanceReferenceType.CenterFrontBack,
                 FamilyInstanceReferenceType.Left, FamilyInstanceReferenceType.Right,
                 FamilyInstanceReferenceType.Front, FamilyInstanceReferenceType.Back,
                 FamilyInstanceReferenceType.Top, FamilyInstanceReferenceType.Bottom,
                 FamilyInstanceReferenceType.CenterElevation,
                 FamilyInstanceReferenceType.StrongReference, FamilyInstanceReferenceType.WeakReference)


def probe_reference(doc, view, inst, pos, nrm, z=0.0, tol=1.0 / 64, frame=None):
    """The reference of a family instance whose plane lies at `pos` along the plan direction nrm (model feet).
    Family planes have no readable position, so each is read once from a temporary sketch plane made on it, in a
    sub-transaction that is rolled back. (Measuring with temporary dimensions instead leaves Revit failures behind
    for references that cannot hold a dimension, and they sink the commit.) Cached per instance and direction."""
    from Autodesk.Revit.DB import SketchPlane
    key = (eid(inst.Id), round(nrm[0], 4), round(nrm[1], 4), eid(view.Id) if frame is not None else None)
    N = _n3(frame, nrm)
    found = _PROBED.get(key)
    if found is None:
        found = []
        refs, seen = [], set()
        for t in _INST_REF_ALL:
            for r in inst.GetReferences(t):
                k = r.ConvertToStableRepresentation(doc)
                if k not in seen:
                    seen.add(k)
                    refs.append(r)
        st = SubTransaction(doc)
        st.Start()
        try:
            for r in refs:
                try:
                    pl = SketchPlane.Create(doc, r).GetPlane()
                except Exception:
                    continue
                if abs(pl.Normal.DotProduct(N)) < 0.999:
                    continue            # not a plane across this direction
                found.append((_pos(frame, pl.Origin, nrm), r))
        finally:
            st.RollBack()
        _PROBED[key] = found
    best = None
    for p, r in found:
        if abs(p - pos) <= tol and (best is None or abs(p - pos) < best[0]):
            best = (abs(p - pos), r)
    return best[1] if best else None


def _reference(ref, grids, items, walls=None):
    if ref[0] == "grid":
        g = grids[ref[1]]
        if hasattr(g, "GetPlaneReference"):     # a level (elevations and sections)
            return g.GetPlaneReference()
        return grid_reference(g.Document if not isinstance(g, LinkedElem) else g.link.Document, g)
    if ref[0] in ("wall", "edge", "panel", "cw"):
        return (walls or {}).get((ref[1], ref[2]))
    inst = items[ref[1]]
    if len(ref) < 3 or ref[2] not in _INST_REF:
        return None
    refs = list(inst.GetReferences(_INST_REF[ref[2]]))
    return refs[0] if refs else None


def create(doc, view, dim, grids, items, dim_type, z, walls=None):
    """Create one planned Dim. Returns the Dimension, or raises with the reason."""
    arr = ReferenceArray()
    frame = view_frame(view)          # elevations / sections: the string lies in the view plane
    nrm = tuple(getattr(dim, "u", None) or ())
    at_u = list(getattr(dim, "at_u", None) or ())
    dim.value_tol = 0.0               # how far a reference may sit from its planned position (wrong_values)
    for i, r in enumerate(dim.refs):
        if r[0] == "item" and nrm and len(at_u) == len(dim.refs):
            # a centre plane must lie across the string where the plan put it: some families assign
            # Center (Front/Back) to a plane that cannot hold this dimension, and Revit drops it at commit
            ref = _reference(r, grids, items, walls)
            if frame is not None and len(r) > 2 and r[2] in ("T", "B"):     # the plane at the planned height first
                exact = probe_reference(doc, view, items[r[1]], at_u[i], nrm, z, frame=frame)
                if exact is not None:
                    arr.Append(exact)
                    continue
            if frame is not None and ref is not None and len(r) > 2 and r[2] in ("T", "B") and                     plane_at(doc, ref, at_u[i], nrm, tol=FRAME_REACH_FT, frame=frame):
                arr.Append(ref)             # the family's own sill / head (Bottom / Top) plane near its box edge
                dim.value_tol = max(dim.value_tol, FRAME_REACH_FT)
                continue
            if ref is None or not plane_at(doc, ref, at_u[i], nrm, frame=frame):
                ref = probe_reference(doc, view, items[r[1]], at_u[i], nrm, z, frame=frame) or                     face_reference(doc, view, items[r[1]], at_u[i], nrm, z, frame=frame)
            if ref is None and frame is not None:      # elevations: the box edge is trim; its nearest own plane
                ref = probe_reference(doc, view, items[r[1]], at_u[i], nrm, z, tol=FRAME_REACH_FT, frame=frame)
                dim.value_tol = max(dim.value_tol, FRAME_REACH_FT)
            if ref is None and frame is None:
                # plans: the family's own plane or face within 3" of the planned position (a centre plane a little
                # off the middle of its box, a top that overhangs its base); the string reads what it measures
                own = _reference(r, grids, items, walls)
                if own is not None and plane_at(doc, own, at_u[i], nrm, tol=NEAR_FT):
                    ref = own
                else:
                    ref = face_reference(doc, view, items[r[1]], at_u[i], nrm, z, tol=NEAR_FT)
                dim.value_tol = max(dim.value_tol, NEAR_FT)
            if ref is None:
                raise ValueError(u"element {0}: no reference plane across this string at its centre".format(r[1]))
            arr.Append(ref)
            continue
        if r[0] == "arr":
            ref = probe_reference(doc, view, items[r[1]], r[3], r[4], z, frame=frame)
            if ref is None:
                raise ValueError(u"row {0}: the family has no reference plane through its {1}".format(
                    r[1], u"centreline" if r[2] == "row" else u"end member"))
        elif r[0] == "open" and len(r) > 3:
            # an opening edge: the family plane at the opening's edge (a door's Left / Right planes are often
            # the outside of its frame), else its Left / Right plane
            ref = probe_reference(doc, view, items[r[1]], r[3], r[4], z, frame=frame) or _reference(r[:3], grids, items, walls)
        elif r[0] == "main":
            # a main's centreline: read when the string is made (a view-geometry reference taken before the grid
            # ends moved does not hold)
            ref = centreline_reference(items[r[1]], view)
            if ref is None:
                raise ValueError(u"main {0}: no centreline to dimension to".format(r[1]))
        elif r[0] == "tile":
            # a tile pattern line: the floor's top face + "/k"
            ref = tile_line_ref(doc, (walls or {})[(r[1], "top")], r[2])
        elif r[0] == "fedge":
            ref = (walls or {}).get((r[1], r[2]))
        elif r[0] == "cedge":
            # a casework edge: the family plane there (Left / Right / Front / Back), else the face there, else
            # the family's own Left / Right plane
            ref = probe_reference(doc, view, items[r[1]], r[3], r[4], z, frame=frame) or                 face_reference(doc, view, items[r[1]], r[3], r[4], z, frame=frame)
            if ref is None:     # doors and pulls stand proud of the box: its own plane within 3"
                ref = probe_reference(doc, view, items[r[1]], r[3], r[4], z, tol=0.25, frame=frame)
                dim.value_tol = max(dim.value_tol, 0.25)
            if ref is None and r[2] in ("L", "R"):
                ref = _reference(("item", r[1], r[2]), grids, items, walls)
                dim.value_tol = max(dim.value_tol, 1.0)
            if ref is None:
                raise ValueError(u"casework {0}: no reference at its edge".format(r[1]))
        elif r[0] == "face":
            ref = face_reference(doc, view, items[r[1]], r[3], r[4], z, frame=frame)
            if ref is None and getattr(dim, "exact", False):    # a clear width is never measured to a face near by
                raise ValueError(u"element {0}: no flat face at its edge to measure a clear width to".format(r[1]))
            if ref is None:     # rounded corners, an overhanging top: its own plane or face within 3"
                ref = face_reference(doc, view, items[r[1]], r[3], r[4], z, tol=NEAR_FT, frame=frame)
                dim.value_tol = max(dim.value_tol, NEAR_FT)
            if ref is None:
                raise ValueError(u"element {0}: no face to measure to where its outline ends".format(r[1]))
        else:
            ref = _reference(r, grids, items, walls)
        if ref is None:
            raise ValueError(u"element {0} has no center reference plane".format(r[1]))
        arr.Append(ref)
    a, b = _pt3(frame, dim.a, z), _pt3(frame, dim.b, z)
    if a.DistanceTo(b) < 1e-3:
        raise ValueError(u"zero-length dimension line")
    line = Line.CreateBound(a, b)
    if dim_type is not None:
        d = doc.Create.NewDimension(view, line, arr, dim_type)
    else:
        d = doc.Create.NewDimension(view, line, arr)
    if d is not None and getattr(dim, "overrides", None):
        set_overrides(doc, d, dim.overrides)
    for i, (cnt, s) in sorted((getattr(dim, "oc", None) or {}).items()):
        try:        # a row's spacing as a note below the segment that locates its end member
            from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils
            text = u"@ {0} O.C.".format(UnitFormatUtils.Format(doc.GetUnits(), SpecTypeId.Length, s, False))
            seg = d.Segments.get_Item(i) if d.NumberOfSegments > 1 else d
            seg.Below = text
        except Exception:
            pass
    for i, (cnt, s) in sorted((getattr(dim, "each", None) or {}).items()):
        try:        # equal curtain wall bays: their count and width below the total opening
            from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils
            text = u"{0} @ {1}".format(cnt, UnitFormatUtils.Format(doc.GetUnits(), SpecTypeId.Length, s, False))
            seg = d.Segments.get_Item(i) if d.NumberOfSegments > 1 else d
            seg.Below = text
        except Exception:
            pass
    for i in sorted(getattr(dim, "pm", None) or ()):
        try:        # a segment that ends on an existing wall: the field condition may differ (app.mark_existing)
            seg = d.Segments.get_Item(i) if d.NumberOfSegments > 1 else d
            seg.Suffix = u" \u00b1"
        except Exception:
            pass
    if d is not None and dim.note:
        try:      # the note goes below the first segment (CLEAR)
            if d.NumberOfSegments > 1:
                d.Segments.get_Item(0).Below = dim.note
            else:
                d.Below = dim.note
        except Exception:
            pass
    return d


def wrong_values(doc, view, d, dim, z):
    """Lines for the report when a placed dimension does not read what the plan has (planner.value_errors), else
    []. Only strings that carry their planned positions (at_u) are checked. dim.value_tol is the slack create()
    allowed itself when it took a plane near, not at, the planned position."""
    at_u = list(getattr(dim, "at_u", None) or ())
    if len(at_u) != len(dim.refs) or len(at_u) < 2:
        return []
    frame = view_frame(view)
    a, b = _pt3(frame, dim.a, z), _pt3(frame, dim.b, z)
    way = b.Subtract(a).Normalize()
    try:
        if d.NumberOfSegments > 1:
            segs = sorted(((s.Origin.Subtract(a).DotProduct(way), s.Value) for s in d.Segments), key=lambda r: r[0])
            vals = [v for _t, v in segs]
        else:
            vals = [d.Value]
    except Exception:
        return []
    if any(v is None for v in vals):
        return []
    errs = PL.value_errors(at_u, vals, 1.0 / 32 + getattr(dim, "value_tol", 0.0))
    if not errs:
        return []
    from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils

    def fmt(x):
        return UnitFormatUtils.Format(doc.GetUnits(), SpecTypeId.Length, x, False)
    if errs[0][0] < 0:
        return [u"{0} segments where the plan has {1}".format(errs[0][2], errs[0][1])]
    return [u"reads {0} where the plan has {1}".format(fmt(v), fmt(e)) for _i, e, v in errs]


def place_short_text(d, min_len):
    """Move the text of segments shorter than min_len (model feet: what the text needs at the view scale) off the
    witness lines, as a drafter drags it: the first and last segment's text past the end of the string, an inner
    one's above the line (staggered when two in a row are short). Returns the number moved."""
    line = d.Curve
    try:
        u = line.Direction.Normalize()
    except Exception:
        return 0
    segs = [d.Segments.get_Item(i) for i in range(d.NumberOfSegments)] if d.NumberOfSegments > 1 else [d]
    n, moved, last_up = len(segs), 0, -2
    for i, s in enumerate(segs):
        v = s.Value
        if v is None or v >= min_len or not s.IsTextPositionAdjustable():
            continue
        tp, o = s.TextPosition, s.Origin
        off = tp - o
        side = XYZ(-u.Y, u.X, 0)
        if off.DotProduct(side) < 0:
            side = side.Negate()
        gap = 0.15 * min_len
        if i == n - 1:
            s.TextPosition = tp + u.Multiply(v / 2.0 + min_len / 2.0 + gap)
        elif i == 0:
            s.TextPosition = tp - u.Multiply(v / 2.0 + min_len / 2.0 + gap)
        else:
            lift = 0.45 * min_len * (2 if i == last_up + 1 else 1)
            s.TextPosition = tp + side.Multiply(lift)
            last_up = i
        moved += 1
    return moved


def _dim_text_size(d, scale):
    """(text height, gap from the line) in model feet for a dimension's type."""
    h, g = 3.0 / 32 / 12, 1.0 / 32 / 12
    try:
        t = d.DimensionType
        h = t.get_Parameter(BuiltInParameter.TEXT_SIZE).AsDouble()
        p = t.get_Parameter(BuiltInParameter.TEXT_DIST_TO_LINE)
        if p is not None:
            g = p.AsDouble()
    except Exception:
        pass
    return h * scale, g * scale


def _seg_text(s):
    txt = getattr(s, "ValueOverride", None) or s.ValueString or u""
    return (getattr(s, "Prefix", None) or u"") + txt + (getattr(s, "Suffix", None) or u"")


def _seg_below(s):
    """The longer of a segment's Above / Below notes (Revit stacks them with the value text)."""
    return max([(getattr(s, a, None) or u"") for a in ("Below", "Above")], key=len)


def _note_box(note, scale):
    """The box a text note's text covers (model feet): from its insertion point (Coord: the top of the text, at
    its left, centre or right by its horizontal alignment), its width and its lines."""
    from Autodesk.Revit.DB import HorizontalTextAlignment
    try:
        h = note.TextNoteType.get_Parameter(BuiltInParameter.TEXT_SIZE).AsDouble() * scale
        w = note.Width * scale
        try:
            factor = note.TextNoteType.get_Parameter(BuiltInParameter.TEXT_WIDTH_SCALE).AsDouble() or 1.0
        except Exception:
            factor = 1.0
        from autodim import textfit as TF
        lines = TF.wrapped_lines(note.Text or u"", w, h, factor)
        c, b, up = note.Coord, note.BaseDirection, note.UpDirection
        al = note.HorizontalAlignment
        x0 = 0.0 if al == HorizontalTextAlignment.Left else (-w / 2.0 if al == HorizontalTextAlignment.Center else -w)
        tall = h * 1.5 * lines
        fr = frame_of(note)
        pts = [to2d(fr, c + b.Multiply(x) + up.Multiply(y)) for x in (x0, x0 + w) for y in (0.0, -tall)]
    except Exception:
        return None
    return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


MODEL_OBSTACLES = (BuiltInCategory.OST_PlumbingFixtures, BuiltInCategory.OST_Furniture,
                   BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_Casework,
                   BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows, BuiltInCategory.OST_Stairs,
                   BuiltInCategory.OST_Columns, BuiltInCategory.OST_StructuralColumns)
LAST_TEXT = {}


def model_obstacles(doc, view):
    """Plan boxes of what dimension text should not sit on: each straight wall's footprint, and the extents of
    fixtures, furniture, equipment, casework, doors and their swings, windows, stairs and columns in the view."""
    out = []
    fr = view_frame(view)
    for w in list(FilteredElementCollector(doc, view.Id).OfClass(Wall)) + (
            linked_in_view(doc, view, Wall) if fr is None else []):
        if fr is not None:
            break               # an elevation shows walls face on: they are the background, not obstacles
        crv = w.curve() if is_linked(w) else getattr(w.Location, "Curve", None)
        if not isinstance(crv, Line):
            continue
        p, q, half = crv.GetEndPoint(0), crv.GetEndPoint(1), w.Width / 2.0
        d = q - p
        if abs(d.X) > 1e-6 and abs(d.Y) > 1e-6:
            continue            # at an angle: its bounding box would cover the room it crosses
        out.append((min(p.X, q.X) - half, min(p.Y, q.Y) - half, max(p.X, q.X) + half, max(p.Y, q.Y) + half))
    for bic in MODEL_OBSTACLES:
        for e in (list(FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType()) +
                  (linked_in_view(doc, view, bic=bic) if fr is None else [])):
            try:
                bb = e.get_BoundingBox(view)
            except Exception:
                bb = None
            if bb is not None:
                out.append(box2d(fr, bb))
    return out


def dim_texts(d, scale):
    """A linear dimension's segment texts as textfit.Texts: ([(Text, segment, up, h, z)], line box) or None.
    Revit reads text left to right, or bottom to top: its "up" is fixed by the line's direction, and TextPosition
    is the text's foot in that frame, whichever side of the line the text sits on."""
    from autodim import textfit as TF
    try:
        crv = d.Curve
    except Exception:
        return None
    if not isinstance(crv, Line):
        return None
    fr = frame_of(d)                 # elevations / sections: all in the view's 2D
    u = crv.Direction.Normalize()
    u2 = PL.unit(dir2d(fr, u))
    segs = [d.Segments.get_Item(i) for i in range(d.NumberOfSegments)] if d.NumberOfSegments > 1 else [d]
    h, g = _dim_text_size(d, scale)
    out, ends = [], []
    for i, s in enumerate(segs):
        v, o, tp = s.Value, s.Origin, s.TextPosition
        if v is None or o is None or tp is None:
            continue
        o2 = to2d(fr, o)
        ends += [(o2[0] - u2[0] * v / 2.0, o2[1] - u2[1] * v / 2.0), (o2[0] + u2[0] * v / 2.0, o2[1] + u2[1] * v / 2.0)]
        ur = u2 if (u2[0] > 1e-6 or (abs(u2[0]) <= 1e-6 and u2[1] > 0)) else (-u2[0], -u2[1])
        up2 = (-ur[1], ur[0])               # Revit reads left to right, or bottom to top
        up = _n3(fr, up2)
        t2 = to2d(fr, tp)
        c = (t2[0] + up2[0] * h / 2.0, t2[1] + up2[1] * h / 2.0)
        side = (-u2[1], u2[0])
        rel = (c[0] - o2[0], c[1] - o2[1])
        if rel[0] * side[0] + rel[1] * side[1] < 0:
            side = (-side[0], -side[1])
        note = _seg_below(s)
        w = 0.62 * h * max(len(_seg_text(s)), len(note), 1)
        a = rel[0] * u2[0] + rel[1] * u2[1]
        t = TF.Text((eid(d.Id), i), c, u2, side, w, h,
                    rel[0] * side[0] + rel[1] * side[1], (-v / 2.0 - a, v / 2.0 - a),
                    2 if len(segs) == 1 else (-1 if i == 0 else (1 if i == len(segs) - 1 else 0)), eid(d.Id),
                    below=2.0 * h if note else 0.0, down=(-up2[0], -up2[1]))
        out.append((t, s, up, h, tp))
    line = None
    if ends:
        xs = sorted(ends, key=lambda p: p[0] * u2[0] + p[1] * u2[1])
        line = TF.line_box(xs[0], xs[-1], 0.02 * h)
    return out, line


def arrange_text(doc, view, new_dims, gap_in=1.0 / 32, write=True):
    """Move the text of the new dimensions off other text, tags and dimension lines in the view, and where a
    spot allows it off walls, fixtures and door swings too (textfit). Existing dimensions and annotations stay put
    and are obstacles. Returns (moved, stuck); LAST_TEXT["on_model"] counts texts left on model geometry."""
    from autodim import textfit as TF
    from Autodesk.Revit.DB import TextNote
    scale = view.Scale
    fr = view_frame(view)
    new_ids = set(eid(d.Id) for d in new_dims if d is not None and d.IsValidObject)
    obstacles, texts, where = [], [], {}
    for e in FilteredElementCollector(doc, view.Id).OfClass(TextNote):
        b = _note_box(e, scale)        # a note's bounding box runs far past its text: measure the text
        if b is not None:
            obstacles.append(b)
    # tags are not obstacles: dimension text comes first, and Manage Annotations moves the tags off it
    for bic in (BuiltInCategory.OST_GenericAnnotation,):
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            bb = e.get_BoundingBox(view)
            if bb is not None:
                obstacles.append(box2d(fr, bb))
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        got = dim_texts(d, scale)
        if got is None:
            continue
        new = eid(d.Id) in new_ids
        for t, s, up, h, z in got[0]:
            if new and s.IsTextPositionAdjustable():
                texts.append(t)
                where[t.key] = (s, up, h, z)
            else:
                obstacles.append(t.box())
        if got[1] is not None:
            obstacles.append((got[1], eid(d.Id)))
    rep = {}
    moved, stuck = TF.arrange(texts, obstacles, gap_in / 12.0 * scale, soft=model_obstacles(doc, view), report=rep)
    LAST_TEXT["on_model"] = len(rep.get("on_model", ()))
    LAST_TEXT["moves"] = dict((k, (round(c[0], 3), round(c[1], 3))) for k, c in moved.items())
    if not write:
        return len(moved), len(stuck)
    for key, c in moved.items():
        s, up, h, tp = where[key]
        s.TextPosition = at2(fr, tp, c) - up.Multiply(h / 2.0)
    return len(moved), len(stuck)


def override_text(doc, o):
    """"EQ", or "n @ spacing" with the spacing in the project's length units."""
    if o == "EQ":
        return u"EQ"
    from Autodesk.Revit.DB import SpecTypeId, UnitFormatUtils
    return u"{0} @ {1}".format(o[1], UnitFormatUtils.Format(doc.GetUnits(), SpecTypeId.Length, o[2], False))


def set_overrides(doc, d, overrides):
    """Write segment text overrides (EQ / n @ spacing). The value stays live; nothing is constrained.
    Returns the number written."""
    n = 0
    for i, o in overrides.items():
        text = override_text(doc, o)
        try:
            if d.NumberOfSegments > 1:
                d.Segments.get_Item(i).ValueOverride = text
            else:
                d.ValueOverride = text
            n += 1
        except Exception:
            pass
    return n


# ---------------------------------------------------------------------------
# Walls: finish and core face references
# ---------------------------------------------------------------------------
# Revit's API gives no core-face reference, but a wall answers to "<UniqueId>:-9999:<n>" references the way
# the dimension tool picks them: n = 0, 1 the wall centerline, then from n = 2 the layer boundaries inside the
# wall from the exterior inward (one per distinct plane, zero-width membranes share one), then core center,
# interior face, exterior face. The index is worked out from the compound structure and checked once per
# wall type and side with a throw-away dimension; a type that does not check out falls back to its finish face.
CORE_TOL = 1.0 / 256.0 / 12.0


def _layer_cuts(cs):
    """(core exterior face, core interior face, total width, distinct inner boundaries), all as distances
    from the exterior face."""
    widths = [cs.GetLayerWidth(i) for i in range(cs.LayerCount)]
    total = sum(widths)
    k0, k1 = cs.GetFirstCoreLayerIndex(), cs.GetLastCoreLayerIndex()
    if k0 < 0 or k1 < 0:
        return 0.0, total, total, []
    inner, acc = [], 0.0
    for w in widths[:-1]:
        acc += w
        if CORE_TOL < acc < total - CORE_TOL and not any(abs(acc - b) < CORE_TOL for b in inner):
            inner.append(acc)
    return sum(widths[:k0]), sum(widths[:k1 + 1]), total, inner


def _side_face(wall, side):
    """(Reference, its position along the wall's Orientation) of the wall's finish face on that side, or
    (None, None). A linked wall's: a link reference, in host coordinates."""
    w = real(wall)
    refs = list(HostObjectUtils.GetSideFaces(w, side))
    if not refs:
        return None, None
    face = w.GetGeometryObjectFromReference(refs[0])
    if not isinstance(face, PlanarFace):
        return refs[0], None
    org = wall.point(face.Origin) if isinstance(wall, LinkedElem) else face.Origin
    o = wall.Orientation
    ref = wall.ref(refs[0]) if isinstance(wall, LinkedElem) else refs[0]
    return ref, org.X * o.X + org.Y * o.Y


def _core_ref(doc, wall, idx):
    """A wall's layer boundary face idx (2, 3, ...): "{UniqueId}:-9999:{idx}" read in the wall's own document
    (a linked wall's then made a link reference)."""
    s = u"{0}:-9999:{1}".format(wall.UniqueId, idx)
    if isinstance(wall, LinkedElem):
        try:
            return wall.ref(Reference.ParseFromStableRepresentation(wall.Document, s))
        except Exception:
            return None
    return Reference.ParseFromStableRepresentation(doc, s)


def _check_core_ref(doc, view, wall, ext_ref, core_ref, off, o, z):
    """Throw-away dimension from the exterior face to the candidate core face: must read `off`."""
    loc = wall.curve() if isinstance(wall, LinkedElem) else wall.Location.Curve
    m = loc.Evaluate(0.5, True)
    a = XYZ(m.X - o[0] * 5, m.Y - o[1] * 5, z)
    b = XYZ(m.X + o[0] * 5, m.Y + o[1] * 5, z)
    if core_ref is None:
        return False
    arr = ReferenceArray()
    arr.Append(ext_ref)
    arr.Append(core_ref)
    st = SubTransaction(doc)
    st.Start()
    try:
        d = doc.Create.NewDimension(view, Line.CreateBound(a, b), arr)
        ok = d is not None and d.Value is not None and abs(d.Value - off) < 0.002
    except Exception:
        ok = False
    st.RollBack()
    return ok


def _yes(elem, name):
    p = elem.LookupParameter(name) if name else None
    try:
        return bool(p and p.HasValue and p.AsInteger() == 1)
    except Exception:
        return False


def _type_name(wt):
    p = wt.LookupParameter("Type Name")
    return p.AsString() if p else str(eid(wt.Id))


def _end_faces(w, p0, p1, near_ft=0.15):
    """A straight wall's end faces: {"end0" / "end1": (position along its canonical run direction, Reference)}
    for each end of its location line that has a planar face across the run there (a free or butt end)."""
    from Autodesk.Revit.DB import Options, Solid, GeometryInstance
    d = (p1[0] - p0[0], p1[1] - p0[1])
    L = (d[0] ** 2 + d[1] ** 2) ** 0.5
    if L < 1e-6:
        return {}
    u = PL.canon((d[0] / L, d[1] / L))
    t0, t1 = p0[0] * u[0] + p0[1] * u[1], p1[0] * u[0] + p1[1] * u[1]
    opt = Options()
    opt.ComputeReferences = True
    lk = w if isinstance(w, LinkedElem) else None
    try:
        geo = real(w).get_Geometry(opt)
    except Exception:
        return {}
    found = {}

    def walk(g):
        for o in g:
            if isinstance(o, GeometryInstance):
                walk(o.GetInstanceGeometry())
            elif isinstance(o, Solid):
                for f in o.Faces:
                    if not isinstance(f, PlanarFace) or f.Reference is None:
                        continue
                    nv = lk.vector(f.FaceNormal) if lk else f.FaceNormal
                    if abs(nv.X * u[0] + nv.Y * u[1]) < 0.999:
                        continue
                    org = lk.point(f.Origin) if lk else f.Origin
                    pos = org.X * u[0] + org.Y * u[1]
                    for k, t in (("end0", t0), ("end1", t1)):
                        if abs(pos - t) <= near_ft and (k not in found or abs(pos - t) < abs(found[k][0] - t)):
                            found[k] = (pos, lk.ref(f.Reference) if lk else f.Reference)
    try:
        walk(geo)
    except Exception:
        return {}
    return found


def read_walls(doc, view, z, datum_param=None):
    """Straight basic walls in the view -> (PWalls, {(wall id, face name): Reference}, notes).
    Face names: "ext", "int" (finish faces), "core_ext", "core_int" (core boundary faces), "end0" / "end1" (the
    end faces, where Revit has one at that end of the location line).
    Must run inside a transaction (the per-type check makes a throw-away dimension)."""
    pwalls, refs, notes = [], {}, []
    checked, noted = {}, set()
    curved = 0
    n_linked = 0
    for w in list(FilteredElementCollector(doc, view.Id).OfClass(Wall)) + linked_in_view(doc, view, Wall):
        wt = w.WallType
        if wt.Kind != WallKind.Basic:
            continue
        loc = w.Location
        if not isinstance(loc, LocationCurve) or not isinstance(loc.Curve, Line):
            curved += 1
            continue
        lk = isinstance(w, LinkedElem)
        ext_ref, outer = _side_face(w, ShellLayerType.Exterior)
        int_ref, inner = _side_face(w, ShellLayerType.Interior)
        if outer is None or inner is None:
            continue
        n_linked += lk
        o = (w.Orientation.X, w.Orientation.Y)
        faces = {"ext": outer, "int": inner}
        wid = eid(w.Id)
        refs[(wid, "ext")] = ext_ref
        refs[(wid, "int")] = int_ref
        cs = wt.GetCompoundStructure()
        c_ext, c_int, total, cuts = _layer_cuts(cs) if cs else (0.0, outer - inner, outer - inner, [])
        for name, off in (("core_ext", c_ext), ("core_int", c_int)):
            ref = None
            if off <= CORE_TOL:
                ref, off = ext_ref, 0.0
            elif off >= total - CORE_TOL:
                ref, off = int_ref, outer - inner
            else:
                key = (eid(wt.Id), name, w.k if lk else None)
                if key not in checked:
                    # the face index worked out from the layers first; Revit numbers only the boundaries its
                    # geometry keeps (a rainscreen's merged layers have none), so then the others, each checked
                    order = [2 + i for i, b in enumerate(cuts) if abs(b - off) < CORE_TOL]
                    order += [j for j in range(2, 3 + len(cuts)) if j not in order]
                    checked[key] = False
                    for j in order:
                        if _check_core_ref(doc, view, w, ext_ref, _core_ref(doc, w, j), off, o, z):
                            checked[key] = j
                            break
                if checked[key] is not False:
                    ref = _core_ref(doc, w, checked[key])
                if ref is None:
                    if key not in noted:
                        noted.add(key)
                        notes.append(u"{0}: core face not found, finish face used".format(_type_name(wt)))
                    checked[key] = False
                    ref, off = (ext_ref, 0.0) if name == "core_ext" else (int_ref, outer - inner)
            faces[name] = outer - off
            refs[(wid, name)] = ref
        c = w.curve() if lk else loc.Curve
        p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
        prm = w.get_Parameter(BuiltInParameter.WALL_STRUCTURAL_SIGNIFICANT)
        structural = bool(prm and prm.AsInteger() == 1)
        ends = {}
        for k, (pos, ref) in _end_faces(w, (p0.X, p0.Y), (p1.X, p1.Y)).items():
            ends[k] = pos
            refs[(wid, k)] = ref
        pwalls.append(PL.PWall(wid, (p0.X, p0.Y), (p1.X, p1.Y), o, faces, w.Width,
                               exterior=(wt.Function == WallFunction.Exterior), structural=structural,
                               datum=_yes(w, datum_param), phase=wall_phase(w, view), ends=ends))
    if curved:
        notes.append(u"curved walls skipped: {0}".format(curved))
    if n_linked:
        notes.append(u"walls from linked models: {0}".format(n_linked))
    return pwalls, refs, notes


def exterior_fwalls(pwalls):
    """The exterior walls as planner FWalls (core exterior face, exterior finish face)."""
    return [PL.FWall(w.id, w.p0, w.p1, w.o, w.faces["core_ext"], w.faces["ext"], w.width)
            for w in pwalls if w.exterior]


def read_rooms(doc, view, clear_param=None, is_clear=None):
    """Placed rooms on the view's level -> planner RoomInfos, with their wall boundary segments (finish
    faces). is_clear(name, flagged) decides which get CLEAR dimensions."""
    from Autodesk.Revit.DB import SpatialElementBoundaryLocation, SpatialElementBoundaryOptions
    from Autodesk.Revit.DB.Architecture import Room
    lvl = view.GenLevel
    if lvl is None:
        return []
    opts = SpatialElementBoundaryOptions()
    opts.SpatialElementBoundaryLocation = SpatialElementBoundaryLocation.Finish
    out = []
    phase = view_phase_id(view)
    for rm, lk in _rooms_here_or_linked(doc, view, lvl):
        if not isinstance(rm, Room) or rm.Area <= 0 or rm.Location is None:
            continue
        if lk is None and (rm.LevelId != lvl.Id or not room_in_phase(rm, phase)):
            continue                            # another level's or phase's room: the view does not show it
        name = rm.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u""
        flagged = _yes(rm, clear_param)
        clear = is_clear(name, flagged) if is_clear else flagged
        segs = []
        for loop in rm.GetBoundarySegments(opts) or []:
            for sg in loop:
                crv = sg.GetCurve()
                if not isinstance(crv, Line):
                    continue
                p0, p1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
                sid = eid(sg.ElementId)
                if lk is not None:              # the link's wall, as the host knows it (LinkedElem ids)
                    p0, p1 = lk.point(p0), lk.point(p1)
                    sid = (lk.k + 1) * LINK_BASE + sid
                segs.append((sid, (p0.X, p0.Y), (p1.X, p1.Y)))
        p = rm.Location.Point
        if lk is not None:
            p = lk.point(p)
        out.append(PL.RoomInfo(eid(rm.Id) if lk is None else lk.Id.Value, (p.X, p.Y), segs, name, clear))
    return out


def _rooms_here_or_linked(doc, view, lvl, tol=0.01):
    """[(room, None)] of the host; when the host has none on this level, [(room, LinkedElem)] of the rooms in the
    links the view shows whose level is at this level's height (decided 2026-12-11: read rooms from the
    architectural link when the host has none)."""
    from Autodesk.Revit.DB import Level
    host = [rm for rm in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms)
            .WhereElementIsNotElementType() if rm.LevelId == lvl.Id]
    if host:
        return [(rm, None) for rm in host]
    out = []
    for li in view_links(doc, view):
        ld = li.GetLinkDocument()
        if ld is None:
            continue
        tf = li.GetTotalTransform()
        here = set(eid(l.Id) for l in FilteredElementCollector(ld).OfClass(Level)
                   if abs(tf.OfPoint(XYZ(0, 0, l.Elevation)).Z - lvl.Elevation) <= tol)
        if not here:
            continue
        for rm in FilteredElementCollector(ld).OfCategory(BuiltInCategory.OST_Rooms).WhereElementIsNotElementType():
            if eid(rm.LevelId) in here:
                out.append((rm, LinkedElem(li, rm)))
    return out


def read_openings(doc, view, wall_ids):
    """Doors and windows hosted in the given walls -> (Openings, {id: instance})."""
    out, by_id = [], {}
    for bic in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows):
        col = list(FilteredElementCollector(doc, view.Id).OfCategory(bic)
                   .WhereElementIsNotElementType().OfClass(FamilyInstance))
        col += linked_in_view(doc, view, FamilyInstance, bic)
        for inst in col:
            host = inst.Host
            if host is None or eid(host.Id) not in wall_ids or not isinstance(inst.Location, LocationPoint):
                continue
            p = inst.point(inst.Location.Point) if is_linked(inst) else inst.Location.Point
            width = 0.0
            for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.WINDOW_WIDTH,
                        BuiltInParameter.FAMILY_WIDTH_PARAM, BuiltInParameter.FAMILY_ROUGH_WIDTH_PARAM):
                prm = inst.Symbol.get_Parameter(bip) or inst.get_Parameter(bip)
                if prm and prm.HasValue and prm.AsDouble() > 0:
                    width = prm.AsDouble()
                    break
            tr = inst.GetTransform()
            op = PL.Opening(eid(inst.Id), eid(host.Id), (p.X, p.Y), width, (tr.BasisX.X, tr.BasisX.Y))
            out.append(op)
            by_id[op.id] = inst
    return out, by_id


def _cw_refs(doc, w, u):
    """A curtain wall's references along its run u: ({"end0" / "end1": (pos, Reference)} - the outer faces of
    its border mullions, half the border mullion width, [(pos, grid line id, Reference)] - its vertical grids).
    Grid lines give a reference only with non-visible geometry included."""
    from Autodesk.Revit.DB import Options, GeometryInstance, Solid
    lk = w if is_linked(w) else None            # a linked curtain wall: its parts read in the link, moved here
    src = real(w).Document if lk else doc
    wrap = lk.ref if lk else (lambda r: r)
    g = real(w).CurtainGrid
    ends, grids, half = {}, [], 0.0
    if g is None:
        return ends, grids, half
    opt = Options()
    opt.ComputeReferences = True
    faces = []          # (pos, mullion centre, Reference) of faces across u
    for mid in g.GetMullionIds():
        m = src.GetElement(mid)
        if m is None:
            continue
        for o in m.get_Geometry(opt) or []:
            if not isinstance(o, GeometryInstance):
                continue
            tr = lk.tf.Multiply(o.Transform) if lk else o.Transform
            for sol in o.GetSymbolGeometry():
                if not isinstance(sol, Solid):
                    continue
                for f in sol.Faces:
                    if not isinstance(f, PlanarFace) or f.Reference is None:
                        continue
                    nn = tr.OfVector(f.FaceNormal)
                    if abs(nn.X * u[0] + nn.Y * u[1]) < 0.999:
                        continue
                    q = tr.OfPoint(f.Origin)
                    faces.append((q.X * u[0] + q.Y * u[1], wrap(f.Reference)))
    c = w.curve() if lk else w.Location.Curve
    t0 = c.GetEndPoint(0).X * u[0] + c.GetEndPoint(0).Y * u[1]
    t1 = c.GetEndPoint(1).X * u[0] + c.GetEndPoint(1).Y * u[1]
    for k, t in (("end0", t0), ("end1", t1)):
        near = [f for f in faces if abs(f[0] - t) <= 0.05]
        if near:
            ends[k] = min(near, key=lambda f: abs(f[0] - t))
            inner = [f for f in faces if 0.01 < abs(f[0] - t) <= 1.0]
            if inner:
                half = max(half, min(abs(f[0] - t) for f in inner) / 2.0)
    opt2 = Options()
    opt2.ComputeReferences = True
    opt2.IncludeNonVisibleObjects = True
    for gid in g.GetVGridLineIds():
        gl = src.GetElement(gid)
        if gl is None:
            continue
        for o in gl.get_Geometry(opt2) or []:
            if isinstance(o, Line) and o.Reference is not None:
                p = lk.point(o.GetEndPoint(0)) if lk else o.GetEndPoint(0)
                i = (lk.k + 1) * LINK_BASE + eid(gid) if lk else eid(gid)
                grids.append((p.X * u[0] + p.Y * u[1], i, wrap(o.Reference)))
                break
    return ends, grids, half


def _solid_points(inst):
    """Vertices (x, y) of an instance's solids, in model coordinates."""
    from Autodesk.Revit.DB import Options, GeometryInstance, Solid
    pts = []

    def walk(geo):
        for o in geo or []:
            if isinstance(o, GeometryInstance):
                walk(o.GetInstanceGeometry())
            elif isinstance(o, Solid) and o.Volume > 1e-6:
                for e in o.Edges:
                    for q in e.Tessellate():
                        pts.append((q.X, q.Y))
    try:
        walk(inst.get_Geometry(Options()))
    except Exception:
        return []
    return pts


def _pts_span(pts, axis):
    vals = [x * axis[0] + y * axis[1] for x, y in pts]
    return min(vals), max(vals)


def read_casework(doc, view):
    """Casework in the view (new in its phase) -> ([planner.CaseItem], {id: instance}): its family axes and its
    extent along each (bounding box)."""
    items, by_id = read_items(doc, view, ("OST_Casework",))
    out = []
    for it in items:
        inst = by_id[it.id]
        pts = _solid_points(inst)       # its solids: the box also takes in symbolic lines (door swings)
        if pts:
            sx = _pts_span(pts, PL.canon(it.bx))
            sy = _pts_span(pts, PL.canon(it.by))
        else:
            sx = _bbox_span(inst, PL.canon(it.bx))
            sy = _bbox_span(inst, PL.canon(it.by))
        if sx is None or sy is None:
            continue
        out.append(PL.CaseItem(it.id, it.bx, it.by, {"x": sx, "y": sy}))
    return out, by_id


def _tile_pattern(doc, floor, bottom=False):
    """The model (tile) pattern on a floor's top layer (bottom: a ceiling's exposed layer, the last), or None."""
    from Autodesk.Revit.DB import FillPatternTarget
    doc = real(floor).Document                  # a linked floor's material and pattern are the link's
    try:
        cs = doc.GetElement(real(floor).GetTypeId()).GetCompoundStructure()
        lay = list(cs.GetLayers())
    except Exception:
        return None
    for layer in ((lay[-1:] + lay[:1]) if bottom else lay[:1]):
        mat = doc.GetElement(layer.MaterialId)
        if mat is None:
            continue
        for pid in (mat.SurfaceForegroundPatternId, getattr(mat, "SurfaceBackgroundPatternId", None)):
            fpe = doc.GetElement(pid) if pid is not None else None
            if fpe is not None and fpe.GetFillPattern().Target == FillPatternTarget.Model and \
                    not fpe.GetFillPattern().IsSolidFill:
                return fpe.GetFillPattern()
    return None


def tile_line_ref(doc, top, k):
    """Pattern line k of a tile floor's top face. top: the face's stable representation, or for a linked floor
    (link instance, its stable representation in the link): parsed there, then made a link reference."""
    if isinstance(top, tuple):
        li, st = top
        return Reference.ParseFromStableRepresentation(li.GetLinkDocument(), st + "/" + str(k)).CreateLinkReference(li)
    return Reference.ParseFromStableRepresentation(doc, top + "/" + str(k))


def read_tile_floors(doc, view, refs, ceilings=False):
    """Floors in the view with a model (tile) pattern -> [planner.TileFloor]. Its pattern lines are referenced as
    the top face's stable representation + "/k"; where line k falls is measured with throw-away dimensions from
    a floor edge (inside a sub-transaction: call it in a transaction). refs gets (floor id, "top") -> the top face's
    stable representation and (floor id, "eN") -> its edge faces' References. ceilings: read ceilings with a
    model pattern instead (reflected ceiling plans), their exposed bottom face under the "top" key."""
    from Autodesk.Revit.DB import Ceiling, Floor, Options, Solid
    out = []
    z = view_z(view)
    cls = Ceiling if ceilings else Floor
    for fl in list(FilteredElementCollector(doc, view.Id).OfClass(cls)) + linked_in_view(doc, view, cls):
        if not is_new(fl, view) or _tile_pattern(doc, fl, ceilings) is None:
            continue
        lk = fl if is_linked(fl) else None      # a linked floor: its faces read in the link, moved here
        P = lk.point if lk else (lambda q: q)
        V = lk.vector if lk else (lambda v: v)
        W = lk.ref if lk else (lambda r: r)
        opt = Options()
        opt.ComputeReferences = True
        if lk is None:
            opt.View = view
        top, sides = None, []
        try:
            geo = real(fl).get_Geometry(opt)
        except Exception:
            continue
        for o in geo or []:
            if not isinstance(o, Solid):
                continue
            for f in o.Faces:
                if not isinstance(f, PlanarFace) or f.Reference is None:
                    continue
                nz = V(f.FaceNormal).Z
                if ceilings and nz < -0.999:
                    if top is None or P(f.Origin).Z < P(top.Origin).Z:
                        top = f                 # a ceiling's exposed face looks down
                elif not ceilings and nz > 0.999 and (top is None or P(f.Origin).Z > P(top.Origin).Z):
                    top = f
                elif abs(nz) < 1e-3:
                    sides.append(f)
        if top is None or not sides:
            continue
        fid = eid(fl.Id)
        if lk:
            stable = (lk.link, top.Reference.ConvertToStableRepresentation(real(fl).Document))
        else:
            stable = top.Reference.ConvertToStableRepresentation(doc)
        refs[(fid, "top")] = stable
        edges, axes = [], []
        for i, f in enumerate(sides):
            fn, fo = V(f.FaceNormal), P(f.Origin)
            u = PL.canon((fn.X, fn.Y))
            n = PL.canon(PL.normal(u))
            pts = []
            for loop in f.EdgeLoops:
                for e in loop:
                    for q in e.Tessellate():
                        pts.append(P(q))
            if not pts:
                continue
            ns = [q.X * n[0] + q.Y * n[1] for q in pts]
            key = "e{0}".format(i)
            fr = W(f.Reference)
            refs[(fid, key)] = fr
            edges.append((u, fo.X * u[0] + fo.Y * u[1], key, min(ns), max(ns), fr))
            if not any(PL.parallel(u, a, 1e-3) for a in axes):
                axes.append(u)
        cx = sum((e[3] + e[4]) / 2.0 for e in edges) / len(edges)
        grids = []
        st = SubTransaction(doc)
        st.Start()
        try:
            for u in axes:
                n = PL.canon(PL.normal(u))
                lo_edges = [e for e in edges if PL.parallel(e[0], u, 1e-3)]
                lo = min(lo_edges, key=lambda e: e[1])
                hi = max(lo_edges, key=lambda e: e[1])
                mid_n = [e for e in edges if PL.parallel(e[0], n, 1e-3)]
                cn = (min(e[1] for e in mid_n) + max(e[1] for e in mid_n)) / 2.0 if mid_n else cx
                c = (u[0] * (lo[1] + hi[1]) / 2.0 + n[0] * cn, u[1] * (lo[1] + hi[1]) / 2.0 + n[1] * cn)
                reach = (hi[1] - lo[1]) / 2.0 + 2.0

                def where(k):
                    try:
                        r = tile_line_ref(doc, stable, k)
                        v = _measure(doc, view, lo[5], r, u, c, z, reach)
                    except Exception:
                        return None
                    if v is None or v <= 1e-6:
                        return None
                    return lo[1] + v
                for g in (0, 1):
                    p0 = where(g)
                    if p0 is None:
                        continue
                    p2 = where(4 + g)
                    if p2 is None or abs(p2 - p0) < 1.0 / 96.0:
                        continue
                    grids.append((u, p0, abs(p2 - p0), 1 if p2 > p0 else -1, g))
                    break
        finally:
            st.RollBack()
        out.append(PL.TileFloor(fid, grids, [e[:5] for e in edges], _type_name_of(fl)))
    return out


def read_curtain_walls(doc, view, refs=None):
    """Straight curtain walls in the view as planner PWalls (curtain = True): they stop other walls' ends; their
    border mullions' outer faces (the total opening) and vertical grids are located. refs: a dict to add their
    References to, keyed (wall id, "end0" / "end1") and (grid line id, "grid")."""
    out = []
    for w in list(FilteredElementCollector(doc, view.Id).OfClass(Wall)) + linked_in_view(doc, view, Wall):
        try:
            if w.WallType.Kind != WallKind.Curtain:
                continue
            c = w.curve() if is_linked(w) else w.Location.Curve
            if not isinstance(c, Line):
                continue
        except Exception:
            continue
        p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
        o = (w.Orientation.X, w.Orientation.Y)
        mid = ((p0.X + p1.X) / 2.0) * o[0] + ((p0.Y + p1.Y) / 2.0) * o[1]
        half = w.Width / 2.0
        faces = {"ext": mid + half, "int": mid - half, "core_ext": mid + half, "core_int": mid - half}
        pw = PL.PWall(eid(w.Id), (p0.X, p0.Y), (p1.X, p1.Y), o, faces, w.Width, phase=wall_phase(w, view))
        pw.curtain = True
        try:
            ends, grids, half = _cw_refs(doc, w, pw.dir)
        except Exception:
            ends, grids, half = {}, [], 0.0
        if "end0" in ends and "end1" in ends:
            pw.cw_ends = dict((k, v[0]) for k, v in ends.items())
            pw.cw_grids = [(p, gid) for p, gid, _r in grids]
            pw.cw_border = half
            if refs is not None:
                for k, v in ends.items():
                    refs[(pw.id, k)] = v[1]
                for _p, gid, r in grids:
                    refs[(gid, "grid")] = r
        out.append(pw)
    return out


def read_wall_openings(doc, view):
    """Every door and window in the view with a wall host -> (Openings, {id: instance}): those with a location
    point by their width, doors and panels set in a curtain wall by their extent along the wall."""
    out, by_id = [], {}
    for bic in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows):
        for inst in (list(FilteredElementCollector(doc, view.Id).OfCategory(bic)
                          .WhereElementIsNotElementType().OfClass(FamilyInstance)) +
                     linked_in_view(doc, view, FamilyInstance, bic)):
            host = inst.Host
            if host is None or not isinstance(real(host), Wall):
                continue
            try:
                curtain = host.WallType.Kind == WallKind.Curtain
                hc = host.curve() if is_linked(host) else host.Location.Curve
                if not isinstance(hc, Line):
                    continue
            except Exception:
                continue
            d = hc.Direction
            dv = (d.X, d.Y)
            if isinstance(inst.Location, LocationPoint) and not curtain:
                p = inst.point(inst.Location.Point) if is_linked(inst) else inst.Location.Point
                width = 0.0
                for bip in (BuiltInParameter.DOOR_WIDTH, BuiltInParameter.WINDOW_WIDTH,
                            BuiltInParameter.FAMILY_WIDTH_PARAM, BuiltInParameter.FAMILY_ROUGH_WIDTH_PARAM):
                    prm = inst.Symbol.get_Parameter(bip) or inst.get_Parameter(bip)
                    if prm and prm.HasValue and prm.AsDouble() > 0:
                        width = prm.AsDouble()
                        break
                tr = inst.GetTransform()
                op = PL.Opening(eid(inst.Id), eid(host.Id), (p.X, p.Y), width, (tr.BasisX.X, tr.BasisX.Y))
            else:
                # a door / panel in a curtain wall: centred on its origin, as wide as its panel (its box takes in
                # the swing and runs into the next panel)
                org = inst.GetTransform().Origin
                width = 0.0
                for bip in (BuiltInParameter.CURTAIN_WALL_PANELS_WIDTH, BuiltInParameter.DOOR_WIDTH,
                            BuiltInParameter.FAMILY_WIDTH_PARAM):
                    prm = inst.get_Parameter(bip) or inst.Symbol.get_Parameter(bip)
                    if prm and prm.HasValue and prm.AsDouble() > 0:
                        width = prm.AsDouble()
                        break
                if width <= 0:
                    continue
                op = PL.Opening(eid(inst.Id), eid(host.Id), (org.X, org.Y), width, dv, curtain=True)
            out.append(op)
            by_id[op.id] = inst
    return out, by_id


def make_grid_room(view, grid_by_id, need, linked_out=None):
    """Move grid ends (in this view only) so they reach past the dimension strings. need from
    planner.grid_room: {grid id: (side, t along the family direction)}. Returns how many moved. A linked grid's
    ends are the link's: never changed from here, its name added to linked_out to report (decided 2026-12-11)."""
    moved = 0
    for gid, (side, t) in need.items():
        g = grid_by_id.get(gid)
        if g is None:
            continue
        if is_linked(g):
            if linked_out is not None:
                linked_out.append(g.Name)
            continue
        try:
            for end in (DatumEnds.End0, DatumEnds.End1):
                if g.GetDatumExtentTypeInView(end, view) != DatumExtentType.ViewSpecific:
                    g.SetDatumExtentType(end, view, DatumExtentType.ViewSpecific)
            crv = list(g.GetCurvesInView(DatumExtentType.ViewSpecific, view))[0]
            p0, p1 = crv.GetEndPoint(0), crv.GetEndPoint(1)
            d = PL.canon((p1.X - p0.X, p1.Y - p0.Y))
            t0 = p0.X * d[0] + p0.Y * d[1]
            t1 = p1.X * d[0] + p1.Y * d[1]
            # move the end on that side (larger t for "max") to t
            move_p1 = (t1 >= t0) == (side == "max")
            p = p1 if move_p1 else p0
            tp = t1 if move_p1 else t0
            q = XYZ(p.X + d[0] * (t - tp), p.Y + d[1] * (t - tp), p.Z)
            new = Line.CreateBound(p0, q) if move_p1 else Line.CreateBound(q, p1)
            g.SetCurveInView(DatumExtentType.ViewSpecific, view, new)
            moved += 1
        except Exception:
            continue
    return moved


# ---------------------------------------------------------------------------
# Title block / annotation crop limit
# ---------------------------------------------------------------------------
def _viewport(doc, view):
    from Autodesk.Revit.DB import Viewport
    for vp in FilteredElementCollector(doc).OfClass(Viewport):
        if vp.ViewId == view.Id:
            return vp
    return None


def _rect_of(points):
    xs = [p.X for p in points]
    ys = [p.Y for p in points]
    return ((min(xs), min(ys)), (max(xs), max(ys)))


def _intersect(a, b):
    if a is None:
        return b
    if b is None:
        return a
    lo = (max(a[0][0], b[0][0]), max(a[0][1], b[0][1]))
    hi = (min(a[1][0], b[1][0]), min(a[1][1], b[1][1]))
    return (lo, hi) if lo[0] < hi[0] and lo[1] < hi[1] else None


def sheet_rect(doc, view, rs):
    """The title block's drawing area (less rs.tb_margins_in), as a plan rect in model feet, when the view
    is on a sheet. None otherwise."""
    vp = _viewport(doc, view)
    if vp is None:
        return None
    sheet = doc.GetElement(vp.SheetId)
    tb = (FilteredElementCollector(doc, sheet.Id).OfCategory(BuiltInCategory.OST_TitleBlocks)
          .WhereElementIsNotElementType().FirstElement())
    if tb is None:
        return None
    bb = tb.get_BoundingBox(sheet)
    l, b, r, t = [m / 12.0 for m in rs.tb_margins_in]
    corners = [XYZ(bb.Min.X + l, bb.Min.Y + b, 0), XYZ(bb.Max.X - r, bb.Min.Y + b, 0),
               XYZ(bb.Min.X + l, bb.Max.Y - t, 0), XYZ(bb.Max.X - r, bb.Max.Y - t, 0)]
    try:
        m2p = list(view.GetModelToProjectionTransforms())[0].GetModelToProjectionTransform()
        to_sheet = vp.GetProjectionToSheetTransform().Multiply(m2p)
        back = to_sheet.Inverse
    except Exception:
        return None
    return _rect_of([back.OfPoint(c) for c in corners])


def crop_rect(view):
    """The annotation crop as a plan rect when the crop and annotation crop are on, else None."""
    try:
        if not view.CropBoxActive:
            return None
        ann = view.get_Parameter(BuiltInParameter.VIEWER_ANNOTATION_CROP_ACTIVE)
        if not (ann and ann.AsInteger() == 1):
            return None
        cb = view.CropBox
        r = _rect_of([cb.Transform.OfPoint(cb.Min), cb.Transform.OfPoint(cb.Max)])
        m = view.GetCropRegionShapeManager()
        return ((r[0][0] - m.LeftAnnotationCropOffset, r[0][1] - m.BottomAnnotationCropOffset),
                (r[1][0] + m.RightAnnotationCropOffset, r[1][1] + m.TopAnnotationCropOffset))
    except Exception:
        return None


def crop_box_rect(view):
    """The model crop as a plan rect when the crop is on, else None (interior strings stay inside it)."""
    try:
        if not view.CropBoxActive:
            return None
        cb = view.CropBox
        return _rect_of([cb.Transform.OfPoint(cb.Min), cb.Transform.OfPoint(cb.Max)])
    except Exception:
        return None


def view_limit(doc, view, rs):
    """Where the strings must stay: title block drawing area and annotation crop, whichever is tighter."""
    return _intersect(sheet_rect(doc, view, rs), crop_rect(view))


# ---------------------------------------------------------------------------
# Annotations that scoot over
# ---------------------------------------------------------------------------
_ANNOTATION_CATS = ("OST_RoomTags", "OST_AreaTags", "OST_MEPSpaceTags", "OST_GenericAnnotation")


def read_annotations(doc, view):
    """Tags, text and room tags in the view as planner Boxes (pinned ones are left alone)."""
    from Autodesk.Revit.DB import IndependentTag, TextNote
    seen, out = set(), []

    def add(e, kind):
        i = eid(e.Id)
        if i in seen or e.Pinned:
            return
        bb = e.get_BoundingBox(view)
        if bb is None:
            return
        seen.add(i)
        out.append(PL.Box(i, (bb.Min.X, bb.Min.Y), (bb.Max.X, bb.Max.Y), kind))

    for cls, kind in ((IndependentTag, u"tag"), (TextNote, u"text")):
        for e in FilteredElementCollector(doc, view.Id).OfClass(cls):
            add(e, kind)
    for name in _ANNOTATION_CATS:
        bic = getattr(BuiltInCategory, name, None)
        if bic is None:
            continue
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            add(e, u"tag")
    return out


def to_id(i):
    """int -> ElementId; Revit 2024+ takes Int64 and IronPython cannot pick the overload from a plain int."""
    import System
    try:
        return ElementId(System.Int64(i))
    except Exception:
        return ElementId(System.Int32(i))


def move_annotations(doc, moves):
    from Autodesk.Revit.DB import ElementTransformUtils
    n = 0
    for i, (dx, dy) in moves.items():
        try:
            ElementTransformUtils.MoveElement(doc, to_id(i), XYZ(dx, dy, 0))
            n += 1
        except Exception:
            continue
    return n


# ---------------------------------------------------------------------------
# Coverage (Dimension Check): plans, elevations and sections
# ---------------------------------------------------------------------------
# Everything is read into the view's own 2D frame: plan X / Y for plans, (right, up) on the view plane for
# elevations and sections, so the checker treats every view the same way. Grids and levels as the view shows them
# are the datum lines (a grid in plan, a grid or level line in elevation).
def section_kind(view):
    """"elevation" / "section" for those views, else None."""
    vt = view.ViewType
    if vt == ViewType.Elevation:
        return "elevation"
    if vt in (ViewType.Section, ViewType.Detail):
        return "section"
    return None


def is_checkable(view):
    return is_plan(view) or (section_kind(view) is not None and not view.IsTemplate)


def view_frame(view):
    """None for plans (world X / Y), else (origin, right, up) of the view plane."""
    if is_plan(view):
        return None
    return (view.Origin, view.RightDirection, view.UpDirection)


def to2d(frame, p):
    if frame is None:
        return (p.X, p.Y)
    o, r, u = frame
    d = p - o
    return (d.DotProduct(r), d.DotProduct(u))


def _n3(frame, d):
    """A 2D direction of the view (plan X / Y, or the frame's right / up) as a model vector."""
    if frame is None:
        return XYZ(d[0], d[1], 0.0)
    return frame[1].Multiply(d[0]).Add(frame[2].Multiply(d[1]))


def _pos(frame, p, d):
    """Position of a model point along a 2D direction of the view."""
    q = to2d(frame, p)
    return q[0] * d[0] + q[1] * d[1]


def _pt3(frame, q, z=0.0):
    """A 2D point of the view as a model point (plans at height z; frames on the view plane)."""
    if frame is None:
        return XYZ(q[0], q[1], z)
    return frame[0].Add(frame[1].Multiply(q[0])).Add(frame[2].Multiply(q[1]))


def box2d(frame, bb):
    """A BoundingBoxXYZ as (x0, y0, x1, y1) in the view's 2D (plan X / Y, or the frame's right / up)."""
    if bb is None:
        return None
    if frame is None:
        return (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y)
    pts = [to2d(frame, XYZ(x, y, z)) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)
           for z in (bb.Min.Z, bb.Max.Z)]
    return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


def at2(frame, p, c):
    """The model point at the view's 2D point c, at the depth of model point p (a plan: p's height)."""
    if frame is None:
        return XYZ(c[0], c[1], p.Z)
    q = to2d(frame, p)
    return p.Add(_n3(frame, (c[0] - q[0], c[1] - q[1])))


def frame_of(e):
    """The frame of the view an annotation is drawn in (None: a plan)."""
    try:
        return view_frame(e.Document.GetElement(e.OwnerViewId))
    except Exception:
        return None


def dir2d(frame, v):
    if frame is None:
        return (v.X, v.Y)
    return (v.DotProduct(frame[1]), v.DotProduct(frame[2]))


def read_datums(doc, view, frame):
    """Grids (and in elevations / sections, levels) as the view shows them -> planner GridLines in the frame."""
    from Autodesk.Revit.DB import Level
    out = []
    classes = (Grid,) if frame is None else (Grid, Level)
    for cls in classes:
        for g in FilteredElementCollector(doc, view.Id).OfClass(cls):
            try:
                curves = list(g.GetCurvesInView(DatumExtentType.ViewSpecific, view))
            except Exception:
                curves = []
            if not curves or not isinstance(curves[0], Line):
                continue
            a, b = to2d(frame, curves[0].GetEndPoint(0)), to2d(frame, curves[0].GetEndPoint(1))
            if abs(a[0] - b[0]) + abs(a[1] - b[1]) < 1e-6:
                continue
            out.append(PL.GridLine(eid(g.Id), a, b, name=g.Name))
    for g in linked_grids(doc, view):
        ln = _linked_datum(g, view, frame)
        if ln is None or any(_same_line(ln[0], ln[1], h.p0, h.p1) for h in out):
            continue
        out.append(PL.GridLine(eid(g.Id), ln[0], ln[1], name=g.Name))
    return out


def _linked_datum(g, view, frame):
    """A linked grid as a line in the view's frame: its plan line in plans; in an elevation or section the vertical
    line where its plane cuts the view's plane (None when it runs along the view)."""
    c = g.curve()
    if not isinstance(c, Line):
        return None
    p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
    if frame is None:
        return (p0.X, p0.Y), (p1.X, p1.Y)
    o, rt = view.Origin, view.RightDirection
    d = (p1.X - p0.X, p1.Y - p0.Y)
    den = rt.X * d[1] - rt.Y * d[0]
    if abs(den) < 1e-6 * (abs(d[0]) + abs(d[1]) or 1.0):
        return None
    t = ((p0.X - o.X) * d[1] - (p0.Y - o.Y) * d[0]) / den      # along the view's right direction
    x, y = o.X + rt.X * t, o.Y + rt.Y * t
    a, b = to2d(frame, XYZ(x, y, o.Z - 100.0)), to2d(frame, XYZ(x, y, o.Z + 100.0))
    return a, b


def _names(inst):
    try:
        sym = inst.Symbol
        return u"{0} {1}".format(sym.Family.Name, sym.LookupParameter("Type Name").AsString() or u"")
    except Exception:
        return u""


def _sym_text(inst, name):
    try:
        return _text(inst.Symbol, name) if name else u""
    except Exception:
        return u""


def _label(inst, fallback):
    mark = inst.get_Parameter(BuiltInParameter.ALL_MODEL_MARK)
    m = mark.AsString() if mark and mark.HasValue else u""
    return u"{0} {1}".format(_names(inst) or fallback, u"(" + m + u")" if m else u"").strip()


class Unsure(object):
    """An element of a shared category nothing assigns to a discipline: id, label, category, family id, guess."""

    def __init__(self, eid_, label, category, family_id, family_name, guess, in_place):
        self.candidate = guess is not None     # its name looks like something this view type asks for
        self.id = eid_
        self.label = label
        self.category = category
        self.family_id = family_id
        self.family_name = family_name
        self.guess = guess
        self.in_place = in_place


def read_required(doc, view, reqs, R, key_param=None, family_key_param=None):
    """The elements in the view each requirement row asks for -> (coverage CItems, [Unsure]). Each element goes to
    the first row it matches. R: the rules module (discipline lookups). Walls: interior basic straight walls;
    openings: doors / windows in exterior walls (plans). In elevations / sections an item is located across (right)
    and up, or only up when its row asks for one direction (mounting heights)."""
    from autodim import coverage as CV
    frame = view_frame(view)
    out, unsure, taken = [], [], set()
    for r in reqs:
        if r.kind == "wall":
            if frame is not None:
                continue
            for w in list(FilteredElementCollector(doc, view.Id).OfClass(Wall)) + linked_in_view(doc, view, Wall):
                i = eid(w.Id)
                if i in taken or w.WallType.Kind != WallKind.Basic or w.WallType.Function == WallFunction.Exterior:
                    continue
                if not is_new(w, view):
                    continue
                c = w.curve() if is_linked(w) else getattr(w.Location, "Curve", None)
                if not isinstance(c, Line):
                    continue
                m = c.Evaluate(0.5, True)
                taken.add(i)
                out.append(CV.CItem(i, r.key, (m.X, m.Y), [(w.Orientation.X, w.Orientation.Y)],
                                    u"{0} wall".format(_type_name(w.WallType)), "face"))
            continue
        for cat in r.categories:
            bic = getattr(BuiltInCategory, cat, None)
            if bic is None:
                continue
            col = (list(FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType()
                        .OfClass(FamilyInstance)) + (linked_in_view(doc, view, FamilyInstance, bic)
                                                     if frame is None else []))
            for inst in col:
                i = eid(inst.Id)
                if i in taken or not is_new(inst, view):
                    continue
                if r.kind == "opening":
                    if frame is not None:
                        continue
                    host = inst.Host
                    if not isinstance(host, Wall) or host.WallType.Function != WallFunction.Exterior:
                        continue
                    hc = host.curve() if is_linked(host) else getattr(host.Location, "Curve", None)
                    if not isinstance(hc, Line) or not isinstance(inst.Location, LocationPoint):
                        continue
                    p = inst.point(inst.Location.Point) if is_linked(inst) else inst.Location.Point
                    taken.add(i)
                    out.append(CV.CItem(i, r.key, (p.X, p.Y), [(hc.Direction.X, hc.Direction.Y)],
                                        _label(inst, r.label), "edge"))
                    continue
                key = _text(inst, key_param) or _sym_text(inst, family_key_param)
                disc, how = R.element_discipline(cat, _text(inst, R.DISCIPLINE_PARAM),
                                                  _sym_text(inst, R.FAMILY_DISCIPLINE_PARAM), key)
                name = _names(inst)
                if disc is None and cat in R.SHARED_CATEGORIES:
                    taken.add(i)
                    if is_linked(inst):
                        continue                # its discipline is set in its own model, not from here
                    fam = inst.Symbol.Family
                    unsure.append(Unsure(i, _label(inst, r.label), cat, fam.Id, fam.Name,
                                         R.guess_discipline(cat, name)[0], fam.IsInPlace))
                    continue
                if not r.matches(cat, key, name, disc, how != "category"):
                    continue
                tr = inst.GetTransform()
                if frame is None:
                    dirs = [(tr.BasisX.X, tr.BasisX.Y), (tr.BasisY.X, tr.BasisY.Y)][:r.dirs]
                else:
                    dirs = [(1.0, 0.0), (0.0, 1.0)] if r.dirs > 1 else [(0.0, 1.0)]
                taken.add(i)
                out.append(CV.CItem(i, r.key, to2d(frame, tr.Origin), dirs, _label(inst, r.label), r.measure,
                                    bbox_edges(inst, frame, dirs) if r.measure == "edge" else None))
    return out, unsure


def dim_records(doc, view, name=None, rect=None, purpose=None, plan_like=False):
    """Every linear dimension in the view as coverage DimRecs (ids it references, its direction in the view's
    frame; for another view, its name, crop, id and purpose, and the dimension's id). plan_like: a detail view
    looking down (a plan detail callout) - directions in plan X / Y, as the plan reads them."""
    from autodim import coverage as CV
    frame = None if plan_like else view_frame(view)
    out = []
    for d in FilteredElementCollector(doc, view.Id).OfClass(Dimension):
        try:
            crv = d.Curve
            refs = d.References
        except Exception:
            continue
        if not isinstance(crv, Line) or refs is None:
            continue
        u = dir2d(frame, crv.Direction)
        if abs(u[0]) + abs(u[1]) < 1e-6:
            continue
        out.append(CV.DimRec([ref_id(r) for r in refs], u, name, rect, eid(view.Id), eid(d.Id), purpose))
    return out


OWNER_PURPOSES = ("construction", "enlarged", "furniture")     # plans whose dimensions count here (lean.deferred)


def enlarged_dim_records(doc, view):
    """Plans: dimensions in the larger-scale plans of this level that are on a sheet and set things out
    (construction, enlarged dimension, furniture / equipment plans - not RCPs, finish, demolition or working
    views), each counting only inside its crop. Elevations / sections: none."""
    from autodim import rules as R
    lvl = view.GenLevel if is_plan(view) else None
    out = []
    if lvl is None:
        return out
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if v.IsTemplate or v.Id == view.Id or v.GenLevel is None or v.GenLevel.Id != lvl.Id:
            continue
        if v.Scale >= view.Scale:
            continue
        sheet = _sheet_label(v)
        if sheet is None:
            continue                            # not printed: it locates nothing
        purpose = R.view_purpose(is_ceiling(v), v.Name)
        if purpose not in OWNER_PURPOSES:
            continue
        rect = crop_box_rect(v)
        if rect is None:
            continue
        out += dim_records(doc, v, u"{0} ({1})".format(v.Name, sheet), rect, purpose)
    out += detail_dim_records(doc, view, lvl)
    return out


def _next_level_z(doc, lvl):
    from Autodesk.Revit.DB import Level
    ups = [l.Elevation for l in FilteredElementCollector(doc).OfClass(Level) if l.Elevation > lvl.Elevation + 1e-6]
    return min(ups) if ups else lvl.Elevation + 1000.0


def detail_dim_records(doc, view, lvl):
    """Plans: dimensions in detail views of this level (plan detail callouts looking down, cut between this level
    and the next) that are on a sheet, at a larger scale, each counting only inside its crop (decided 2026-12-11:
    enlarged plans and detail views count; schedules and drafting views do not - they reference no model)."""
    from Autodesk.Revit.DB import ViewSection
    out = []
    top = _next_level_z(doc, lvl)
    for v in FilteredElementCollector(doc).OfClass(ViewSection):
        try:
            if v.IsTemplate or v.ViewType != ViewType.Detail or v.Scale >= view.Scale:
                continue
            if abs(v.ViewDirection.Z) < 0.999:
                continue                        # a section detail: it shows heights, not plan locations
            if not (lvl.Elevation - 1e-6 <= v.Origin.Z < top):
                continue
        except Exception:
            continue
        sheet = _sheet_label(v)
        rect = crop_box_rect(v)
        if sheet is None or rect is None:
            continue
        out += dim_records(doc, v, u"{0} ({1})".format(v.Name, sheet), rect, "enlarged", plan_like=True)
    return out


# ---------------------------------------------------------------------------
# Equipment edges
# ---------------------------------------------------------------------------
# An item's edge references, per family axis: the family's own Left / Right (X) and Front / Back (Y) reference
# planes when it has both of a pair, else the outermost vertical faces of its geometry. Each is measured from a
# grid with a throw-away dimension (rolled back), which both proves Revit accepts the reference and gives its
# position. Items whose references do not check out are reported and left alone.
_EDGE_NAMED = (("x", "L", "Left"), ("x", "R", "Right"), ("y", "F", "Front"), ("y", "B", "Back"))


def _named_refs(inst):
    out = {"x": [], "y": []}
    for ax, key, name in _EDGE_NAMED:
        try:
            refs = list(inst.GetReferences(getattr(FamilyInstanceReferenceType, name)))
        except Exception:
            refs = []
        if refs:
            out[ax].append((key, refs[0]))
    return out


def _face_refs(doc, inst, axis, ax=u"f"):
    """[(key, Reference, position along axis)] for the lowest and highest vertical planar faces along axis.
    Keys are per axis ("x0", "x1" / "y0", "y1") so the two axes never share one."""
    from Autodesk.Revit.DB import GeometryInstance, Options, Solid, ViewDetailLevel
    opts = Options()
    opts.ComputeReferences = True
    opts.DetailLevel = ViewDetailLevel.Fine
    a = XYZ(axis[0], axis[1], 0).Normalize()
    found = []

    def faces(solid, tr, through_symbol):
        for f in solid.Faces:
            if not isinstance(f, PlanarFace) or f.Reference is None:
                continue
            nrm = tr.OfVector(f.FaceNormal) if tr else f.FaceNormal
            if abs(abs(nrm.DotProduct(a)) - 1.0) > 1e-3:
                continue
            pos = (tr.OfPoint(f.Origin) if tr else f.Origin).DotProduct(a)
            ref = f.Reference
            if through_symbol:
                try:
                    ref = Reference.ParseFromStableRepresentation(doc, u"{0}:0:INSTANCE:{1}".format(
                        inst.UniqueId, f.Reference.ConvertToStableRepresentation(doc)))
                except Exception:
                    continue
            found.append((pos, ref))

    if isinstance(inst, LinkedElem):
        # a linked family: its instance geometry's faces, as link references (the symbol-face form below is the
        # host's own)
        lk = inst

        def lfaces(geo):
            for g in geo or []:
                if isinstance(g, GeometryInstance):
                    lfaces(g.GetInstanceGeometry())
                elif isinstance(g, Solid) and g.Faces.Size:
                    for f in g.Faces:
                        if not isinstance(f, PlanarFace) or f.Reference is None:
                            continue
                        if abs(abs(lk.vector(f.FaceNormal).DotProduct(a)) - 1.0) > 1e-3:
                            continue
                        found.append((lk.point(f.Origin).DotProduct(a), lk.ref(f.Reference)))
        lfaces(lk.elem.get_Geometry(opts))
        geom = None
    else:
        geom = inst.get_Geometry(opts)
    for g in geom or []:
        if isinstance(g, Solid) and g.Faces.Size:
            faces(g, None, False)
        elif isinstance(g, GeometryInstance):
            tr = g.Transform
            for s in g.GetSymbolGeometry():
                if isinstance(s, Solid) and s.Faces.Size:
                    faces(s, tr, True)
    if len(found) < 2:
        return []
    found.sort(key=lambda r: r[0])
    return [(ax + "0", found[0][1], found[0][0]), (ax + "1", found[-1][1], found[-1][0])]


def _bbox_span(inst, axis):
    bb = inst.get_BoundingBox(None)
    if bb is None:
        return None
    vals = [x * axis[0] + y * axis[1] for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)]
    return min(vals), max(vals)


def _anchor(fams, axis, grid_by_id):
    """A grid across the axis to measure from: (Reference, its position along axis), or None."""
    for f in fams:
        if PL.parallel(f.n, axis, 1e-3) and f.rows:
            g = f.rows[0][1]
            e = grid_by_id[g.id]
            return grid_reference(e.link.Document if is_linked(e) else e.Document, e), PL.dot(g.p0, axis)
    return None


def _measure(doc, view, anchor_ref, ref, axis, c, z, reach):
    """Value of a throw-away dimension from the anchor to ref along axis (inside a sub-transaction)."""
    arr = ReferenceArray()
    arr.Append(anchor_ref)
    arr.Append(ref)
    a = XYZ(c[0] - axis[0] * reach, c[1] - axis[1] * reach, z)
    b = XYZ(c[0] + axis[0] * reach, c[1] + axis[1] * reach, z)
    d = doc.Create.NewDimension(view, Line.CreateBound(a, b), arr)
    return d.Value if d is not None else None


def read_edge_items(doc, view, insts, fams, grid_by_id, z):
    """Family instances -> ({id: planner.EItem}, {(id, key): Reference}, notes). Must run in a transaction."""
    items, refs, notes = {}, {}, []
    for inst in insts:
        tr = inst.GetTransform()
        c = (tr.Origin.X, tr.Origin.Y)
        axes = {"x": PL.unit((tr.BasisX.X, tr.BasisX.Y)), "y": PL.unit((tr.BasisY.X, tr.BasisY.Y))}
        named = _named_refs(inst)
        edges = {}
        for ax, axis in axes.items():
            anc = _anchor(fams, axis, grid_by_id)
            span = _bbox_span(inst, axis)
            if anc is None or span is None:
                continue
            anchor_ref, anchor_pos = anc
            reach = abs(PL.dot(c, axis) - anchor_pos) + (span[1] - span[0]) + 10.0
            keys = dict(named[ax]) if len(named[ax]) == 2 else {}
            faces = [] if keys else _face_refs(doc, inst, axis, ax)
            got = []
            st = SubTransaction(doc)
            st.Start()
            try:
                for key, ref in keys.items():
                    try:
                        v = _measure(doc, view, anchor_ref, ref, axis, c, z, reach)
                    except Exception:
                        v = None
                    if v is None:
                        continue
                    pos = min((anchor_pos + v, anchor_pos - v),
                              key=lambda p: min(abs(p - span[0]), abs(p - span[1])))
                    got.append((pos, key, ref))
                for key, ref, pos in faces:
                    try:
                        v = _measure(doc, view, anchor_ref, ref, axis, c, z, reach)
                    except Exception:
                        v = None
                    if v is not None and abs(v - abs(pos - anchor_pos)) < 1.0 / 96.0:
                        got.append((pos, key, ref))
            finally:
                st.RollBack()
            if len(got) == 2 and abs(got[0][0] - got[1][0]) > 1e-3:
                edges[ax] = [(p, k) for p, k, _ in got]
                for _, k, r in got:
                    refs[(eid(inst.Id), k)] = r
        if not edges:
            notes.append(u"{0} ({1}): no edge references Revit accepts".format(_names(inst) or u"item", eid(inst.Id)))
            continue
        items[eid(inst.Id)] = PL.EItem(eid(inst.Id), c, axes["x"], axes["y"], edges,
                                       inst.Category.Name if inst.Category else u"")
    return items, refs, notes


def rule_items(doc, view, rule, discipline, R, key_param=None, family_key_param=None):
    """read_items for an element rule: its categories, minus elements marked for another discipline and those the
    rule does not take (Rule.takes: ODI Item Key or family / type name). -> (items, {id: instance})."""
    items, by_id = read_items(doc, view, rule.categories)
    keep = set()
    for i, e in by_id.items():
        if not belongs(e, discipline, R):
            continue
        key = (_text(e, key_param) or _sym_text(e, family_key_param)) if key_param else u""
        if rule.takes(key, _names(e)):
            keep.add(i)
    return [it for it in items if it.id in keep], dict((i, e) for i, e in by_id.items() if i in keep)


def _main_size(e):
    """A pipe's nominal diameter, a duct's diameter or larger side (feet); 0 when it has none."""
    for bip in (BuiltInParameter.RBS_PIPE_DIAMETER_PARAM, BuiltInParameter.RBS_CURVE_DIAMETER_PARAM):
        prm = e.get_Parameter(bip)
        if prm is not None and prm.HasValue and prm.AsDouble() > 0:
            return prm.AsDouble()
    best = 0.0
    for bip in (BuiltInParameter.RBS_CURVE_WIDTH_PARAM, BuiltInParameter.RBS_CURVE_HEIGHT_PARAM):
        prm = e.get_Parameter(bip)
        if prm is not None and prm.HasValue:
            best = max(best, prm.AsDouble())
    return best


def centreline_reference(e, view):
    """The reference of a pipe's or duct's centreline (the line Revit dimensions to), or None. Revit gives the
    line only in the view's own geometry of a host element (a detail level alone gives the solid); a linked main
    has none to give."""
    from Autodesk.Revit.DB import Options
    if is_linked(e):
        return None
    opt = Options()
    opt.ComputeReferences = True
    opt.IncludeNonVisibleObjects = True
    opt.View = view
    geo = e.get_Geometry(opt)
    for g in (geo or ()):
        if isinstance(g, Line) and g.Reference is not None:
            return g.Reference
    return None


def read_mains(doc, view, rule, discipline=None, R=None):
    """Straight, level pieces of pipe / duct (rule.categories) of rule.min_size_in and up, new in the view's
    phase. -> ([PL.Main], {(id, "cl"): Reference}, {id: element}, number left out for want of a centreline
    reference (linked mains)). create() reads the centreline again when it makes the string."""
    out, refs, by_id, no_ref = [], {}, {}, 0
    min_ft = (rule.min_size_in or 0.0) / 12.0
    for name in rule.categories:
        bic = getattr(BuiltInCategory, name, None)
        if bic is None:
            continue
        col = list(FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType())
        col += linked_in_view(doc, view, None, bic)
        for e in col:
            if not is_new(e, view):
                continue
            if discipline and R is not None and not belongs(e, discipline, R):
                continue
            c = e.curve() if is_linked(e) else getattr(e.Location, "Curve", None)
            if not isinstance(c, Line):
                continue                                    # bends and flex: not a main's straight run
            p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
            if abs(p1.Z - p0.Z) > 0.05 * max(c.Length, 1e-6):
                continue                                    # risers and steep drops: not set out in plan
            size = _main_size(real(e))
            if size + 1e-6 < min_ft:
                continue
            ref = centreline_reference(e, view)
            if ref is None:
                no_ref += 1
                continue
            i = eid(e.Id)
            out.append(PL.Main(i, (p0.X, p0.Y), (p1.X, p1.Y), size, _names(e) if hasattr(e, "Symbol") else u""))
            refs[(i, "cl")] = ref
            by_id[i] = e
    return out, refs, by_id, no_ref


def vertical_faces(e, view, refs, key_prefix="f"):
    """An element's vertical planar faces in plan: [(plan normal, position along it, face key, (lo, hi) its extent
    along the face, z range)], each face's Reference put in refs under (id, face key). Linked: link references,
    host coordinates."""
    from Autodesk.Revit.DB import GeometryInstance, Options, PlanarFace, Solid
    lk = e if is_linked(e) else None
    opt = Options()
    opt.ComputeReferences = True
    if lk is None:
        opt.View = view
    faces = []
    i = eid(e.Id)

    def walk(geo, sym=False, tr=None):
        for o in geo or ():
            if isinstance(o, GeometryInstance):
                if sym:         # the symbol's own faces, moved into place: references Revit keeps
                    walk(o.GetSymbolGeometry(), True, o.Transform if tr is None else tr.Multiply(o.Transform))
                else:
                    walk(o.GetInstanceGeometry())
            elif isinstance(o, Solid):
                for f in o.Faces:
                    if not isinstance(f, PlanarFace) or f.Reference is None:
                        continue
                    fn = f.FaceNormal if tr is None else tr.OfVector(f.FaceNormal)
                    fn = lk.vector(fn) if lk else fn
                    if abs(fn.Z) > 1e-3:
                        continue                    # sloped and flat faces
                    org = f.Origin if tr is None else tr.OfPoint(f.Origin)
                    org = lk.point(org) if lk else org
                    along = (-fn.Y, fn.X)
                    pts = []
                    for loop in f.EdgeLoops:
                        for ed in loop:
                            for q in ed.Tessellate():
                                q = q if tr is None else tr.OfPoint(q)
                                pts.append(lk.point(q) if lk else q)
                    ts = [q.X * along[0] + q.Y * along[1] for q in pts] or [0.0]
                    zs = [q.Z for q in pts] or [org.Z]
                    key = "{0}{1}".format(key_prefix, len(faces))
                    faces.append(((fn.X, fn.Y), org.X * fn.X + org.Y * fn.Y, key, (min(ts), max(ts)),
                                  (min(zs), max(zs))))
                    refs[(i, key)] = lk.ref(f.Reference) if lk else f.Reference
    walk(real(e).get_Geometry(opt) if lk else e.get_Geometry(opt))
    if not faces and lk is None:
        # some elements (stair runs) give a plan view no geometry: read them without the view
        opt = Options()
        opt.ComputeReferences = True
        walk(e.get_Geometry(opt), True)
    return faces


def read_roofs(doc, view, cricket_words=()):
    """Roofs the view shows (host and linked), with their vertical planar edge faces: ([PL.RoofOutline],
    {(id, face key): Reference}). A roof whose type or name has one of cricket_words is a cricket."""
    from Autodesk.Revit.DB import RoofBase
    out, refs = [], {}
    col = list(FilteredElementCollector(doc, view.Id).OfClass(RoofBase)) + linked_in_view(doc, view, RoofBase)
    for e in col:
        if wall_phase(e, view) == "demolished":
            continue
        faces = [f[:3] for f in vertical_faces(e, view, refs)]
        if not faces:
            continue
        names = u" ".join(x for x in (getattr(e, "Name", u"") or u"", _type_name_of(e)) if x).upper()
        out.append(PL.RoofOutline(eid(e.Id), faces, names, any(w in names for w in cricket_words)))
    return out, refs


def read_stair_runs(doc, view, refs):
    """Straight stair runs of the stairs the view shows (host and linked), new in its phase: [PL.StairRun]; their
    faces' references go in refs. A curved or winder run is left out."""
    from Autodesk.Revit.DB.Architecture import Stairs
    out = []
    col = list(FilteredElementCollector(doc, view.Id).OfClass(Stairs)) + linked_in_view(doc, view, Stairs)
    for st in col:
        if not is_new(st, view):
            continue
        sdoc = real(st).Document
        for rid in real(st).GetStairsRuns():
            run = sdoc.GetElement(rid)
            run_e = LinkedElem(st.link, run, st.k) if is_linked(st) else run
            try:
                path = list(run.GetStairsPath())
            except Exception:
                continue
            if len(path) != 1 or not isinstance(path[0], Line):
                continue                                # winders, spirals: not set out this way
            dv = path[0].Direction
            if is_linked(st):
                dv = st.vector(dv)
            faces = [f[:3] for f in vertical_faces(run_e, view, refs)]
            if faces:
                out.append(PL.StairRun(eid(run_e.Id), (dv.X, dv.Y), faces))
    return out


def read_shafts(doc, view):
    """Shafts: shaft openings the view shows and rooms named shaft -> [(id, [(x, y) outline points])]."""
    from Autodesk.Revit.DB import Opening
    out = []
    try:
        ops = FilteredElementCollector(doc, view.Id).OfCategory(BuiltInCategory.OST_ShaftOpening) \
            .WhereElementIsNotElementType()
    except Exception:
        ops = []
    for o in ops:
        if not isinstance(o, Opening):
            continue
        pts = []
        try:
            for c in o.BoundaryCurves:
                pts += [c.GetEndPoint(0), c.GetEndPoint(1)]
        except Exception:
            pass
        if not pts and o.IsRectBoundary:
            pts = list(o.BoundaryRect)
        if pts:
            out.append((eid(o.Id), [(q.X, q.Y) for q in pts]))
    for rm in FilteredElementCollector(doc, view.Id).OfCategory(BuiltInCategory.OST_Rooms):
        name = (rm.get_Parameter(BuiltInParameter.ROOM_NAME).AsString() or u"") if rm.get_Parameter(
            BuiltInParameter.ROOM_NAME) else u""
        if u"SHAFT" not in name.upper() or getattr(rm, "Area", 0) <= 0:
            continue
        bb = rm.get_BoundingBox(None)
        if bb is not None:
            out.append((eid(rm.Id), [(bb.Min.X, bb.Min.Y), (bb.Max.X, bb.Max.Y), (bb.Min.X, bb.Max.Y),
                                     (bb.Max.X, bb.Min.Y)]))
    return out


_MOMENT_BIPS = ("STRUCT_CONNECTION_BEAM_START", "STRUCT_CONNECTION_BEAM_END")
_MOMENT_NAMES = (("Start Connection", "Moment Connection Start"), ("End Connection", "Moment Connection End"))


def beam_connections(b):
    """(start, end) moment connection of a beam as text ("" for none): Moment Frame / Cantilever Moment."""
    out = []
    for bip_name, names in zip(_MOMENT_BIPS, _MOMENT_NAMES):
        prm = None
        bip = getattr(BuiltInParameter, bip_name, None)
        if bip is not None:
            prm = b.get_Parameter(bip)
        for nm in names:
            if prm is None:
                prm = b.LookupParameter(nm)
        txt = u""
        if prm is not None and prm.HasValue:
            txt = prm.AsValueString() or u""
            if txt.strip().upper() in (u"NONE", u"0"):
                txt = u""
        out.append(txt)
    return tuple(out)


def read_beams(doc, view, support_ft=1.0):
    """Straight, level structural framing the view shows (host only: a linked beam's centre plane is the link's
    own), new in its phase: ([PL.Main] with .system (its beam system id or None), .free (cantilevered end points:
    no column, wall or other beam within support_ft) and .moment ((start, end) connection text)), {id: element})."""
    from Autodesk.Revit.DB import BeamSystem
    out, by_id = [], {}
    beams = [b for b in FilteredElementCollector(doc, view.Id).OfCategory(BuiltInCategory.OST_StructuralFraming)
             .WhereElementIsNotElementType().OfClass(FamilyInstance) if is_new(b, view)]
    lines = {}
    for b in beams:
        c = getattr(b.Location, "Curve", None)
        if isinstance(c, Line) and abs(c.GetEndPoint(1).Z - c.GetEndPoint(0).Z) <= 0.05 * max(c.Length, 1e-6):
            lines[eid(b.Id)] = c
    cols = []
    for bic in (BuiltInCategory.OST_StructuralColumns, BuiltInCategory.OST_Columns):
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            bb = e.get_BoundingBox(None)
            if bb is not None:
                cols.append(bb)
    walls = [getattr(w.Location, "Curve", None) for w in FilteredElementCollector(doc, view.Id).OfClass(Wall)]

    def supported(p, me):
        for bb in cols:
            if bb.Min.X - support_ft <= p.X <= bb.Max.X + support_ft and \
                    bb.Min.Y - support_ft <= p.Y <= bb.Max.Y + support_ft:
                return True
        flat = XYZ(p.X, p.Y, 0)
        for i, c in lines.items():
            if i != me and _dist2d(c, flat) <= support_ft:
                return True
        for c in walls:
            if c is not None and _dist2d(c, flat) <= support_ft:
                return True
        return False
    for b in beams:
        i = eid(b.Id)
        c = lines.get(i)
        if c is None:
            continue
        p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
        m = PL.Main(i, (p0.X, p0.Y), (p1.X, p1.Y), 0.0, _names(b))
        try:
            bs = BeamSystem.BeamBelongsTo(b)
            m.system = eid(bs.Id) if bs is not None else None
        except Exception:
            m.system = None
        m.free = [(p.X, p.Y) for p in (p0, p1) if not supported(p, i)]
        m.moment = beam_connections(b)
        out.append(m)
        by_id[i] = b
    return out, by_id


def _dist2d(c, p):
    """Plan distance from p (z = 0) to curve c."""
    try:
        q0, q1 = c.GetEndPoint(0), c.GetEndPoint(1)
        flat = Line.CreateBound(XYZ(q0.X, q0.Y, 0), XYZ(q1.X, q1.Y, 0))
        return flat.Distance(p)
    except Exception:
        return float("inf")


def read_slabs(doc, view, refs):
    """Floors the view shows (host and linked), new in its phase, with their vertical faces (references into refs)
    and holes: the sketch's inner loops, and the openings cut in them. -> [PL.SlabOutline]."""
    from Autodesk.Revit.DB import Floor, Opening
    out = []
    col = list(FilteredElementCollector(doc, view.Id).OfClass(Floor)) + linked_in_view(doc, view, Floor)
    ops = list(FilteredElementCollector(doc).OfClass(Opening))
    for fl in col:
        if not is_new(fl, view):
            continue
        faces = [f[:3] for f in vertical_faces(fl, view, refs)]
        if not faces:
            continue
        holes = []
        rf = real(fl)
        lk = fl if is_linked(fl) else None
        try:
            sk = rf.Document.GetElement(rf.SketchId)
            loops = []
            for ca in sk.Profile:
                pts = []
                for c in ca:
                    for q in (c.GetEndPoint(0), c.GetEndPoint(1)):
                        q = lk.point(q) if lk else q
                        pts.append((q.X, q.Y))
                xs, ys = [q[0] for q in pts], [q[1] for q in pts]
                loops.append(((max(xs) - min(xs)) * (max(ys) - min(ys)), pts))
            loops.sort(key=lambda l: -l[0])
            holes += [pts for _a, pts in loops[1:]]
        except Exception:
            pass
        if lk is None:
            for o in ops:
                try:
                    if o.Host is None or o.Host.Id != fl.Id:
                        continue
                    holes.append([(c.GetEndPoint(k).X, c.GetEndPoint(k).Y) for c in o.BoundaryCurves for k in (0, 1)])
                except Exception:
                    continue
        out.append(PL.SlabOutline(eid(fl.Id), faces, holes, _names(fl) if hasattr(fl, "Symbol") else u"Slab"))
    return out


def _type_name_of(e):
    try:
        t = real(e).Document.GetElement(real(e).GetTypeId())
        return t.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM).AsString() or u""
    except Exception:
        return u""


def belongs(inst, discipline, R):
    """False when the element is marked (ODI Discipline / ODI Family Discipline) for another discipline."""
    marked = R.parse_discipline(_text(inst, R.DISCIPLINE_PARAM)) or         R.parse_discipline(_sym_text(inst, R.FAMILY_DISCIPLINE_PARAM))
    return marked is None or marked == discipline


def bbox_edges(inst, frame, dirs):
    """[(lo, hi)] of the item's bounding box along each 2D direction of the view frame (for coverage)."""
    bb = inst.get_BoundingBox(None)
    if bb is None:
        return None
    pts = [to2d(frame, XYZ(x, y, zz)) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)
           for zz in (bb.Min.Z, bb.Max.Z)]
    out = []
    for d in dirs:
        u = PL.unit(d)
        vals = [PL.dot(p, u) for p in pts]
        out.append((min(vals), max(vals)))
    return out


SHELF_WORDS = (u"SHELF", u"SHELVING")
PARAPET_WORDS = (u"PARAPET",)


def read_elev_heights(doc, view, kinds, frame=None):
    """Elevations / sections: what rules.ELEV_HEIGHT_KINDS dimensions from the level below, in the view's frame.
    kinds: the whats to read. Returns (rows [{id, what, y, x, side, type}], shelves [{id, y0, y1}], {id: element},
    wall faces [(x, ref, facing)] of walls the section cuts (sections only))."""
    from Autodesk.Revit.DB import Ceiling, RoofBase
    frame = frame or view_frame(view)
    rows, shelves, elems, jogs = [], [], {}, []

    def box(e):
        bb = e.get_BoundingBox(None)
        if bb is None:
            return None
        pts = [to2d(frame, XYZ(x, y, zz)) for x in (bb.Min.X, bb.Max.X) for y in (bb.Min.Y, bb.Max.Y)
               for zz in (bb.Min.Z, bb.Max.Z)]
        xs, ys = [q[0] for q in pts], [q[1] for q in pts]
        return (min(xs), min(ys), max(xs), max(ys))

    def add(e, what, side, b=None):
        b = b or box(e)
        if b is None or not is_new(e, view):
            return None
        i = eid(e.Id)
        elems[i] = e
        rows.append({"id": i, "what": what, "y": b[3] if side == "T" else b[1], "x": b[2], "side": side,
                     "type": eid(e.GetTypeId())})
        return b

    def of_cat(bic):
        return FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType()

    if "ceiling" in kinds:
        for c in FilteredElementCollector(doc, view.Id).OfClass(Ceiling):
            add(c, "ceiling", "B")
    if "roof" in kinds:
        for r in FilteredElementCollector(doc, view.Id).OfClass(RoofBase):
            add(r, "roof", "T")
    walls = list(FilteredElementCollector(doc, view.Id).OfClass(Wall))
    if "parapet" in kinds:
        for w in walls:
            if any(k in (_type_name_of(w) or u"").upper() for k in PARAPET_WORDS):
                add(w, "parapet", "T")
    if "shelf" in kinds:
        for bic in (BuiltInCategory.OST_Casework, BuiltInCategory.OST_Furniture,
                    BuiltInCategory.OST_SpecialityEquipment, BuiltInCategory.OST_GenericModel):
            for e in of_cat(bic):
                if isinstance(e, FamilyInstance) and any(k in _names(e).upper() for k in SHELF_WORDS):
                    b = add(e, "shelf", "T")
                    if b is not None:
                        shelves.append({"id": eid(e.Id), "y0": b[1], "y1": b[3]})
    if "light" in kinds:
        for e in of_cat(BuiltInCategory.OST_LightingFixtures):
            add(e, "light", "B")
    beams = []
    if "beam" in kinds or "bearing" in kinds:
        beams = [b for b in of_cat(BuiltInCategory.OST_StructuralFraming) if isinstance(b, FamilyInstance)]
    if "beam" in kinds:
        for b in beams:
            add(b, "beam", "T")
    if "bearing" in kinds:
        for b in beams:
            bb = box(b)
            if bb is None:
                continue
            for w in walls:
                wb = box(w)
                if wb is not None and abs(wb[3] - bb[1]) <= 1.0 / 24.0 and wb[0] < bb[2] and wb[2] > bb[0]:
                    add(w, "bearing", "T", wb)
    if "equipment" in kinds:
        for e in of_cat(BuiltInCategory.OST_MechanicalEquipment):
            b = add(e, "equipment", "B")
            if b is not None and b[3] - b[1] > 4.0:
                rows.append(dict(rows[-1], y=b[3], side="T"))     # tall equipment: its top as well
    if view.ViewType == ViewType.Section:
        o, vd = view.Origin, view.ViewDirection
        for w in walls:
            c = getattr(w.Location, "Curve", None)
            if not isinstance(c, Line) or abs(c.Direction.DotProduct(frame[1])) > 1e-3:
                continue
            s0 = c.GetEndPoint(0).Subtract(o).DotProduct(vd)
            s1 = c.GetEndPoint(1).Subtract(o).DotProduct(vd)
            if s0 * s1 > 0:
                continue                       # not cut by the section
            x = to2d(frame, c.GetEndPoint(0))[0]
            h = w.Width / 2.0
            i = eid(w.Id)
            elems[i] = w
            jogs.append((x - h, ("face", i, "L", x - h, (1.0, 0.0)), -1))
            jogs.append((x + h, ("face", i, "R", x + h, (1.0, 0.0)), 1))
    return rows, shelves, elems, jogs


def view_phase_id(view):
    """The view's phase id, or None (views with no phase)."""
    try:
        pid = view.get_Parameter(BuiltInParameter.VIEW_PHASE).AsElementId()
        return pid if pid != ElementId.InvalidElementId else None
    except Exception:
        return None


def room_in_phase(rm, phase_id):
    """Is the room one of the view's phase (Revit shows only those)? True when either has no phase."""
    if phase_id is None:
        return True
    try:
        return rm.get_Parameter(BuiltInParameter.ROOM_PHASE).AsElementId() == phase_id
    except Exception:
        return True


def is_new(elem, view):
    """Built in the view's phase - what the plan is to set out. Existing (to remain) elements are shown, not
    dimensioned or required; demolished ones are left out."""
    return wall_phase(elem, view) == "new"


def wall_phase(elem, view):
    """"new", "existing" (to remain) or "demolished" in the view's phase (03_Engine.md section 0.2). A linked
    element is judged in the link's phase of the same name (the default phase mapping)."""
    try:
        pid = view.get_Parameter(BuiltInParameter.VIEW_PHASE).AsElementId()
        if isinstance(elem, LinkedElem):
            name = view.Document.GetElement(pid).Name
            from Autodesk.Revit.DB import Phase
            ph = [p for p in FilteredElementCollector(elem.Document).OfClass(Phase) if p.Name == name]
            if not ph:
                return "new"
            pid = ph[0].Id
        st = real(elem).GetPhaseStatus(pid)
    except Exception:
        return "new"
    if st == ElementOnPhaseStatus.Existing:
        return "existing"
    if st == ElementOnPhaseStatus.Demolished:
        return "demolished"
    return "new"


def _sheet_label(v):
    prm = v.get_Parameter(BuiltInParameter.VIEWPORT_SHEET_NUMBER)
    num = prm.AsString() if prm and prm.HasValue else None
    return num if num and num.strip("- ") else None


def larger_views(doc, view, R):
    """Plans on the same level at a larger scale, cropped and placed on a sheet: [(rect, sheet number, purpose)].
    Whatever lies inside one is dimensioned there, once (03_Engine.md section 0)."""
    out = []
    try:
        lvl = view.GenLevel.Id
    except Exception:
        return out
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if v.IsTemplate or v.Id == view.Id or v.Scale >= view.Scale or v.GenLevel is None or v.GenLevel.Id != lvl:
            continue
        sheet = _sheet_label(v)
        rect = crop_box_rect(v)
        if sheet is None or rect is None:
            continue
        out.append((rect, sheet, R.view_purpose(is_ceiling(v), v.Name)))
    return out


PANEL_WORDS = (u"CUBICLE", u"PARTITION", u"URINALSCREEN", u"URINAL SCREEN", u"PILASTER", u"PRIVACY SCREEN")


def is_panel_family(inst):
    try:
        name = u"{0} {1}".format(inst.Symbol.Family.Name, inst.Name).upper()
    except Exception:
        return False
    return any(w in name for w in PANEL_WORDS)


def panel_rooms(doc, view, panels):
    """Set .room on toilet partition panels: the room (in the view's phase) at the panel's midpoint, a foot
    above the level (partitions do not bound rooms). Returns the number set."""
    try:
        phase = doc.GetElement(view.get_Parameter(BuiltInParameter.VIEW_PHASE).AsElementId())
    except Exception:
        phase = None
    try:
        z = view.GenLevel.Elevation + 1.0
    except Exception:
        z = 1.0
    n = 0
    for p in panels:
        try:
            pt = XYZ((p.p0[0] + p.p1[0]) / 2.0, (p.p0[1] + p.p1[1]) / 2.0, z)
            room = doc.GetRoomAtPoint(pt, phase) if phase is not None else doc.GetRoomAtPoint(pt)
        except Exception:
            room = None
        if room is not None:
            p.room = eid(room.Id)
            n += 1
    return n


def read_panels(doc, view, min_height=3.0, max_thick=0.25, min_len=0.25):
    """Toilet partitions, urinal screens and pilasters (generic models / specialty equipment named so) ->
    ([lean.Panel], {(panel id, face name): Reference}). A panel is a pair of opposite vertical faces at most
    max_thick apart that overlap along their length, at least min_len long (hinges and latches are not) and
    min_height tall. References are the
    instance's own geometry faces (stable "<UniqueId>:0:INSTANCE:<symbol face>")."""
    from Autodesk.Revit.DB import GeometryInstance, Options, Solid, ViewDetailLevel
    from autodim import lean as LN
    opts = Options()
    opts.ComputeReferences = True
    opts.DetailLevel = ViewDetailLevel.Fine
    panels, refs = [], {}
    for bic in (BuiltInCategory.OST_GenericModel, BuiltInCategory.OST_SpecialityEquipment):
        for inst in (list(FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType()
                          .OfClass(FamilyInstance)) + linked_in_view(doc, view, FamilyInstance, bic)):
            if not is_panel_family(inst):
                continue
            lk = inst if is_linked(inst) else None      # a linked panel: faces read in the link, moved here
            sdoc = real(inst).Document
            faces = []
            for g in real(inst).get_Geometry(opts) or []:
                if not isinstance(g, GeometryInstance):
                    continue
                tr = lk.tf.Multiply(g.Transform) if lk else g.Transform
                for s in g.GetSymbolGeometry():
                    if not isinstance(s, Solid) or not s.Faces.Size:
                        continue
                    for f in s.Faces:
                        if not isinstance(f, PlanarFace) or f.Reference is None:
                            continue
                        nrm = tr.OfVector(f.FaceNormal)
                        if abs(nrm.Z) > 1e-3:
                            continue
                        ax = (1.0, 0.0) if abs(nrm.X) > 0.999 else ((0.0, 1.0) if abs(nrm.Y) > 0.999 else None)
                        if ax is None:
                            continue
                        pts = [tr.OfPoint(p) for loop in f.EdgeLoops for e in loop for p in e.Tessellate()]
                        zs = [p.Z for p in pts]
                        if max(zs) - min(zs) < min_height:
                            continue
                        u = (-ax[1], ax[0])
                        us = [p.X * u[0] + p.Y * u[1] for p in pts]
                        pos = pts[0].X * ax[0] + pts[0].Y * ax[1]
                        sign = 1.0 if (nrm.X * ax[0] + nrm.Y * ax[1]) > 0 else -1.0
                        try:
                            ref = Reference.ParseFromStableRepresentation(sdoc, u"{0}:0:INSTANCE:{1}".format(
                                inst.UniqueId, f.Reference.ConvertToStableRepresentation(sdoc)))
                            if lk:
                                ref = lk.ref(ref)
                        except Exception:
                            continue
                        faces.append((ax, pos, sign, min(us), max(us), ref))
            used, k = set(), 0
            label = u"Toilet partition" if u"SCREEN" not in inst.Symbol.Family.Name.upper() else u"Urinal screen"
            for i, a in enumerate(faces):
                if i in used or a[2] > 0:
                    continue          # start from a face looking toward -axis: the panel's low face
                best = None
                for j, b in enumerate(faces):
                    if j in used or b[0] != a[0] or b[2] < 0 or not (0 < b[1] - a[1] <= max_thick):
                        continue
                    ov = min(a[4], b[4]) - max(a[3], b[3])
                    if ov > 0.5 * min(a[4] - a[3], b[4] - b[3]) and (best is None or b[1] < faces[best][1]):
                        best = j
                if best is None:
                    continue
                b = faces[best]
                used.update((i, best))
                ax = a[0]
                u = (-ax[1], ax[0])
                mid = (a[1] + b[1]) / 2.0
                u0, u1 = max(a[3], b[3]), min(a[4], b[4])
                if u1 - u0 < min_len:
                    continue
                p0 = (ax[0] * mid + u[0] * u0, ax[1] * mid + u[1] * u0)
                p1 = (ax[0] * mid + u[0] * u1, ax[1] * mid + u[1] * u1)
                pid = u"{0}:{1}".format(eid(inst.Id), k)
                k += 1
                panels.append(LN.Panel(pid, eid(inst.Id), p0, p1, ax, a[1], b[1], label))
                for nm in ("int", "core_int"):
                    refs[(pid, nm)] = a[5]
                for nm in ("ext", "core_ext"):
                    refs[(pid, nm)] = b[5]
    return panels, refs


def plan_graphics(elem, view, max_pts=24):
    """A door's or window's plan graphics as Revit draws them in `view`, in model XY: [(points, closed)].
    Its symbolic lines and arcs as they are (the swing), and each solid (leaf, frame) as its outline rectangle
    in the element's own frame (along its width and its facing), so a leaf at an angle reads right. [] on
    failure."""
    from Autodesk.Revit.DB import Options, GeometryInstance, Curve, Solid, Line
    try:
        opt = Options()
        opt.View = view
        geo = elem.get_Geometry(opt)
    except Exception:
        return []
    if geo is None:
        return []
    try:
        hu = elem.HandOrientation
        u = (hu.X, hu.Y)
        n = abs(u[0]) + abs(u[1])
        if n < 1e-6:
            raise ValueError
        ln = (u[0] ** 2 + u[1] ** 2) ** 0.5
        u = (u[0] / ln, u[1] / ln)
    except Exception:
        u = (1.0, 0.0)
    f = (-u[1], u[0])
    out = []

    def curve_pts(c):
        if isinstance(c, Line):
            a, b = c.GetEndPoint(0), c.GetEndPoint(1)
            return [(a.X, a.Y), (b.X, b.Y)]
        pts = [(q.X, q.Y) for q in c.Tessellate()]
        if len(pts) > max_pts:
            step = len(pts) / float(max_pts)
            pts = [pts[int(k * step)] for k in range(max_pts)] + [pts[-1]]
        return pts

    def walk(g):
        for o in g:
            if isinstance(o, GeometryInstance):
                walk(o.GetInstanceGeometry())
            elif isinstance(o, Curve):
                try:
                    out.append((curve_pts(o), False))
                except Exception:
                    pass
            elif isinstance(o, Solid):
                try:
                    if o.Faces.Size == 0:
                        continue
                    ks = []
                    for ed in o.Edges:
                        for q in ed.Tessellate():
                            ks.append((q.X * u[0] + q.Y * u[1], q.X * f[0] + q.Y * f[1]))
                    if not ks:
                        continue
                    a0, a1 = min(k[0] for k in ks), max(k[0] for k in ks)
                    b0, b1 = min(k[1] for k in ks), max(k[1] for k in ks)
                    out.append(([(a * u[0] + b * f[0], a * u[1] + b * f[1]) for a, b in
                                 ((a0, b0), (a1, b0), (a1, b1), (a0, b1))], True))
                except Exception:
                    pass
    walk(geo)
    return out


def opening_graphics(doc, view):
    """Every door and window in a plan view: [{"id", "lines": plan_graphics, "box"}]. [] in elevations."""
    if view_frame(view) is not None:
        return []
    out = []
    for bic in (BuiltInCategory.OST_Doors, BuiltInCategory.OST_Windows):
        for e in FilteredElementCollector(doc, view.Id).OfCategory(bic).WhereElementIsNotElementType():
            g = plan_graphics(e, view)
            if not g:
                continue
            bb = e.get_BoundingBox(view)
            out.append({"id": eid(e.Id), "lines": g,
                        "box": (bb.Min.X, bb.Min.Y, bb.Max.X, bb.Max.Y) if bb is not None else None})
    return out


def roof_outlines(doc, view, cricket_words=()):
    """The window's roof layer: roofs the view shows (host), each upward face's outline in plan -> [{id, name,
    loops [[(x, y)]], cricket}]."""
    from Autodesk.Revit.DB import Options, PlanarFace, RoofBase, Solid
    out = []
    opt = Options()
    for e in FilteredElementCollector(doc, view.Id).OfClass(RoofBase):
        if wall_phase(e, view) == "demolished":
            continue
        loops = []
        for o in e.get_Geometry(opt) or []:
            if not isinstance(o, Solid):
                continue
            for f in o.Faces:
                try:
                    up = f.ComputeNormal(f.GetBoundingBox().Min).Z if not isinstance(f, PlanarFace) \
                        else f.FaceNormal.Z
                except Exception:
                    continue
                if up <= 1e-3:
                    continue                    # the underside and the edge faces
                for loop in f.EdgeLoops:
                    pts = []
                    for ed in loop:
                        for q in list(ed.Tessellate())[:-1]:
                            pts.append((q.X, q.Y))
                    if len(pts) >= 3:
                        loops.append(pts)
                    break                       # the face's outer loop only
        nm, tn = getattr(e, "Name", u"") or u"", _type_name_of(e) or u""
        names = nm if (not tn or tn == nm) else (tn if not nm else nm + u" " + tn)
        out.append({"id": eid(e.Id), "name": names or u"Roof", "loops": loops,
                    "cricket": any(w in names.upper() for w in cricket_words)})
    return out


def curved_walls(doc, view):
    """The window's backdrop: walls on an arc the view shows (host) -> [{id, centre, r, a0, a1, width, type}]."""
    import math
    from Autodesk.Revit.DB import Arc, Wall
    out = []
    for w in FilteredElementCollector(doc, view.Id).OfClass(Wall):
        try:
            c = w.Location.Curve
        except Exception:
            continue
        if not isinstance(c, Arc) or wall_phase(w, view) == "demolished":
            continue
        ce = c.Center
        p0, p1 = c.GetEndPoint(0), c.GetEndPoint(1)
        a0 = math.atan2(p0.Y - ce.Y, p0.X - ce.X)
        a1 = math.atan2(p1.Y - ce.Y, p1.X - ce.X)
        if c.Normal.Z < 0:
            a0, a1 = a1, a0                     # the arc runs clockwise: the same band counter-clockwise
        if c.IsBound and abs(c.Length - c.Radius * 2.0 * math.pi) < 1e-6:
            a1 = a0 + 2.0 * math.pi
        out.append({"id": eid(w.Id), "centre": (ce.X, ce.Y), "r": c.Radius, "a0": a0, "a1": a1, "width": w.Width,
                    "type": _type_name(w.WallType)})
    return out
