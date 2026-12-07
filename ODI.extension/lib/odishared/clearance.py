# -*- coding: utf-8 -*-
"""'ODI - Clearance Zone': the one clearance family every ODI tool places, tags and schedules.

A level-based Generic Model (built here from the Generic Model template, cached in _families/ next to this module):
no host, so it can belong to any element, and a real solid, so it has a volume and can be clash-checked.

    origin at the zone's centre on its base; Width along local X, Depth along local Y, Height up
    round zones: ODI Clearance Round = Yes, diameter = Width
    plan views show only a dashed outline; the transparent solid shows in 3D views only
    types only set the colour: Work Aisle, Keep Clear, Information, Accessibility
    instance parameters (shared, see params.py) say what it is: Name, Kind, Owner, Owner Key, Owner Id, Code,
    Status, Item Source, Width, Depth, Height, Round, Area and Volume (formulas), Link
    subcategory 'ODI Clearance' (Object Styles)

A zone remembers its owner (Owner Id) and where it sits from it (Link). Nothing runs in the background:
refresh() moves zones back beside owners that moved, and set_shown() hides or shows them in a view.

Use (outside a transaction first, then inside one):

    from odishared import clearance as CL
    kit = CL.get_kit(doc, notes)                    # family, tag, schedule, identification parameters
    t = Transaction(doc, "Clearances"); t.Start()
    z = CL.Zone(u"Clear floor space", "ada", (x_ft, y_ft), 30.0, 48.0, owner=u"Lavatory", owner_key=u"lav",
                owner_id=lav_id, code=u"ADA 305", source=u"ADA Restroom")
    CL.place_all(doc, kit, level, [z], notes)       # placed, linked to the owner and tagged in the level's plan
    t.Commit()

Revit 2022+ (ForgeTypeId API).
"""

import math
import os

from odishared import follow as FW
from odishared import params as P

FAMILY = u"ODI - Clearance Zone"
TAG_FAMILY = u"ODI - Clearance Tag"
SCHEDULE = u"ODI Clearances"
SUBCATEGORY = u"ODI Clearance"
VERSION = u"2"
VERSION_PARAM = u"ODI Clearance Family Version"
MAKER = u"ODI Generic"
MARK_PREFIX = u"CL-"
ORPHAN = u"Owner deleted"
CACHE = os.path.join(P.HERE, "_families")

# type name: (material name, rgb, transparency)
TYPES = [
    (u"Work Aisle", u"ODI Clearance - Work", (76, 175, 80), 70),
    (u"Keep Clear", u"ODI Clearance - Keep Clear", (229, 57, 53), 65),
    (u"Information", u"ODI Clearance - Information", (120, 144, 156), 80),
    (u"Accessibility", u"ODI Clearance - Accessibility", (30, 136, 229), 70),
]

KINDS = {
    "work": u"Work Aisle", "aisle": u"Work Aisle",
    "keep": u"Keep Clear", "access": u"Keep Clear", "egress": u"Keep Clear",
    "info": u"Information", "swing": u"Information", "information": u"Information",
    "ada": u"Accessibility", "accessibility": u"Accessibility", "turning": u"Accessibility",
}

IN = 1.0 / 12.0
HEADROOM = 80.0         # inches: default zone height (ADA 307.4, IBC 1003.3.1)


def type_for(kind):
    """Family type name for a kind ('work', 'keep', 'info', 'ada', or a type name)."""
    k = (kind or u"").strip()
    for name, _m, _c, _t in TYPES:
        if k.lower() == name.lower():
            return name
    return KINDS.get(k.lower(), u"Information")


class Zone(object):
    """One clearance to place. centre: (x, y) or (x, y, z) in feet, model coordinates; sizes in inches;
    angle: radians from model X to the zone's Width direction; offset: base above the level (inches)."""

    def __init__(self, name, kind, centre, width, depth, height=HEADROOM, angle=0.0, round=False, owner=u"",
                 owner_key=u"", owner_id=None, code=u"", source=u"", status=u"", offset=0.0, label_kind=None):
        self.name, self.kind, self.centre = name, kind, centre
        self.width, self.depth, self.height = float(width), float(depth), float(height)
        self.angle, self.round = float(angle), bool(round)
        self.owner, self.owner_key, self.owner_id = owner, owner_key, owner_id
        self.code, self.source, self.status, self.offset = code, source, status, float(offset)
        self.label_kind = label_kind          # text for 'ODI Clearance Kind' (default: the type name)


# ---------------------------------------------------------------------------
# The family
# ---------------------------------------------------------------------------
def _template(app):
    root = app.FamilyTemplatePath
    found = {}
    if root and os.path.isdir(root):
        for r, _d, files in os.walk(root):
            for n in files:
                low = n.lower()
                if low in ("generic model.rft", "metric generic model.rft") and low not in found:
                    found[low] = os.path.join(r, n)
    return found.get("generic model.rft") or found.get("metric generic model.rft")


def build_family_document(app):
    """The clearance family, unsaved. The caller saves / loads / closes it."""
    from Autodesk.Revit.DB import (Arc, BuiltInCategory, BuiltInParameter, Color, CurveArray, CurveArrArray,
                                   FamilyElementVisibility, FamilyElementVisibilityType,
                                   FilteredElementCollector, GraphicsStyleType, GroupTypeId, Line, LinePattern,
                                   LinePatternElement, LinePatternSegment, LinePatternSegmentType, Material, Options, PlanarFace, ReferenceArray,
                                   ReferencePlane, SketchPlane, Solid, SpecTypeId, Transaction, TransactionStatus,
                                   ViewPlan, ViewType, XYZ, Level)
    from System.Collections.Generic import List
    tpl = _template(app)
    if not tpl:
        raise Exception(u"Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(tpl)
    t = Transaction(fdoc, "Build " + FAMILY)
    try:
        t.Start()
        fm = fdoc.FamilyManager
        cat = fdoc.Settings.Categories.get_Item(BuiltInCategory.OST_GenericModel)
        fdoc.OwnerFamily.FamilyCategory = cat
        view = [v for v in FilteredElementCollector(fdoc).OfClass(ViewPlan)
                if not v.IsTemplate and v.ViewType == ViewType.FloorPlan][0]

        # parameters
        defs_holder = {}

        def add(defs):
            for n in P.CLEARANCE_PARAMS:
                if fm.get_Parameter(n) is None:
                    grp = GroupTypeId.Geometry if P.DEFS[n][0] in ("length", "area", "volume", "yesno") else \
                        GroupTypeId.IdentityData
                    defs_holder[n] = fm.AddParameter(defs[n], grp, True)
        P.with_definitions(app, P.CLEARANCE_PARAMS, add)
        FP = dict((n, fm.get_Parameter(n)) for n in P.CLEARANCE_PARAMS)
        ver = fm.AddParameter(VERSION_PARAM, GroupTypeId.IdentityData, SpecTypeId.String.Text, False)
        matp = fm.AddParameter(u"Zone Material", GroupTypeId.Materials, SpecTypeId.Reference.Material, False)
        show_rect = fm.AddParameter(u"Show Rectangle", GroupTypeId.Visibility, SpecTypeId.Boolean.YesNo, True)
        radius = fm.AddParameter(u"Zone Radius", GroupTypeId.Geometry, SpecTypeId.Length, True)

        mats = {}
        for name, mname, rgb, tr in TYPES:
            m = fdoc.GetElement(Material.Create(fdoc, mname))
            m.Color = Color(rgb[0], rgb[1], rgb[2])
            m.Transparency = tr
            try:
                m.SurfaceForegroundPatternColor = Color(rgb[0], rgb[1], rgb[2])
            except Exception:
                pass
            mats[name] = m
        for name, _mn, _c, _tr in TYPES:
            fm.NewType(name)
            fm.Set(ver, VERSION)
            fm.Set(matp, mats[name].Id)
            mk = fm.get_Parameter(BuiltInParameter.ALL_MODEL_MANUFACTURER)
            if mk is not None:
                fm.Set(mk, MAKER)
            fm.Set(FP[P.CL_WIDTH], 36.0 * IN)
            fm.Set(FP[P.CL_DEPTH], 36.0 * IN)
            fm.Set(FP[P.CL_HEIGHT], HEADROOM * IN)
            fm.Set(FP[P.CL_ROUND], 0)
            fm.Set(FP[P.CL_KIND], name)
        fm.SetFormula(show_rect, u"not({0})".format(P.CL_ROUND))
        fm.SetFormula(radius, u"{0} / 2".format(P.CL_WIDTH))
        fm.SetFormula(FP[P.CL_AREA], u"if({0}, pi() * ({1} / 2) ^ 2, {1} * {2})".format(
            P.CL_ROUND, P.CL_WIDTH, P.CL_DEPTH))
        fm.SetFormula(FP[P.CL_VOLUME], u"{0} * {1}".format(P.CL_AREA, P.CL_HEIGHT))

        # planes and labelled dimensions
        W = D = 3.0

        def plane(name, axis, off):
            if axis == "x":
                a, b = XYZ(off, -6.0, 0.0), XYZ(off, 6.0, 0.0)
            else:
                a, b = XYZ(-6.0, off, 0.0), XYZ(6.0, off, 0.0)
            rp = fdoc.FamilyCreate.NewReferencePlane(a, b, XYZ.BasisZ, view)
            rp.Name = name
            return rp

        def centre_plane(axis):
            for rp in FilteredElementCollector(fdoc).OfClass(ReferencePlane):
                n, p = rp.Normal, rp.BubbleEnd
                if axis == "x" and abs(abs(n.X) - 1.0) < 1e-6 and abs(p.X) < 1e-6:
                    return rp
                if axis == "y" and abs(abs(n.Y) - 1.0) < 1e-6 and abs(p.Y) < 1e-6:
                    return rp
            return None

        def dim(planes, axis, at, label=None, equal=False):
            refs = ReferenceArray()
            for p in planes:
                refs.Append(p.GetReference())
            if axis == "x":
                ln = Line.CreateBound(XYZ(-10.0, at, 0.0), XYZ(10.0, at, 0.0))
            else:
                ln = Line.CreateBound(XYZ(at, -10.0, 0.0), XYZ(at, 10.0, 0.0))
            d = fdoc.FamilyCreate.NewDimension(view, ln, refs)
            if label is not None:
                d.FamilyLabel = label
            if equal:
                d.AreSegmentsEqual = True
            return d
        cx, cy = centre_plane("x"), centre_plane("y")
        left, right = plane(u"Left", "x", -W / 2.0), plane(u"Right", "x", W / 2.0)
        front, back = plane(u"Front", "y", -D / 2.0), plane(u"Back", "y", D / 2.0)
        fdoc.Regenerate()
        dim([left, right], "x", 2.2, label=FP[P.CL_WIDTH])
        dim([left, cx, right], "x", 2.7, equal=True)
        dim([front, back], "y", 2.2, label=FP[P.CL_DEPTH])
        dim([front, cy, back], "y", 2.7, equal=True)
        fdoc.Regenerate()

        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp = SketchPlane.Create(fdoc, level.GetPlaneReference())
        sub = fdoc.Settings.Categories.NewSubcategory(cat, SUBCATEGORY)
        sub.LineColor = Color(90, 90, 90)
        lp = LinePattern("ODI Clearance Dash")
        lp.SetSegments(List[LinePatternSegment]([
            LinePatternSegment(LinePatternSegmentType.Dash, 3.0 / 32.0 * IN),
            LinePatternSegment(LinePatternSegmentType.Space, 1.0 / 16.0 * IN)]))
        sub.SetLinePatternId(LinePatternElement.Create(fdoc, lp).Id, GraphicsStyleType.Projection)
        sub.SetLineWeight(1, GraphicsStyleType.Projection)
        style = sub.GetGraphicsStyle(GraphicsStyleType.Projection)
        only_3d = FamilyElementVisibility(FamilyElementVisibilityType.Model)
        only_3d.IsShownInTopBottom = only_3d.IsShownInFrontBack = only_3d.IsShownInLeftRight = False
        only_3d.IsShownInPlanRCPCut = False

        def finish(solid, shown):
            """Height, colour, visibility and subcategory of a solid; 3D views only."""
            for bip, fp in ((BuiltInParameter.EXTRUSION_END_PARAM, FP[P.CL_HEIGHT]),
                            (BuiltInParameter.MATERIAL_ID_PARAM, matp), (BuiltInParameter.IS_VISIBLE_PARAM, shown)):
                fm.AssociateElementParameterToFamilyParameter(solid.get_Parameter(bip), fp)
            solid.Subcategory = sub
            solid.SetVisibility(only_3d)

        def outline(curve, shown):
            """Dashed line of the plan outline."""
            c = fdoc.FamilyCreate.NewSymbolicCurve(curve, sp)
            c.Subcategory = style
            fm.AssociateElementParameterToFamilyParameter(c.get_Parameter(BuiltInParameter.IS_VISIBLE_PARAM), shown)
            return c

        def radial(ref, at):
            fdoc.FamilyCreate.NewRadialDimension(view, ref, XYZ(W / 2.0 * at, W / 2.0 * at, 0.0)).FamilyLabel = radius

        def solid_faces(elem):
            opt = Options()
            opt.ComputeReferences = True
            opt.View = view
            out = []
            for g in elem.get_Geometry(opt):
                if isinstance(g, Solid) and g.Volume > 1e-9:
                    out += [f for f in g.Faces if isinstance(f, PlanarFace) and abs(f.FaceNormal.Z) < 1e-6]
            return out

        # rectangle
        loop = CurveArray()
        pts = [XYZ(-W / 2.0, -D / 2.0, 0), XYZ(W / 2.0, -D / 2.0, 0), XYZ(W / 2.0, D / 2.0, 0),
               XYZ(-W / 2.0, D / 2.0, 0)]
        for i in range(4):
            loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
        prof = CurveArrArray()
        prof.Append(loop)
        rect = fdoc.FamilyCreate.NewExtrusion(True, prof, sp, 1.0 * IN)
        fdoc.Regenerate()
        for rp, axis, pos in ((left, "x", -W / 2.0), (right, "x", W / 2.0), (front, "y", -D / 2.0),
                              (back, "y", D / 2.0)):
            for f in solid_faces(rect):
                n, o = f.FaceNormal, f.Origin
                hit = (axis == "x" and abs(abs(n.X) - 1.0) < 1e-6 and abs(o.X - pos) < 1e-6) or \
                      (axis == "y" and abs(abs(n.Y) - 1.0) < 1e-6 and abs(o.Y - pos) < 1e-6)
                if hit:
                    al = fdoc.FamilyCreate.NewAlignment(view, rp.GetReference(), f.Reference)
                    al.IsLocked = True
                    fdoc.Regenerate()
                    break
        finish(rect, show_rect)
        edges = ((front, 0), (right, 1), (back, 2), (left, 3))
        for rp, i in edges:
            c = outline(Line.CreateBound(pts[i], pts[(i + 1) % 4]), show_rect)
            fdoc.Regenerate()
            fdoc.FamilyCreate.NewAlignment(view, rp.GetReference(), c.GeometryCurve.Reference).IsLocked = True

        # circle: diameter = Width, by a labelled radius on its sketch
        circ = CurveArray()
        circ.Append(Arc.Create(XYZ.Zero, W / 2.0, 0.0, math.pi, XYZ.BasisX, XYZ.BasisY))
        circ.Append(Arc.Create(XYZ.Zero, W / 2.0, math.pi, 2.0 * math.pi, XYZ.BasisX, XYZ.BasisY))
        cprof = CurveArrArray()
        cprof.Append(circ)
        cyl = fdoc.FamilyCreate.NewExtrusion(True, cprof, sp, 1.0 * IN)
        fdoc.Regenerate()
        radial([c.Reference for ca in cyl.Sketch.Profile for c in ca][0], 0.7)
        finish(cyl, FP[P.CL_ROUND])
        arcs = [outline(Arc.Create(XYZ.Zero, W / 2.0, k * math.pi, (k + 1) * math.pi, XYZ.BasisX, XYZ.BasisY),
                        FP[P.CL_ROUND]) for k in (0, 1)]
        fdoc.Regenerate()
        for c in arcs:
            radial(c.GeometryCurve.Reference, 0.7)
        fdoc.Regenerate()
        fm.CurrentType = [ft for ft in fm.Types if ft.Name == TYPES[0][0]][0]
        t.Commit()
        return fdoc
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise


def _load_options():
    from Autodesk.Revit.DB import IFamilyLoadOptions

    class Opts(IFamilyLoadOptions):
        def OnFamilyFound(self, familyInUse, overwriteParameterValues):
            overwriteParameterValues.Value = True
            return True

        def OnSharedFamilyFound(self, sharedFamily, familyInUse, source, overwriteParameterValues):
            overwriteParameterValues.Value = True
            return True
    return Opts()


def find_family(doc, name):
    from Autodesk.Revit.DB import Family, FilteredElementCollector
    for f in FilteredElementCollector(doc).OfClass(Family):
        if f.Name == name:
            return f
    return None


def ename(e):
    """Element name (FamilySymbol.Name is hidden from IronPython)."""
    try:
        from Autodesk.Revit.DB import Element
        return Element.Name.__get__(e)
    except Exception:
        return getattr(e, "Name", u"")


def _symbols(doc, fam):
    return [doc.GetElement(i) for i in fam.GetFamilySymbolIds()] if fam is not None else []


def _version(doc, fam):
    for s in _symbols(doc, fam):
        p = s.LookupParameter(VERSION_PARAM)
        return p.AsString() if p is not None else None
    return None


def _load_file(doc, path):
    from Autodesk.Revit.DB import Transaction
    t = Transaction(doc, "Load " + os.path.basename(path))
    t.Start()
    try:
        doc.LoadFamily(path, _load_options())
        t.Commit()
    except Exception:
        t.RollBack()


def ensure_family(doc, app):
    """The clearance family in doc: as loaded, else from _families/, else built (and cached). Not in a
    transaction. A family of the same name that this module did not make is used as-is."""
    from Autodesk.Revit.DB import SaveAsOptions, Transaction
    fam = find_family(doc, FAMILY)
    if fam is not None and (_version(doc, fam) or VERSION) >= VERSION:
        return fam, "loaded"
    rfa = os.path.join(CACHE, FAMILY + u".rfa")
    if os.path.isfile(rfa):
        _load_file(doc, rfa)
        fam = find_family(doc, FAMILY)
        if fam is not None and _version(doc, fam) == VERSION:
            return fam, "from _families"
    fdoc = build_family_document(app)
    how = "built"
    title = None
    try:
        try:
            if not os.path.isdir(CACHE):
                os.makedirs(CACHE)
            o = SaveAsOptions()
            o.OverwriteExistingFile = True
            fdoc.SaveAs(rfa, o)
            how = "built + cached"
        except Exception:
            how = "built (not cached)"
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, _load_options())
    finally:
        fdoc.Close(False)
    fam = find_family(doc, FAMILY)
    if fam is None and title:
        fam = find_family(doc, title)
        if fam is not None:
            t = Transaction(doc, "Name " + FAMILY)
            t.Start()
            fam.Name = FAMILY
            t.Commit()
    if fam is None:
        raise Exception(u"{0} did not load".format(FAMILY))
    return fam, how


# ---------------------------------------------------------------------------
# Tag: a project tag whose label shows Mark, turned into a Generic Model tag
# ---------------------------------------------------------------------------
def _mark_label_family(doc):
    """An editable tag family in doc with a label on Mark (a Door Tag, usually)."""
    from Autodesk.Revit.DB import AnnotationLabel, BuiltInParameter, Family, FilteredElementCollector
    prefer = (u"Door Tag", u"Generic Model Element Tag", u"Multi Category Tag")
    fams = [f for f in FilteredElementCollector(doc).OfClass(Family)
            if f.IsEditable and f.FamilyCategory is not None and f.FamilyCategory.Name.endswith("Tags")]
    fams.sort(key=lambda f: (prefer.index(f.Name) if f.Name in prefer else 99, f.Name))
    for f in fams[:30]:
        fd = None
        try:
            fd = doc.EditFamily(f)
            labs = list(FilteredElementCollector(fd).OfClass(AnnotationLabel))
            ok = False
            for lb in labs:
                for fmt in lb.GetParameterFormatting():
                    d = fmt.GetParameterDefinition(fd)
                    if d is not None and getattr(d, "BuiltInParameter", None) == BuiltInParameter.ALL_MODEL_MARK:
                        ok = True
            if ok and len(labs) == 1:
                return f, fd
        except Exception:
            pass
        if fd is not None:
            fd.Close(False)
    return None, None


def ensure_tag(doc, app):
    """'ODI - Clearance Tag' (Generic Model tag showing the zone's Mark). Not in a transaction. None when no
    tag could be made - the zones are still numbered and scheduled."""
    from Autodesk.Revit.DB import BuiltInCategory, ElementId, SaveAsOptions, Transaction
    fam = find_family(doc, TAG_FAMILY)
    if fam is not None:
        return fam, "loaded"
    rfa = os.path.join(CACHE, TAG_FAMILY + u".rfa")
    if os.path.isfile(rfa):
        _load_file(doc, rfa)
        fam = find_family(doc, TAG_FAMILY)
        if fam is not None:
            return fam, "from _families"
    src, fd = _mark_label_family(doc)
    if src is None:
        return None, "no tag family with a Mark label to start from"
    try:
        t = Transaction(fd, "Clearance tag")
        t.Start()
        fd.OwnerFamily.FamilyCategoryId = ElementId(BuiltInCategory.OST_GenericModelTags)
        t.Commit()
        # saved under the tag's own name first: loading the edited copy unsaved would replace the source tag
        try:
            if not os.path.isdir(CACHE):
                os.makedirs(CACHE)
            o = SaveAsOptions()
            o.OverwriteExistingFile = True
            fd.SaveAs(rfa, o)
        except Exception as ex:
            return None, u"tag not saved ({0})".format(ex)
    finally:
        fd.Close(False)
    _load_file(doc, rfa)
    fam = find_family(doc, TAG_FAMILY)
    return fam, (u"made from " + src.Name) if fam is not None else u"did not load"


# ---------------------------------------------------------------------------
# Schedule
# ---------------------------------------------------------------------------
SCHEDULE_FIELDS = [u"Mark", P.CL_NAME, u"Type", P.CL_KIND, P.CL_OWNER, P.CL_WIDTH, P.CL_DEPTH, P.CL_HEIGHT,
                   P.CL_AREA, P.CL_VOLUME, P.CL_CODE, P.CL_STATUS, P.ITEM_SOURCE, u"Level"]


def ensure_schedule(doc):
    """'ODI Clearances': every zone with its size, owner, code and status (own transaction unless one is open)."""
    from Autodesk.Revit.DB import (BuiltInCategory, ElementId, FilteredElementCollector, ScheduleFilter,
                                   ScheduleFilterType, ScheduleSortGroupField, ScheduleSortOrder, Transaction,
                                   ViewSchedule)
    for v in FilteredElementCollector(doc).OfClass(ViewSchedule):
        if v.Name == SCHEDULE:
            return v
    t = None
    if not doc.IsModifiable:
        t = Transaction(doc, "ODI Clearances schedule")
        t.Start()
    try:
        vs = ViewSchedule.CreateSchedule(doc, ElementId(BuiltInCategory.OST_GenericModel))
        vs.Name = SCHEDULE
        d = vs.Definition
        avail = {}
        for sf in d.GetSchedulableFields():
            avail.setdefault(sf.GetName(doc), sf)
        ids = {}
        for n in SCHEDULE_FIELDS:
            sf = avail.get(n)
            if sf is not None:
                ids[n] = d.AddField(sf).FieldId
        if P.CL_NAME in ids:
            d.AddFilter(ScheduleFilter(ids[P.CL_NAME], ScheduleFilterType.HasValue))
        for n in (P.ITEM_SOURCE, u"Mark"):
            if n in ids:
                d.AddSortGroupField(ScheduleSortGroupField(ids[n], ScheduleSortOrder.Ascending))
        if t is not None:
            t.Commit()
        return vs
    except Exception:
        if t is not None and t.HasStarted() and not t.HasEnded():
            t.RollBack()
        raise


# ---------------------------------------------------------------------------
# Kit: everything needed to place zones
# ---------------------------------------------------------------------------
class Kit(object):
    def __init__(self, doc, fam, tag_fam):
        self.fam = fam
        self.symbols = dict((ename(s), s) for s in _symbols(doc, fam))
        self.tag_symbol = _symbols(doc, tag_fam)[0] if tag_fam is not None else None
        self.notes = []
        self._mark = None

    def symbol(self, kind):
        return self.symbols.get(type_for(kind)) or (list(self.symbols.values())[0] if self.symbols else None)

    def next_mark(self, doc):
        if self._mark is None:
            n = 0
            for inst in zones(doc):
                m = inst.LookupParameter(u"Mark")
                s = (m.AsString() or u"") if m is not None else u""
                if s.startswith(MARK_PREFIX):
                    try:
                        n = max(n, int(s[len(MARK_PREFIX):]))
                    except ValueError:
                        pass
            self._mark = n
        self._mark += 1
        return u"{0}{1:03d}".format(MARK_PREFIX, self._mark)


def ensure(doc, app, schedule=True, tag=True):
    """Family, tag, schedule and the ODI identification parameters. Call outside a transaction."""
    notes = []
    fam, how = ensure_family(doc, app)
    notes.append(u"{0}: {1}".format(FAMILY, how))
    tag_fam = None
    if tag:
        try:
            tag_fam, th = ensure_tag(doc, app)
            notes.append(u"{0}: {1}".format(TAG_FAMILY, th))
        except Exception as ex:
            notes.append(u"{0}: not made ({1})".format(TAG_FAMILY, ex))
    try:
        P.ensure_item_params(doc, app)
    except Exception as ex:
        notes.append(u"ODI Item parameters not bound: {0}".format(ex))
    if schedule:
        try:
            ensure_schedule(doc)
        except Exception as ex:
            notes.append(u"{0} schedule not made: {1}".format(SCHEDULE, ex))
    kit = Kit(doc, fam, tag_fam)
    kit.notes = notes
    return kit


def get_kit(doc, notes):
    """ensure() for a tool: what was made goes to notes; None (with a note) when the family cannot be made."""
    try:
        kit = ensure(doc, doc.Application)
    except Exception as ex:
        notes.append(u"Clearance zones not placed: {0} is not available ({1}).".format(FAMILY, ex))
        return None
    notes.extend(n for n in kit.notes if u"loaded" not in n)
    return kit


def plan_view(doc, level):
    """Floor plan to tag zones in: the active one when it shows the level, else the level's first. Or None."""
    from Autodesk.Revit.DB import FilteredElementCollector, ViewPlan, ViewType

    def ok(v):
        return (isinstance(v, ViewPlan) and not v.IsTemplate and v.ViewType == ViewType.FloorPlan
                and v.GenLevel is not None and v.GenLevel.Id == level.Id)
    av = doc.ActiveView
    if ok(av):
        return av
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if ok(v):
            return v
    return None


# ---------------------------------------------------------------------------
# Placing, finding, removing (inside the caller's transaction)
# ---------------------------------------------------------------------------
def place(doc, kit, level, zone):
    from Autodesk.Revit.DB import BuiltInParameter, ElementTransformUtils, Line, XYZ
    from Autodesk.Revit.DB.Structure import StructuralType
    sym = kit.symbol(zone.kind)
    if sym is None:
        raise Exception(u"No clearance family type")
    if not sym.IsActive:
        sym.Activate()
        doc.Regenerate()
    x, y = zone.centre[0], zone.centre[1]
    p = XYZ(x, y, level.Elevation)
    inst = doc.Create.NewFamilyInstance(p, sym, level, StructuralType.NonStructural)
    if zone.offset:
        for bip in (BuiltInParameter.INSTANCE_ELEVATION_PARAM, BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM):
            q = inst.get_Parameter(bip)
            if q is not None and not q.IsReadOnly:
                q.Set(zone.offset * IN)
                break
    P.set_value(inst, P.CL_WIDTH, max(zone.width, 0.5))
    P.set_value(inst, P.CL_DEPTH, max(zone.width if zone.round else zone.depth, 0.5))
    P.set_value(inst, P.CL_HEIGHT, max(zone.height, 0.25))
    P.set_value(inst, P.CL_ROUND, zone.round)
    P.set_value(inst, P.CL_NAME, zone.name)
    P.set_value(inst, P.CL_KIND, zone.label_kind or type_for(zone.kind))
    P.set_value(inst, P.CL_OWNER, zone.owner)
    P.set_value(inst, P.CL_OWNER_KEY, zone.owner_key)
    P.set_value(inst, P.CL_OWNER_ID, u"" if zone.owner_id is None else zone.owner_id)
    P.set_value(inst, P.CL_CODE, zone.code)
    P.set_value(inst, P.CL_STATUS, zone.status)
    P.set_value(inst, P.ITEM_SOURCE, zone.source)
    P.set_value(inst, P.ITEM_KEY, u"clearance")
    m = inst.LookupParameter(u"Mark")
    if m is not None and not m.IsReadOnly:
        m.Set(kit.next_mark(doc))
    if abs(zone.angle) > 1e-9:
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(p, XYZ(p.X, p.Y, p.Z + 1.0)), zone.angle)
    return inst


def place_all(doc, kit, level, zs, notes, made=None):
    """Place the zones, link each to its owner and tag it in the level's floor plan. Returns how many (made: a list
    that gets the instances)."""
    view = plan_view(doc, level)
    made = [] if made is None else made
    for z in zs:
        try:
            made.append(place(doc, kit, level, z))
        except Exception as ex:
            notes.append(u"Clearance '{0}' not placed: {1}".format(z.name, ex))
    doc.Regenerate()                    # once: places and owners are final before they are linked and tagged
    for inst in made:
        link(doc, inst)
        tag(doc, kit, view, inst)
    if kit.tag_symbol is None and made:
        notes.append(u"Clearance zones are numbered (Mark) and scheduled; no tag family could be made from a "
                     u"tag with a Mark label in this project.")
    return len(made)


def link(doc, inst):
    """Record where a zone sits from its owner (Owner Id)."""
    owner = FW.find(doc, P.get_text(inst, P.CL_OWNER_ID))
    at = FW.pose(owner) if owner is not None else None
    if at is not None:
        text = FW.make_link(at, FW.pose(inst))
        if text != P.get_text(inst, P.CL_LINK):
            P.set_value(inst, P.CL_LINK, text)


def refresh(doc):
    """Bring every zone back beside its owner, as it stands now. A zone you moved or resized while its owner
    stayed keeps your change; one whose owner is gone says so in its Status. Returns {what: how many}."""
    from Autodesk.Revit.DB import ElementId
    n = {"moved": 0, "kept": 0, "ok": 0, "orphan": 0, "free": 0}
    for z in zones(doc):
        oid = P.get_text(z, P.CL_OWNER_ID)
        if not oid or z.GroupId != ElementId.InvalidElementId:       # no owner, or a group carries it
            n["free"] += 1
            continue
        owner = FW.find(doc, oid)
        if owner is None:
            P.set_value(z, P.CL_STATUS, ORPHAN)
            n["orphan"] += 1
            continue
        at = FW.pose(owner)
        if at is None:
            n["free"] += 1
            continue
        what, target = FW.decide(P.get_text(z, P.CL_LINK), at, FW.pose(z))
        if what == "move":
            FW.move_to(doc, z, target)
            doc.Regenerate()
        link(doc, z)                    # also when both moved together: the owner's new place is the reference
        n[{"move": "moved", "keep": "kept"}.get(what, what)] += 1
    return n


def set_shown(doc, views, shown=None):
    """Show or hide every zone (and so its tags) in the views; shown None: the opposite of the first view that
    can show them (None returned when no view can).
    Hides the elements themselves, so it also works where a view template controls the view. Returns shown."""
    from Autodesk.Revit.DB import ElementId, ViewType as T
    from System.Collections.Generic import List
    model = (T.FloorPlan, T.CeilingPlan, T.EngineeringPlan, T.AreaPlan, T.ThreeD, T.Section, T.Elevation, T.Detail)
    views = [v for v in views if not v.IsTemplate and v.ViewType in model]      # not sheets, schedules, legends
    if not views:
        return None
    zs = zones(doc)
    if shown is None:
        shown = all(z.IsHidden(views[0]) for z in zs if z.CanBeHidden(views[0]))
    for v in views:
        ids = List[ElementId]([z.Id for z in zs if z.CanBeHidden(v) and z.IsHidden(v) == shown])
        if ids.Count:
            (v.UnhideElements if shown else v.HideElements)(ids)
    return shown


def tag(doc, kit, view, inst):
    """Tag a zone at its centre in a plan view. None without a tag family."""
    from Autodesk.Revit.DB import IndependentTag, Reference, TagOrientation
    if kit.tag_symbol is None or view is None:
        return None
    if not kit.tag_symbol.IsActive:
        kit.tag_symbol.Activate()
    try:
        return IndependentTag.Create(doc, kit.tag_symbol.Id, view.Id, Reference(inst), False,
                                     TagOrientation.Horizontal, centre(inst))
    except Exception:
        return None


def zones(doc, source=None):
    """Every clearance zone instance in the document (source: only those an ODI tool of that name placed)."""
    from Autodesk.Revit.DB import FamilyInstanceFilter, FilteredElementCollector
    fam = find_family(doc, FAMILY)
    out = []
    for sid in (fam.GetFamilySymbolIds() if fam is not None else ()):
        out.extend(FilteredElementCollector(doc).WherePasses(FamilyInstanceFilter(doc, sid)))
    if source is not None:
        out = [z for z in out if P.get_text(z, P.ITEM_SOURCE) == source]
    return out


def is_zone(elem):
    try:
        return elem.Symbol.FamilyName == FAMILY
    except Exception:
        return False


def centre(inst):
    return inst.Location.Point


def remove(doc, source=None, where=None):
    """Delete zones (source: only those an ODI tool of that name placed; where(inst): a further test) and
    their tags. Returns how many."""
    from Autodesk.Revit.DB import ElementId
    from System.Collections.Generic import List
    gone = [z.Id for z in zones(doc, source) if where is None or where(z)]
    if gone:
        doc.Delete(List[ElementId](gone))
    return len(gone)


def read(inst):
    """A zone's values as a dict (inches)."""
    def ln(n):
        try:
            p = inst.get_Parameter(P.guid(n))
            return p.AsDouble() * 12.0 if p is not None else None
        except Exception:
            return None
    out = dict((k, P.get_text(inst, n)) for k, n in (
        ("name", P.CL_NAME), ("kind", P.CL_KIND), ("owner", P.CL_OWNER), ("owner_key", P.CL_OWNER_KEY),
        ("owner_id", P.CL_OWNER_ID), ("code", P.CL_CODE), ("status", P.CL_STATUS), ("source", P.ITEM_SOURCE)))
    out.update(width=ln(P.CL_WIDTH), depth=ln(P.CL_DEPTH), height=ln(P.CL_HEIGHT))
    m = inst.LookupParameter(u"Mark")
    out["mark"] = m.AsString() if m is not None else None
    return out
