# -*- coding: utf-8 -*-
"""Generate the basic ODI restroom families from the Generic Model template.

Every family is built in memory from a small spec (boxes, cylinders, bars along
X), saved to the button's _Resources folder, and loaded into the project. The
next run (or another project) loads the saved .rfa instead of rebuilding.

Conventions (all families):
    wall-mounted: wall face on y = 0, object projects toward -Y, centred on x = 0
    floor / ceiling: centred on the origin
    heights are modelled at their ADA mounting height above the placement level
Revit 2022+ (ForgeTypeId API). Runs only outside a transaction on the project.
"""

import math
import os

from Autodesk.Revit.DB import (
    Arc,
    BuiltInCategory,
    BuiltInParameter,
    Category,
    Color,
    CurveArray,
    CurveArrArray,
    Family,
    FilteredElementCollector,
    GroupTypeId,
    IFamilyLoadOptions,
    Level,
    Line,
    Material,
    Options,
    PlanarFace,
    Plane,
    ReferenceArray,
    ReferencePlane,
    SaveAsOptions,
    SketchPlane,
    Solid,
    SpecTypeId,
    Transaction,
    TransactionStatus,
    ViewPlan,
    ViewType,
    XYZ,
)

from adarestroom import catalog as C

IN = 1.0 / 12.0

BIC = {
    "plumbing": BuiltInCategory.OST_PlumbingFixtures,
    "specialty": BuiltInCategory.OST_SpecialityEquipment,
    "generic": BuiltInCategory.OST_GenericModel,
    "mech": BuiltInCategory.OST_MechanicalEquipment,
    "lightdev": BuiltInCategory.OST_LightingDevices,
    "elecfix": BuiltInCategory.OST_ElectricalFixtures,
    "light": BuiltInCategory.OST_LightingFixtures,
    "airterm": BuiltInCategory.OST_DuctTerminal,
    "firealarm": BuiltInCategory.OST_FireAlarmDevices,
}

# Bump when generated geometry/parameters change: loaded or saved families with an
# older (or missing) "ODI Family Version" are rebuilt and reloaded over the old ones.
FAMILY_VERSION = "3"
VERSION_PARAM = "ODI Family Version"
GENERATED_MAKER = "ODI Generic"     # Manufacturer of generated families; anything else counts as the user's
DUCT_SYSTEMS = ("SupplyAir", "ReturnAir", "ExhaustAir")
POWER = "Power"                     # electrical power connector

MATS = {
    "porcelain": ("ODI - RR Vitreous China White", (250, 250, 250), 0),
    "steel": ("ODI - RR Stainless Steel", (190, 194, 198), 0),
    "glass": ("ODI - RR Mirror Glass", (200, 220, 230), 20),
    "counter": ("ODI - RR Solid Surface Counter", (225, 222, 215), 0),
    "plastic": ("ODI - RR Plastic White", (240, 240, 236), 0),
    "sign": ("ODI - RR Sign Blue", (30, 70, 160), 0),
    "grille": ("ODI - RR Grille White", (235, 235, 235), 0),
}


# ---------------------------------------------------------------------------
# Specs (inches). Primitive tuples:
#   ("box", x0, x1, y0, y1, z0, z1, mat, vis_param)
#   ("cylz", cx, cy, r, z0, z1, mat, vis_param)
#   ("xbar", profile, start_formula, end_formula, mat)   profile: ("circle", cy, cz, r) | ("rect", y0, y1, z0, z1)
#   ("pbox", mode, w, d, z0, z1, mat, w_param, d_param, start_param, end_param)
#       parametric box: faces locked to reference planes with labelled Width / depth
#       dimensions; extrusion start/end tied to parameters when given.
#       mode "wall": y from -d to 0 (wall face)   mode "center": y from -d/2 to d/2
# Connectors: (system, dia_in, prim_index, face_normal(x,y,z))
# Params: (name, kind, instance, value, formula)   kind: length|number|text|yesno
# ---------------------------------------------------------------------------
class FamSpec(object):
    def __init__(self, name, cat, prims, params=None, connectors=None, subcat=None, desc=""):
        self.name = name
        self.cat = cat
        self.prims = prims
        self.params = params or []
        self.connectors = connectors or []
        self.subcat = subcat
        self.desc = desc


def _plumb_params(spec):
    return [
        ("ODI DFU", "text", False, str(spec.dfu), None),
        ("ODI Trap Size", "text", False, C.fmt_pipe(spec.trap), None),
        ("ODI Drain Size", "text", False, C.fmt_pipe(spec.drain), None),
        ("ODI Vent Size", "text", False, C.fmt_pipe(spec.vent), None),
        ("ODI CW Size", "text", False, C.fmt_pipe(spec.cw), None),
        ("ODI HW Size", "text", False, C.fmt_pipe(spec.hw), None),
        ("ODI WSFU", "text", False, "{0:g}".format(spec.wsfu), None),
        ("ODI Min Pressure psi", "text", False, "{0:g}".format(spec.psi), None),
    ]


def _ada(ref):
    return [("ODI ADA Reference", "text", False, ref, None)]


def _wall_box(spec, mat, ref, cat="specialty", connectors=None):
    """Wall-mounted box: Width / Projection / Height (type), Mounting Height (instance, bottom AFF)."""
    h = spec.z1 - spec.z0
    return FamSpec(spec.family, cat, [
        ("pbox", "wall", spec.width, spec.proj, spec.z0, spec.z1, mat,
         "Width", "Projection", "Mounting Height", "Top Height"),
    ], params=[
        ("Width", "length", False, spec.width, None),
        ("Projection", "length", False, spec.proj, None),
        ("Height", "length", False, h, None),
        ("Mounting Height", "length", True, spec.z0, None),
        ("Top Height", "length", True, spec.z1, "Mounting Height + Height"),
    ] + _ada(ref), connectors=connectors, desc=spec.Label)


def _ceiling_box(name, cat, w, l, h, mat, ref, desc, extra=None, connectors=None):
    """Ceiling device centred on its point: Width / Length / Height (type); face 1/4\" below the ceiling."""
    return FamSpec(name, cat, [
        ("pbox", "center", w, l, -0.25, h, mat, "Width", "Length", None, "Height"),
    ], params=[
        ("Width", "length", False, w, None),
        ("Length", "length", False, l, None),
        ("Height", "length", False, h, None),
    ] + (extra or []) + _ada(ref), connectors=connectors, desc=desc)


def build_specs():
    specs = {}
    wc, wcw = C.WATER_CLOSETS
    specs[wc.family] = FamSpec(wc.family, "plumbing", [
        ("box", -10.0, 10.0, -8.0, 0.0, 15.0, 30.0, "porcelain", None),           # tank
        ("box", -5.0, 5.0, -24.0, -6.0, 0.0, 12.0, "porcelain", None),            # pedestal
        ("box", -7.5, 7.5, -wc.depth, -6.0, 12.0, 15.5, "porcelain", None),       # bowl
        ("box", -7.5, 7.5, -wc.depth + 1.0, -8.0, 15.5, wc.seat, "plastic", None),  # seat
        ("box", -10.0, -8.0, -9.0, -8.0, 27.0, 29.0, "steel", "Flush Handle Left"),
        ("box", 8.0, 10.0, -9.0, -8.0, 27.0, 29.0, "steel", "Flush Handle Right"),
        ("cylz", 0.0, -wc.rough_in, 1.5, -0.5, 0.0, "porcelain", None),            # 3" outlet stub
        ("box", -7.0, -5.0, -1.0, 0.0, 7.0, 9.0, "steel", None),                   # CW stop
    ], params=_plumb_params(wc) + _ada("ADA 604; seat 17\"-19\" AFF; flush control on open side") + [
        ("Flush Handle Left", "yesno", True, 1, None),
        ("Flush Handle Right", "yesno", True, 0, "not(Flush Handle Left)"),
    ], connectors=[("Sanitary", wc.drain, 6, (0, 0, -1)), ("DomesticColdWater", wc.cw, 7, (0, 1, 0))],
        desc=wc.Label)

    specs[wcw.family] = FamSpec(wcw.family, "plumbing", [
        ("box", -7.0, 7.0, -3.0, 0.0, 8.0, 16.0, "porcelain", None),               # wall plate
        ("box", -7.5, 7.5, -wcw.depth, -3.0, 10.0, 15.5, "porcelain", None),       # bowl
        ("box", -7.5, 7.5, -wcw.depth + 1.0, -5.0, 15.5, wcw.seat, "plastic", None),
        ("box", -1.0, 1.0, -4.0, -2.0, 16.0, 40.0, "steel", None),                 # flush valve
        ("box", -4.0, -1.0, -5.0, -3.0, 38.0, 39.0, "steel", "Flush Handle Left"),
        ("box", 1.0, 4.0, -5.0, -3.0, 38.0, 39.0, "steel", "Flush Handle Right"),
        ("box", -2.0, 2.0, -1.0, 0.0, 7.0, 11.0, "porcelain", None),               # outlet
        ("box", -1.0, 1.0, -1.0, 0.0, 39.0, 41.0, "steel", None),                  # 1" supply
    ], params=_plumb_params(wcw) + _ada("ADA 604; carrier in 6\" min chase") + [
        ("Flush Handle Left", "yesno", True, 1, None),
        ("Flush Handle Right", "yesno", True, 0, "not(Flush Handle Left)"),
    ], connectors=[("Sanitary", wcw.drain, 6, (0, 1, 0)), ("DomesticColdWater", wcw.cw, 7, (0, 1, 0))],
        desc=wcw.Label)

    for lav in C.LAVATORIES:
        w = lav.width / 2.0
        if lav.Key == "lav_wall":
            body = [
                ("box", -w, w, -lav.depth, 0.0, lav.rim - 5.0, lav.rim, "porcelain", None),
                ("box", -1.0, 1.0, -4.0, -2.0, lav.rim, lav.rim + 6.0, "steel", None),
            ]
        else:
            body = [
                ("box", -w, w, -lav.depth, 0.0, lav.rim - 1.5, lav.rim, "counter", None),
                ("box", -w, w, -lav.depth, -lav.depth + 1.0, lav.knee + 0.5, lav.rim - 1.5, "counter", None),
                ("box", -8.0, 8.0, -17.0, -3.0, lav.knee + 0.5, lav.rim - 1.5, "porcelain", None),
                ("box", -1.0, 1.0, -4.0, -2.0, lav.rim, lav.rim + 6.0, "steel", None),
            ]
        n = len(body)
        body += [
            ("box", -1.0, 1.0, -1.0, 0.0, 16.0, 18.0, "steel", None),     # 1-1/2" waste
            ("box", -5.0, -3.0, -1.0, 0.0, 20.0, 22.0, "steel", None),    # HW (left)
            ("box", 3.0, 5.0, -1.0, 0.0, 20.0, 22.0, "steel", None),      # CW (right)
        ]
        specs[lav.family] = FamSpec(lav.family, "plumbing", body,
                                    params=_plumb_params(lav) + _ada("ADA 606: rim 34\" max, knee 27\" min, insulate pipes (606.5)"),
                                    connectors=[("Sanitary", lav.drain, n, (0, 1, 0)),
                                                ("DomesticHotWater", lav.hw, n + 1, (0, 1, 0)),
                                                ("DomesticColdWater", lav.cw, n + 2, (0, 1, 0))],
                                    desc=lav.Label)

    ur = C.URINALS[0]
    specs[ur.family] = FamSpec(ur.family, "plumbing", [
        ("box", -7.0, 7.0, -ur.depth, -10.0, ur.rim - 4.0, ur.rim, "porcelain", None),
        ("box", -9.0, 9.0, -10.0, 0.0, ur.rim - 4.0, 34.0, "porcelain", None),
        ("box", -1.0, 1.0, -4.0, -2.0, 34.0, ur.flush_h, "steel", None),
        ("box", -1.0, 1.0, -1.0, 0.0, ur.rim - 1.0, ur.rim + 1.0, "steel", None),
        ("box", -1.0, 1.0, -1.0, 0.0, ur.flush_h - 1.0, ur.flush_h + 1.0, "steel", None),
    ], params=_plumb_params(ur) + _ada("ADA 605: rim 17\" max AFF, 13-1/2\" min projection"),
        connectors=[("Sanitary", ur.drain, 3, (0, 1, 0)), ("DomesticColdWater", ur.cw, 4, (0, 1, 0))],
        desc=ur.Label)

    fd = C.FLOOR_DRAIN
    specs[fd.family] = FamSpec(fd.family, "plumbing", [
        ("box", -3.0, 3.0, -3.0, 3.0, -0.25, 0.0, "steel", None),
        ("cylz", 0.0, 0.0, 1.0, -4.0, -0.25, "steel", None),
        ("box", 1.0, 2.5, -0.25, 0.25, -3.0, -2.5, "steel", None),          # trap primer inlet
    ], params=_plumb_params(fd) + _ada("Grate flush with floor, openings 1/2\" max (ADA 302.3); "
                                       "trap primer / trap seal device (IPC 1002.4)"),
        connectors=[("Sanitary", fd.drain, 1, (0, 0, -1)), ("DomesticColdWater", 0.5, 2, (1, 0, 0))],
        desc=fd.Label)

    # Grab bars: Length-driven bar + two posts, all extruded along X
    gs = C.ACC["grab_side"]
    cy = -(C.GRAB_WALL_GAP + gs.dia / 2.0)
    cz = gs.top - gs.dia / 2.0
    specs[gs.family] = FamSpec(gs.family, "specialty", [
        ("xbar", ("circle", cy, cz, gs.dia / 2.0), "Bar Start", "Bar End", "steel"),
        ("xbar", ("rect", cy, 0.0, cz - 0.5, cz + 0.5), "Bar Start", "Post Left End", "steel"),
        ("xbar", ("rect", cy, 0.0, cz - 0.5, cz + 0.5), "Post Right Start", "Bar End", "steel"),
    ], params=[
        ("Length", "length", True, 42.0, None),
        ("Post Width", "length", False, 1.0, None),
        ("Bar Start", "length", True, -21.0, "Length / 2 - Length"),
        ("Bar End", "length", True, 21.0, "Length / 2"),
        ("Post Left End", "length", True, -20.0, "Bar Start + Post Width"),
        ("Post Right Start", "length", True, 20.0, "Bar End - Post Width"),
    ] + _ada("ADA 609: 1-1/4\"-2\" dia, 1-1/2\" from wall, 33\"-36\" AFF to top; 604.5 lengths"),
        desc=u"Grab bar 1-1/2\" dia, top at 34\" AFF")

    gv = C.ACC["grab_vert"]
    specs[gv.family] = FamSpec(gv.family, "specialty", [
        ("cylz", 0.0, cy, 0.75, gv.z0, gv.z1, "steel", None),
        ("box", -0.5, 0.5, cy, 0.0, gv.z0, gv.z0 + 1.0, "steel", None),
        ("box", -0.5, 0.5, cy, 0.0, gv.z1 - 1.0, gv.z1, "steel", None),
    ], params=_ada("ICC A117.1-2017 604.5.1: 18\" vertical bar, bottom 39\"-41\" AFF"), desc=gv.Label)

    refs = {
        "tp": ("plastic", "ADA 604.7: 7\"-9\" in front of WC, outlet 15\"-48\" AFF", "specialty"),
        "napkin": ("steel", "ADA 604.3.2 permitted in WC clearance", "specialty"),
        "seat_cover": ("steel", "ADA 609.3: 12\" min above grab bar", "specialty"),
        "mirror": ("glass", "ADA 603.3: bottom 40\" max AFF over lavatory", "specialty"),
        "soap": ("plastic", "ADA 308.2.2: 44\" max operable over lavatory", "specialty"),
        "towel": ("steel", "ADA 308.2: 48\" max operable; 307.2: 4\" max projection", "specialty"),
        "dryer": ("steel", "ADA 308.2: 48\" max operable; 307.2: 4\" max projection", "specialty"),
        "hook": ("steel", "ADA 603.4: 48\" max AFF", "specialty"),
        "baby": ("plastic", "ADA 902.3: surface 28\"-34\" AFF, 30\"x48\" clear floor", "specialty"),
        "sign": ("sign", "ADA 703: tactile 48\"-60\" AFF, latch side", "specialty"),
        "switch": ("plastic", "ADA 308.2: 48\" max AFF; IECC C405.2.1 occupancy sensor", "lightdev"),
        "gfci": ("plastic", "NEC 210.8(B)(1): GFCI in bathrooms; ADA 308.2", "elecfix"),
        "strobe": ("sign", "NFPA 72 18.5.5: entire lens 80\"-96\" AFF; IBC 907.5.2.3 / ADA 702", "firealarm"),
        "emergency": ("plastic", "IBC 1008.3: 90 min battery, 1 fc avg at the floor; NFPA 101 7.9", "light"),
    }
    powered = ("dryer", "gfci", "emergency", "switch")
    for key, (mat, ref, cat) in refs.items():
        sp = C.ACC[key]
        conn = [(POWER, None, 0, (0, 1, 0))] if key in powered else None
        specs[sp.family] = _wall_box(sp, mat, ref, cat, conn)

    ef = C.EXHAUST_FAN
    specs[ef.family] = _ceiling_box(
        ef.family, "mech", ef.width, ef.length, ef.height, "grille",
        "IMC Table 403.3.1.1: 70 cfm per WC/urinal (50 continuous); IMC 403.2.1 no recirculation",
        "Ceiling exhaust fan", extra=[("Airflow", "number", False, 70.0, None)],
        connectors=[("ExhaustAir", ef.neck, 0, (0, 0, 1)), (POWER, None, 0, (1, 0, 0))])
    sa = C.SUPPLY_GRILLE
    specs[sa.family] = _ceiling_box(
        sa.family, "airterm", sa.width, sa.length, sa.height, "grille",
        "Supply below exhaust: room kept negative (IMC 403.2.1); balance with door undercut / transfer grille",
        "Supply air grille, lay-in", extra=[("Airflow", "number", False, 55.0, None)],
        connectors=[("SupplyAir", sa.neck, 0, (0, 0, 1))])
    specs["ODI - LED Troffer 2x2"] = _ceiling_box(
        "ODI - LED Troffer 2x2", "light", 24.0, 24.0, 4.0, "grille",
        "Wet-location rated; occupancy sensor control (IECC C405.2.1)", "2x2 LED troffer",
        connectors=[(POWER, None, 0, (0, 0, 1))])
    oc = C.OCC_SENSOR_CEILING
    specs[oc.family] = _ceiling_box(
        oc.family, "lightdev", oc.width, oc.length, oc.height, "plastic",
        "IECC C405.2.1.1: auto-off within 20 min; toilet rooms require occupancy sensing", "Ceiling occupancy sensor",
        connectors=[(POWER, None, 0, (0, 0, 1))])

    for sp in specs.values():
        sp.params.append((VERSION_PARAM, "text", False, FAMILY_VERSION, None))
    return specs


SPECS = build_specs()               # made before your standards change the catalog sizes


# ---------------------------------------------------------------------------
# Family document construction
# ---------------------------------------------------------------------------
def find_template(app):
    root = app.FamilyTemplatePath
    wanted = ("generic model.rft", "metric generic model.rft")
    found = {}
    if root and os.path.isdir(root):
        for r, _d, files in os.walk(root):
            for n in files:
                low = n.lower()
                if low in wanted and low not in found:
                    found[low] = os.path.join(r, n)
    for w in wanted:
        if w in found:
            return found[w]
    return None


def _plan_view(fdoc):
    views = [v for v in FilteredElementCollector(fdoc).OfClass(ViewPlan) if not v.IsTemplate]
    for v in views:
        if v.ViewType == ViewType.FloorPlan:
            return v
    return views[0] if views else None


def _rect_loop(x0, y0, x1, y1, z=0.0):
    pts = [XYZ(x0, y0, z), XYZ(x1, y0, z), XYZ(x1, y1, z), XYZ(x0, y1, z)]
    arr = CurveArray()
    for i in range(4):
        arr.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
    return arr


def _circle_loop(center, r, xdir, ydir):
    arr = CurveArray()
    arr.Append(Arc.Create(center, r, 0.0, math.pi, xdir, ydir))
    arr.Append(Arc.Create(center, r, math.pi, 2.0 * math.pi, xdir, ydir))
    return arr


def _profile(loop):
    prof = CurveArrArray()
    prof.Append(loop)
    return prof


def _material(fdoc, key):
    name, rgb, transp = MATS[key]
    for m in FilteredElementCollector(fdoc).OfClass(Material):
        if m.Name == name:
            return m
    m = fdoc.GetElement(Material.Create(fdoc, name))
    m.Color = Color(rgb[0], rgb[1], rgb[2])
    if transp:
        m.Transparency = transp
    return m


def _add_param(fm, name, kind, instance):
    spec = {
        "length": SpecTypeId.Length,
        "number": SpecTypeId.Number,
        "text": SpecTypeId.String.Text,
        "yesno": SpecTypeId.Boolean.YesNo,
    }[kind]
    group = GroupTypeId.Geometry if kind == "length" else (
        GroupTypeId.Visibility if kind == "yesno" else GroupTypeId.Data)
    return fm.AddParameter(name, group, spec, instance)


def _set_param_value(fm, p, kind, value):
    if kind == "length":
        fm.Set(p, float(value) * IN)
    elif kind == "number":
        fm.Set(p, float(value))
    elif kind == "yesno":
        fm.Set(p, int(value))
    else:
        fm.Set(p, value if value is not None else "")


def _set_extrusion_range(ext, z0, z1):
    pe = ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM)
    ps = ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM)
    pe.Set(max(z1, pe.AsDouble(), z0 + 1e-3) + 1.0)
    ps.Set(z0)
    pe.Set(z1)


def _face_ref(fdoc, elem, normal):
    opt = Options()
    opt.ComputeReferences = True
    want = XYZ(normal[0], normal[1], normal[2])
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and f.FaceNormal.IsAlmostEqualTo(want):
                    return f.Reference
    return None


def _new_plane(fdoc, view, name, axis, offset, span=6.0):
    if axis == "x":
        a, b = XYZ(offset, -span, 0.0), XYZ(offset, span, 0.0)
    else:
        a, b = XYZ(-span, offset, 0.0), XYZ(span, offset, 0.0)
    rp = fdoc.FamilyCreate.NewReferencePlane(a, b, XYZ.BasisZ, view)
    rp.Name = name
    return rp


def _center_plane(fdoc, axis):
    for rp in FilteredElementCollector(fdoc).OfClass(ReferencePlane):
        n = rp.Normal
        p = rp.BubbleEnd
        if axis == "x" and abs(abs(n.X) - 1.0) < 1e-6 and abs(p.X) < 1e-6:
            return rp
        if axis == "y" and abs(abs(n.Y) - 1.0) < 1e-6 and abs(p.Y) < 1e-6:
            return rp
    return None


def _dim(fdoc, view, planes, axis, at, label=None, equal=False):
    refs = ReferenceArray()
    for p in planes:
        refs.Append(p.GetReference())
    if axis == "x":
        line = Line.CreateBound(XYZ(-10.0, at, 0.0), XYZ(10.0, at, 0.0))
    else:
        line = Line.CreateBound(XYZ(at, -10.0, 0.0), XYZ(at, 10.0, 0.0))
    d = fdoc.FamilyCreate.NewDimension(view, line, refs)
    if label is not None:
        d.FamilyLabel = label
    if equal:
        d.AreSegmentsEqual = True
    return d


def _vertical_faces(elem, view):
    opt = Options()
    opt.ComputeReferences = True
    opt.View = view
    out = []
    for g in elem.get_Geometry(opt):
        if isinstance(g, Solid) and g.Volume > 1e-9:
            for f in g.Faces:
                if isinstance(f, PlanarFace) and abs(f.FaceNormal.Z) < 1e-6:
                    out.append(f)
    return out


def _face_key(f):
    n, o = f.FaceNormal, f.Origin
    if abs(abs(n.X) - 1.0) < 1e-6:
        return "x", round(o.X, 6)
    if abs(abs(n.Y) - 1.0) < 1e-6:
        return "y", round(o.Y, 6)
    return None


def _lock_faces(fdoc, view, elem, planes_by_axis):
    keys = [k for k in (_face_key(f) for f in _vertical_faces(elem, view)) if k]
    for key in keys:
        axis, pos = key
        plane = None
        for rp, rp_pos in planes_by_axis[axis]:
            if abs(rp_pos - pos) < 1e-6:
                plane = rp
        if plane is None:
            continue
        face = None
        for f in _vertical_faces(elem, view):
            if _face_key(f) == key:
                face = f
        if face is None:
            continue
        al = fdoc.FamilyCreate.NewAlignment(view, plane.GetReference(), face.Reference)
        al.IsLocked = True
        fdoc.Regenerate()


def _build_param_box(fdoc, fm, P, sp, prim, subcat):
    """Parametric box (see 'pbox' above): locked faces, labelled dims, extrusion ends on parameters."""
    _k, mode, w, d, z0, z1, mat, w_name, d_name, start_name, end_name = prim
    view = _plan_view(fdoc)
    W, D = w * IN, d * IN
    cx = _center_plane(fdoc, "x")
    cy = _center_plane(fdoc, "y")
    left = _new_plane(fdoc, view, "Left", "x", -W / 2.0)
    right = _new_plane(fdoc, view, "Right", "x", W / 2.0)
    if mode == "wall":
        front = _new_plane(fdoc, view, "Front", "y", -D)
        y0, y1 = -D, 0.0
        yplanes = [(front, -D), (cy, 0.0)]
    else:
        front = _new_plane(fdoc, view, "Front", "y", -D / 2.0)
        back = _new_plane(fdoc, view, "Back", "y", D / 2.0)
        y0, y1 = -D / 2.0, D / 2.0
        yplanes = [(front, y0), (back, y1)]
    fdoc.Regenerate()
    _dim(fdoc, view, [left, right], "x", 2.0, label=P[w_name])
    _dim(fdoc, view, [left, cx, right], "x", 2.5, equal=True)
    if mode == "wall":
        _dim(fdoc, view, [front, cy], "y", 3.0, label=P[d_name])
    else:
        _dim(fdoc, view, [front, back], "y", 3.0, label=P[d_name])
        _dim(fdoc, view, [front, cy, back], "y", 3.5, equal=True)
    fdoc.Regenerate()
    ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_rect_loop(-W / 2.0, y0, W / 2.0, y1)), sp, (z1 - z0) * IN)
    _set_extrusion_range(ext, z0 * IN, z1 * IN)
    fdoc.Regenerate()
    _lock_faces(fdoc, view, ext, {"x": [(left, -W / 2.0), (right, W / 2.0)], "y": yplanes})
    if end_name:
        fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM),
                                                      P[end_name])
    if start_name:
        fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM),
                                                      P[start_name])
    ext.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, mat).Id)
    if subcat is not None:
        ext.Subcategory = subcat
    return ext


def build_family_document(app, spec, template_path=None):
    """Create the family document for `spec` (unsaved). Caller saves/loads/closes it."""
    from Autodesk.Revit.DB.Plumbing import PipeSystemType
    from Autodesk.Revit.DB.Mechanical import DuctSystemType
    from Autodesk.Revit.DB import ConnectorElement, ConnectorProfileType
    from Autodesk.Revit.DB.Electrical import ElectricalSystemType

    template_path = template_path or find_template(app)
    if not template_path:
        raise Exception("Generic Model family template not found under {0}".format(app.FamilyTemplatePath))
    fdoc = app.NewFamilyDocument(template_path)
    t = Transaction(fdoc, "Build " + spec.name)
    try:
        t.Start()
        fam = fdoc.OwnerFamily
        try:
            fam.FamilyCategory = Category.GetCategory(fdoc, BIC[spec.cat])
        except Exception:
            fam.FamilyCategory = Category.GetCategory(fdoc, BIC["specialty"])
        fdoc.Regenerate()

        subcat = None
        if spec.subcat:
            cats = fdoc.Settings.Categories
            parent = fam.FamilyCategory
            for sc in parent.SubCategories:
                if sc.Name == spec.subcat:
                    subcat = sc
            if subcat is None:
                subcat = cats.NewSubcategory(parent, spec.subcat)
                try:
                    subcat.LineColor = Color(40, 110, 200)
                except Exception:
                    pass

        fm = fdoc.FamilyManager
        if fm.CurrentType is None:
            fm.NewType(spec.name.replace("ODI - ", ""))
        P = {}
        for (name, kind, inst, _val, _f) in spec.params:
            P[name] = _add_param(fm, name, kind, inst)
        for (name, kind, inst, val, formula) in spec.params:
            if formula:
                continue
            _set_param_value(fm, P[name], kind, val)
        for (name, kind, inst, val, formula) in spec.params:
            if formula:
                fm.SetFormula(P[name], formula)
        for bip, val in ((BuiltInParameter.ALL_MODEL_DESCRIPTION, spec.desc),
                         (BuiltInParameter.ALL_MODEL_MANUFACTURER, GENERATED_MAKER)):
            try:
                p = fm.get_Parameter(bip)
                if p is not None:
                    fm.Set(p, val)
            except Exception:
                pass

        level = FilteredElementCollector(fdoc).OfClass(Level).FirstElement()
        sp_level = SketchPlane.Create(fdoc, level.GetPlaneReference())
        sp_x = SketchPlane.Create(fdoc, Plane.CreateByNormalAndOrigin(XYZ.BasisX, XYZ.Zero))

        made = []
        for prim in spec.prims:
            kind = prim[0]
            if kind == "pbox":
                made.append(_build_param_box(fdoc, fm, P, sp_level, prim, subcat))
                fdoc.Regenerate()
                continue
            if kind == "box":
                _k, x0, x1, y0, y1, z0, z1, mat, vis = prim
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_rect_loop(x0 * IN, y0 * IN, x1 * IN, y1 * IN)),
                                                     sp_level, (z1 - z0) * IN)
                _set_extrusion_range(ext, z0 * IN, z1 * IN)
            elif kind == "cylz":
                _k, cx, cy, r, z0, z1, mat, vis = prim
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(_circle_loop(XYZ(cx * IN, cy * IN, 0.0), r * IN,
                                                                                 XYZ.BasisX, XYZ.BasisY)),
                                                     sp_level, (z1 - z0) * IN)
                _set_extrusion_range(ext, z0 * IN, z1 * IN)
            else:
                _k, prof, start_p, end_p, mat = prim
                vis = None
                if prof[0] == "circle":
                    _c, cy, cz, r = prof
                    loop = _circle_loop(XYZ(0.0, cy * IN, cz * IN), r * IN, XYZ.BasisY, XYZ.BasisZ)
                else:
                    _c, y0, y1, z0, z1 = prof
                    pts = [XYZ(0.0, y0 * IN, z0 * IN), XYZ(0.0, y1 * IN, z0 * IN),
                           XYZ(0.0, y1 * IN, z1 * IN), XYZ(0.0, y0 * IN, z1 * IN)]
                    loop = CurveArray()
                    for i in range(4):
                        loop.Append(Line.CreateBound(pts[i], pts[(i + 1) % 4]))
                ext = fdoc.FamilyCreate.NewExtrusion(True, _profile(loop), sp_x, 1.0)
                fdoc.Regenerate()
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_END_PARAM), P[end_p])
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.EXTRUSION_START_PARAM), P[start_p])
            ext.get_Parameter(BuiltInParameter.MATERIAL_ID_PARAM).Set(_material(fdoc, mat).Id)
            if vis:
                fm.AssociateElementParameterToFamilyParameter(ext.get_Parameter(BuiltInParameter.IS_VISIBLE_PARAM), P[vis])
            if subcat is not None:
                ext.Subcategory = subcat
            made.append(ext)
        fdoc.Regenerate()

        for (system, dia, idx, normal) in spec.connectors:
            if dia is None and system != POWER:
                continue
            try:
                ref = _face_ref(fdoc, made[idx], normal)
                if ref is None:
                    continue
                if system == POWER:
                    ConnectorElement.CreateElectricalConnector(fdoc, ElectricalSystemType.PowerCircuit, ref)
                    continue
                if system in DUCT_SYSTEMS:
                    ce = ConnectorElement.CreateDuctConnector(fdoc, getattr(DuctSystemType, system),
                                                              ConnectorProfileType.Round, ref)
                else:
                    ce = ConnectorElement.CreatePipeConnector(fdoc, getattr(PipeSystemType, system), ref)
                p = ce.get_Parameter(BuiltInParameter.CONNECTOR_RADIUS)
                if p is not None and not p.IsReadOnly:
                    p.Set(dia * IN / 2.0)
                else:
                    p = ce.get_Parameter(BuiltInParameter.CONNECTOR_DIAMETER)
                    if p is not None and not p.IsReadOnly:
                        p.Set(dia * IN)
            except Exception:
                pass
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        fdoc.Close(False)
        raise
    return fdoc


# ---------------------------------------------------------------------------
# Load / ensure
# ---------------------------------------------------------------------------
class _OverwriteLoadOptions(IFamilyLoadOptions):
    def OnFamilyFound(self, familyInUse, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True

    def OnSharedFamilyFound(self, sharedFamily, familyInUse, source, overwriteParameterValues):
        overwriteParameterValues.Value = True
        return True


def find_family(doc, name):
    for f in FilteredElementCollector(doc).OfClass(Family):
        if f.Name == name:
            return f
    return None


def first_symbol(doc, family):
    if family is None:
        return None
    for sid in family.GetFamilySymbolIds():
        return doc.GetElement(sid)
    return None


def family_version(doc, family):
    sym = first_symbol(doc, family)
    p = sym.LookupParameter(VERSION_PARAM) if sym is not None else None
    return p.AsString() if p is not None else None


def is_generated(doc, family):
    """True for families this tool made (Manufacturer 'ODI Generic'). Anything else with the same
    name - a manufacturer family, or an ODI family whose Manufacturer you changed - is yours and is
    used as-is, never rebuilt or overwritten."""
    sym = first_symbol(doc, family)
    if sym is None:
        return False
    p = sym.get_Parameter(BuiltInParameter.ALL_MODEL_MANUFACTURER)
    return p is not None and (p.AsString() or "") == GENERATED_MAKER


def _status(doc, family):
    """'current' | 'stale' (older ODI-generated) | 'user'."""
    if not is_generated(doc, family):
        return "user"
    return "current" if family_version(doc, family) == FAMILY_VERSION else "stale"


def _remove_backups(folder, name):
    """Delete Revit's 'name.0001.rfa' backup copies left by overwriting a generated family."""
    import re
    pat = re.compile(re.escape(name) + r"\.\d{4}\.rfa$", re.I)
    try:
        for n in os.listdir(folder):
            if pat.match(n):
                try:
                    os.remove(os.path.join(folder, n))
                except Exception:
                    pass
    except Exception:
        pass


def _load_rfa(doc, rfa):
    t = Transaction(doc, "Load " + os.path.basename(rfa))
    t.Start()
    try:
        doc.LoadFamily(rfa, _OverwriteLoadOptions())
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()


def ensure_family(doc, app, resources_dir, spec, template_path=None):
    """Make sure the family named spec.name is in doc, doing as little as possible:

      1. already in the project      -> used as-is (no reload), unless it is an older ODI-generated version
      2. .rfa in _Resources          -> loaded once; a file you put there yourself is never overwritten
      3. otherwise                   -> generated, saved to _Resources, loaded
    Families you own (Manufacturer is not 'ODI Generic') are always used as-is. Returns (family, how).
    """
    fam = find_family(doc, spec.name)
    if fam is not None:
        st = _status(doc, fam)
        if st == "current":
            return fam, "loaded"
        if st == "user":
            return fam, "yours (project)"
    stale = fam is not None
    rfa = os.path.join(resources_dir, spec.name + ".rfa") if resources_dir else None
    if rfa and os.path.isfile(rfa):
        _load_rfa(doc, rfa)
        fam = find_family(doc, spec.name)
        if fam is not None:
            st = _status(doc, fam)
            if st == "user":
                return fam, "yours (_Resources)"
            if st == "current":
                return fam, ("updated from _Resources" if stale else "from _Resources")

    fdoc = build_family_document(app, spec, template_path)
    upd = u" (replaced older version)" if (stale or fam is not None) else u""
    how = "built" + upd
    try:
        if rfa:
            try:
                if not os.path.isdir(resources_dir):
                    os.makedirs(resources_dir)
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(rfa, opts)
                _remove_backups(resources_dir, spec.name)
                how = "built + saved to _Resources" + upd
            except Exception:
                how = "built (not saved)" + upd
        if os.path.splitext(fdoc.Title)[0] != spec.name:
            # Unsaved documents load as "FamilyNN" and would not replace an older loaded version:
            # save a temp copy under the real name first.
            try:
                import tempfile
                opts = SaveAsOptions()
                opts.OverwriteExistingFile = True
                fdoc.SaveAs(os.path.join(tempfile.gettempdir(), spec.name + ".rfa"), opts)
            except Exception:
                pass
        title = os.path.splitext(fdoc.Title)[0]
        fdoc.LoadFamily(doc, _OverwriteLoadOptions())
    finally:
        fdoc.Close(False)
    fam = find_family(doc, spec.name)
    if fam is None:
        fam = find_family(doc, title)
        if fam is not None:
            t = Transaction(doc, "Name " + spec.name)
            t.Start()
            fam.Name = spec.name
            t.Commit()
    if fam is None:
        raise Exception("{0} did not load".format(spec.name))
    return fam, how


def ensure_families(doc, app, resources_dir, names, progress=None):
    """Ensure every named family exists. Returns ({name: Family}, {name: how or error})."""
    specs = SPECS
    tpl = find_template(app)
    fams, notes = {}, {}
    for i, n in enumerate(names):
        if progress:
            progress(i, len(names), n)
        sp = specs.get(n)
        if sp is None:
            continue
        try:
            fams[n], notes[n] = ensure_family(doc, app, resources_dir, sp, tpl)
        except Exception as ex:
            notes[n] = "failed: {0}".format(ex)
    return fams, notes
