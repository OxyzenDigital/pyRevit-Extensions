# -*- coding: utf-8 -*-
"""Build or update a Walk-In Cooler assembly in the model as a movable Revit Group.

Insulated metal panel walls, curtain-wall glass display doors, 1/4" quarry tile floor (6"x6" pattern), insulated
ceiling, back-wall shelving, Camshelving behind the doors, vapor-tight and door lights, box-top outlets, occupancy
sensor, switch and power circuits. Driven by a viewmodel.WalkinCoolerViewModel; every entry point runs in Revit's
API context after bind(). (Revit / IronPython; moved here from the button's script.py.)
"""

from odishared import jsontext as json
import os
import math
import uuid
import hashlib
import traceback

import clr
clr.AddReference("System")
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    Color,
    CompoundStructure,
    CompoundStructureLayer,
    CurveLoop,
    ElementId,
    ElementIntersectsSolidFilter,
    ElementParameterFilter,
    ElementTransformUtils,
    GeometryCreationUtilities,
    EndCapCondition,
    FillGrid,
    FillPattern,
    FillPatternElement,
    FillPatternHostOrientation,
    FillPatternTarget,
    FilteredElementCollector,
    Floor,
    FloorType,
    Ceiling,
    CeilingType,
    FamilyPlacementType,
    FamilySymbol,
    Group,
    GroupType,
    Level,
    Line,
    Material,
    MaterialFunctionAssignment,
    OpeningWrappingCondition,
    ShellLayerType,
    Transaction,
    UV,
    Wall,
    WallKind,
    WallType,
    XYZ,
    ParameterFilterRuleFactory,
    ReferencePlane,
    ViewPlan,
    ViewType,
    Options,
    PlanarFace,
    Solid,
    GeometryInstance,
    View3D,
    IFailuresPreprocessor,
    FailureSeverity,
    FailureProcessingResult,
    ReferenceIntersector,
    FindReferenceTarget,
    ElementMulticategoryFilter,
)
from Autodesk.Revit.DB.Electrical import ElectricalSystem, ElectricalSystemType
from Autodesk.Revit.DB import StorageType
from Autodesk.Revit.DB.Structure import StructuralType
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import forms, HOST_APP

from odishared import params as PM
from odishared import placing
from odishared import units as U

from walkincooler import camshelving_family
from walkincooler import catalog as CAT
from walkincooler import device_family
from walkincooler import doorlight_family
from walkincooler import equipment_family
from walkincooler import arrange as AR
from walkincooler import layout as LY
from walkincooler import roomfit as RO
from walkincooler import shape as SH
from walkincooler import loadcalc as LC
from walkincooler.viewmodel import light_spacing as VM_light_spacing
from walkincooler.viewmodel import CatalogOption, CoolerAppViewModel, HINGE_SIDE_OPTIONS, compute_light_offsets, format_feet_inches, outlet_count

# The active document, bound by bind() at the start of every call made in Revit's API context: the window is
# modeless, so the document can change between calls.
doc = None
uidoc = None


def bind(resources_dir=None):
    """Point the builder at the active document (and the button's _Resources folder)."""
    global doc, uidoc, _RESOURCES_DIR
    doc = HOST_APP.doc
    uidoc = HOST_APP.uidoc
    if resources_dir:
        _RESOURCES_DIR = resources_dir
    return doc


def get_id_val(element_id):
    """Revit 2024+ safe integer ID value helper."""
    if element_id is None:
        return -1
    if hasattr(element_id, "Value"):
        return element_id.Value
    return element_id.IntegerValue


def get_element_name(elem):
    """Safely read an Element or ElementType name across Revit versions."""
    if elem is None:
        return ""
    try:
        p = elem.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if p and p.HasValue:
            return p.AsString() or ""
    except Exception:
        pass
    try:
        return elem.Name or ""
    except Exception:
        return ""


def get_active_level(active_view):
    """Determine the target Level from the active view or lowest model level."""
    if active_view is not None and hasattr(active_view, "GenLevel") and active_view.GenLevel is not None:
        return active_view.GenLevel
    levels = list(FilteredElementCollector(doc).OfClass(Level).ToElements())
    if not levels:
        return None
    levels.sort(key=lambda lv: lv.Elevation)
    return levels[0]


# =========================================================================
# Materials & Fill Patterns
# =========================================================================

def get_or_create_6in_tile_pattern():
    """Find or create a 6\" x 6\" (0.5' x 0.5') Model crosshatch FillPatternElement."""
    pattern_name = 'ODI - 6" Tile Grid'
    for fpe in FilteredElementCollector(doc).OfClass(FillPatternElement):
        if fpe.Name == pattern_name:
            return fpe.Id

    fp = FillPattern(pattern_name, FillPatternTarget.Model, FillPatternHostOrientation.ToHost)
    grid_h = FillGrid()
    grid_h.Angle = 0.0
    grid_h.Offset = 0.5
    grid_h.Origin = UV(0.0, 0.0)

    grid_v = FillGrid()
    grid_v.Angle = math.pi / 2.0
    grid_v.Offset = 0.5
    grid_v.Origin = UV(0.0, 0.0)

    grids = List[FillGrid]()
    grids.Add(grid_h)
    grids.Add(grid_v)
    fp.SetFillGrids(grids)

    fpe = FillPatternElement.Create(doc, fp)
    return fpe.Id


def get_or_create_material(name, rgb, surface_pattern_id=None):
    """Find or create a Revit Material with optional model surface pattern."""
    for mat in FilteredElementCollector(doc).OfClass(Material):
        if mat.Name == name:
            if surface_pattern_id is not None:
                try:
                    mat.SurfaceForegroundPatternId = surface_pattern_id
                except Exception:
                    pass
            return mat.Id

    mat_id = Material.Create(doc, name)
    mat = doc.GetElement(mat_id)
    if mat is not None:
        mat.Color = Color(rgb[0], rgb[1], rgb[2])
        if surface_pattern_id is not None:
            try:
                mat.SurfaceForegroundPatternId = surface_pattern_id
            except Exception:
                pass
    return mat_id


SKIN_FT = 0.1875 / 12.0          # 3/16" painted stainless steel skin on both sides of the insulation


def ensure_cooler_materials(finish=None):
    """(insulation, inside skin, tile, outside skin): the inside is white, the outside the chosen finish."""
    tile_pat_id = get_or_create_6in_tile_pattern()
    mat_insul = get_or_create_material("ODI - Rigid Insulation (Cooler Core)", (255, 240, 175))
    mat_white = get_or_create_material("ODI - Panel Skin, Painted Stainless Steel, White", (245, 245, 243))
    mat_tile = get_or_create_material('ODI - Quarry Tile 6"x6"', (165, 110, 95), surface_pattern_id=tile_pat_id)
    key = getattr(finish, "key", "white")
    mat_out = mat_white if key == "white" else get_or_create_material(
        "ODI - Panel Skin, Painted Stainless Steel, {0}".format(key.capitalize()), finish.rgb)
    return mat_insul, mat_white, mat_tile, mat_out


# =========================================================================
# Element Types (WallType, Curtain WallType, FloorType, CeilingType)
# =========================================================================

def _build_imp_compound_structure(thickness_ft, mat_insul_id, mat_metal_id, is_wall=True, mat_out_id=None):
    """Build 3-layer CompoundStructure: exterior skin + rigid core + interior skin (the nominal thickness overall)."""
    skin_t = SKIN_FT
    core_t = max(thickness_ft - (2.0 * skin_t), 0.1)

    layers = List[CompoundStructureLayer]()
    layers.Add(CompoundStructureLayer(skin_t, MaterialFunctionAssignment.Finish1, mat_out_id or mat_metal_id))
    layers.Add(CompoundStructureLayer(core_t, MaterialFunctionAssignment.Structure, mat_insul_id))
    layers.Add(CompoundStructureLayer(skin_t, MaterialFunctionAssignment.Finish2, mat_metal_id))

    cs = CompoundStructure.CreateSimpleCompoundStructure(layers)
    cs.SetNumberOfShellLayers(ShellLayerType.Exterior, 1)
    cs.SetNumberOfShellLayers(ShellLayerType.Interior, 1)
    cs.StructuralMaterialIndex = 1
    if not is_wall:
        cs.EndCap = EndCapCondition.NoEndCap
        cs.OpeningWrapping = getattr(OpeningWrappingCondition, "None")
    return cs


def get_or_create_insulation_wall_type(thickness_in, thickness_ft, mat_insul_id, mat_metal_id, mat_out_id=None,
                                       finish="White"):
    """Find or create the insulated metal panel WallType."""
    target_name = 'ODI - Walkin Cooler Panel {0:.0f}" - {1} outside'.format(thickness_in, finish)
    basic_base = None
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        if get_element_name(wt) == target_name:
            return wt
        if wt.Kind == WallKind.Basic and basic_base is None:
            basic_base = wt

    if basic_base is None:
        raise RuntimeError("No Basic WallType found in project to duplicate.")

    new_wt = basic_base.Duplicate(target_name)
    cs = _build_imp_compound_structure(thickness_ft, mat_insul_id, mat_metal_id, mat_out_id=mat_out_id)
    new_wt.SetCompoundStructure(cs)
    return new_wt


_RESOURCES_DIR = None   # set by bind(): Coolers.pulldown/_Resources


def _find_symbol_by_family(fam_name, type_name=None):
    """Find an already-loaded FamilySymbol matching fam_name (and optional type_name)."""
    fam = camshelving_family.find_family_named(doc, fam_name)
    if fam is None:
        return None
    for sid in sorted(fam.GetFamilySymbolIds(), key=get_id_val):
        sym = doc.GetElement(sid)
        if type_name is None or get_element_name(sym) == type_name:
            return sym
    return None


# Families in _Resources the window offers before they are loaded: (family, types, or None for the types in the file).
# Only the ones a design uses are loaded, when it is placed (load_needed_families): some take many seconds.
BACK_SHELF_FAMILY = "EGL_Open_Wire_Shelving"
RESOURCE_LIGHTS = (("WTZ-Linear-Vapor-Tight", ("WTZ2-2L-U-50-SACL", "WTZ4-4L-U-50-SACL")),
                   ("Lighting_Indoor_RAB-Lighting_FA-Strip-Light_C-STRIP-RV23", ("CS4 - 3500K - 36W",)))
ENTRY_DOOR_TYPE = '36" x 78" Cooler, Jamb Frame'
RESOURCE_SIDE_DOORS = (("Walk_in_Door-ELT_Custom_Coolers-Single_Swing-Left_Hinge", (ENTRY_DOOR_TYPE,)),
                       ("Walk_in_Door-ELT_Custom_Coolers-Single_Swing-Right_Hinge", (ENTRY_DOOR_TYPE,)))
RESOURCE_DISPLAY_DOORS = (("Door CW - Single - Cooler Door", None),)


def _resource_path(fam_name):
    """The family's file in _Resources or a folder in it, or None."""
    for root, _dirs, files in os.walk(_RESOURCES_DIR or ""):
        if fam_name + ".rfa" in files:
            return os.path.join(root, fam_name + ".rfa")
    return None


def _load_resource(fam_name, type_name=None):
    """The FamilySymbol, loaded from _Resources when the project does not have it, or None. Inside a transaction.
    A family with a type catalog (.txt) loads only the type asked for, any other all its types."""
    sym = _find_symbol_by_family(fam_name, type_name)
    path = _resource_path(fam_name) if sym is None else None
    if path:
        try:
            catalog = type_name is not None and os.path.isfile(os.path.splitext(path)[0] + ".txt")
            if not (catalog and doc.LoadFamilySymbol(path, type_name)):
                doc.LoadFamily(path)
        except Exception:
            pass
        sym = _find_symbol_by_family(fam_name, type_name) or _find_symbol_by_family(fam_name)
    return sym


def load_needed_families(vm):
    """Load the _Resources families this design uses and the project does not have. Opens its own transaction."""
    opts = [vm.SelectedDisplayDoorFamily]
    if vm.SelectedSideDoor is not None and vm.SelectedSideDoor.wall in ("Left", "Right"):
        opts.append(vm.SelectedSideDoorFamily)
    if vm.AddLights:
        opts.append(vm.SelectedLightingFamily)
    if vm.AddDoorLights:
        opts.append(vm.SelectedDoorLightingFamily)
    opts = [o for o in opts if o is not None and getattr(o, "resource", None)
            and (o.symbol_id is None or doc.GetElement(o.symbol_id) is None)]          # gone again after an undo
    shelf = vm.AddBackShelving and _find_symbol_by_family(BACK_SHELF_FAMILY) is None
    if not opts and not shelf:
        return
    with Transaction(doc, "Load Walk-In Cooler Families") as t:
        t.Start()
        for o in opts:
            sym = _load_resource(*o.resource)
            if sym is not None:
                o.symbol_id, o.Label = sym.Id, _symbol_label(sym)      # the label a later Update reads back
                if o is vm.SelectedLightingFamily and vm.AddLights:
                    for k, v in light_data(sym).items():
                        setattr(o, k, v)
        if shelf:
            _load_resource(BACK_SHELF_FAMILY)
        t.Commit()


def ensure_cooler_door_panel_symbol():
    """Find or load 'Door CW - Single - Cooler Door.rfa' from _Resources and return its FamilySymbol Id."""
    sym = _load_resource(RESOURCE_DISPLAY_DOORS[0][0])
    return sym.Id if sym is not None else None


DEFAULT_MULLION_WIDTH_FT = 2.5 / 12.0  # Revit's default 2.5" x 5" rectangular mullion


def _cooler_door_type_name(door_width_ft, door_height_ft):
    # "ODI -" prefix: v2 types use manually placed grid lines (vertical layout None),
    # so they must not reuse the older Fixed-Distance 'Cooler Doors - W x H' types,
    # which existing coolers in a model still depend on.
    # "Frame": the type has the door frame's own mullions and the vendor's opening size (doors x spacing); the
    # types without it have Revit's 2.5" mullions on a spacing of the door width, and older coolers keep them.
    # A vendor added to door_frames.json has its own types (its type_suffix), so two vendors' frames never mix.
    return u'ODI - Cooler Doors {0:.0f}" x {1:.0f}" Frame{2}'.format(
        door_width_ft * 12.0 - CAT.DOOR_GAP_IN, door_height_ft * 12.0 - CAT.DOOR_HEAD_SILL_IN,
        (u" " + CAT.DOOR_FRAME.type_suffix) if CAT.DOOR_FRAME.type_suffix else u"")


def _find_cooler_door_type(door_width_ft, door_height_ft):
    """Return (existing_target_type, base_type_to_duplicate) for the cooler door curtain wall."""
    target_name = _cooler_door_type_name(door_width_ft, door_height_ft)
    preferred_base = None
    fallback_curtain = None
    for wt in FilteredElementCollector(doc).OfClass(WallType):
        if wt.Kind != WallKind.Curtain:
            continue
        name = get_element_name(wt)
        if name == target_name:
            return wt, None
        name_lower = name.lower()
        if "storefront" in name_lower or "cooler" in name_lower:
            preferred_base = wt
        elif fallback_curtain is None:
            fallback_curtain = wt
    return None, (preferred_base or fallback_curtain)


def _mullion_type_width(mullion_type_id):
    """Total face width (side 1 + side 2) of a mullion type, in feet; None if unknown."""
    if mullion_type_id is None or mullion_type_id == ElementId.InvalidElementId:
        return 0.0  # no mullion assigned
    mt = doc.GetElement(mullion_type_id)
    if mt is None:
        return None
    total = 0.0
    found = False
    for bip_name in ("RECT_MULLION_WIDTH1", "RECT_MULLION_WIDTH2"):
        bip = getattr(BuiltInParameter, bip_name, None)
        p = mt.get_Parameter(bip) if bip is not None else None
        if p and p.HasValue:
            total += p.AsDouble()
            found = True
    if not found:
        # Circular / other profiles: fall back to a "Radius" or "Width" lookup
        for nm in ("Radius", "Width"):
            p = mt.LookupParameter(nm)
            if p and p.HasValue:
                return p.AsDouble() * (2.0 if nm == "Radius" else 1.0)
        return None
    return total


DEFAULT_MULLION_DEPTH_FT = 5.0 / 12.0


def _door_mullion_depth(curtain_type):
    """Depth (thickness through the wall) of the interior vertical mullion, in feet."""
    try:
        p = curtain_type.get_Parameter(BuiltInParameter.AUTO_MULLION_INTERIOR_VERT)
        mt = doc.GetElement(p.AsElementId()) if p is not None else None
        bip = getattr(BuiltInParameter, "RECT_MULLION_THICK", None)
        q = mt.get_Parameter(bip) if (mt is not None and bip is not None) else None
        if q is not None and q.HasValue and q.AsDouble() > 0.01:
            return q.AsDouble()
    except Exception:
        pass
    return DEFAULT_MULLION_DEPTH_FT


def _solid_z_extents(inst):
    """(min_z, max_z) of an instance's visible solid geometry; falls back to its bounding box.

    Lighting families often carry photometric/emitter boxes that inflate the
    BoundingBox, so the real solids are measured first.
    """
    zs = []
    try:
        opt = Options()
        opt.IncludeNonVisibleObjects = False
        stack = list(inst.get_Geometry(opt) or [])
        while stack:
            g = stack.pop()
            if isinstance(g, GeometryInstance):
                stack.extend(list(g.GetInstanceGeometry()))
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                b = g.GetBoundingBox()
                tr = b.Transform
                for p in (b.Min, b.Max, XYZ(b.Min.X, b.Min.Y, b.Max.Z), XYZ(b.Max.X, b.Max.Y, b.Min.Z)):
                    zs.append(tr.OfPoint(p).Z)
    except Exception:
        zs = []
    if not zs:
        bb = inst.get_BoundingBox(None)
        if bb is None:
            return None
        return bb.Min.Z, bb.Max.Z
    return min(zs), max(zs)


def _solid_v_max(inst, frame):
    """Deepest point (largest v, into the box) of an instance's solid geometry, or None."""
    vs = []
    try:
        opt = Options()
        opt.IncludeNonVisibleObjects = False
        stack = list(inst.get_Geometry(opt) or [])
        while stack:
            g = stack.pop()
            if isinstance(g, GeometryInstance):
                stack.extend(list(g.GetInstanceGeometry()))
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                for edge in g.Edges:
                    for pt in edge.Tessellate():
                        vs.append((pt - frame.origin).DotProduct(frame.back_vec))
    except Exception:
        vs = []
    return max(vs) if vs else None


def _fit_vertical_light(inst, top_z, floor_z):
    """Move a vertical door light so its top sits at the door head (top_z), never below floor_z.

    Measured from the placed geometry, so it holds whatever the fixture length or
    where the family's insertion point is (e.g. after editing the family to 6').
    If the light is taller than the door, the bottom is kept at the floor instead.
    """
    doc.Regenerate()
    ext = _solid_z_extents(inst)
    if ext is None:
        return
    z_min, z_max = ext
    dz = top_z - z_max
    if z_min + dz < floor_z:
        dz = floor_z - z_min
    if abs(dz) > 1e-4:
        try:
            ElementTransformUtils.MoveElement(doc, inst.Id, XYZ(0.0, 0.0, dz))
        except Exception:
            pass


def door_light_plane_name(cooler_id, wing=0):
    return "ODI Cooler {0} - Door Lights{1}".format(cooler_id, " 2" if wing else "")


def _reference_plane_view():
    """A view that can host a new ReferencePlane (active view, else any non-template plan)."""
    av = doc.ActiveView
    if av is not None and av.ViewType in (
        ViewType.FloorPlan, ViewType.CeilingPlan, ViewType.EngineeringPlan, ViewType.ThreeD,
        ViewType.Section, ViewType.Elevation,
    ):
        return av
    for v in FilteredElementCollector(doc).OfClass(ViewPlan):
        if not v.IsTemplate:
            return v
    return av


def _create_door_light_plane(frame, u_start, u_end, v, z0, cooler_id, wing=0):
    """Vertical ReferencePlane parallel to the door bank at depth v, normal facing into the cooler."""
    p_a = frame.to_world(u_end, v, z0)
    p_b = frame.to_world(u_start, v, z0)
    rp = doc.Create.NewReferencePlane(p_a, p_b, XYZ.BasisZ, _reference_plane_view())
    try:
        if rp.Normal.DotProduct(frame.back_vec) < 0.0:
            rp.Flip()
    except Exception:
        pass
    try:
        rp.Name = door_light_plane_name(cooler_id, wing)
    except Exception:
        pass
    return rp


def get_door_frame_mullions(curtain_type):
    """Return (border1_ft, border2_ft, interior_ft) vertical mullion widths of a curtain WallType."""
    widths = []
    for bip in (
        BuiltInParameter.AUTO_MULLION_BORDER1_VERT,
        BuiltInParameter.AUTO_MULLION_BORDER2_VERT,
        BuiltInParameter.AUTO_MULLION_INTERIOR_VERT,
    ):
        w = None
        if curtain_type is not None:
            p = curtain_type.get_Parameter(bip)
            if p is not None and p.HasValue:
                w = _mullion_type_width(p.AsElementId())
        widths.append(DEFAULT_MULLION_WIDTH_FT if w is None else w)
    return tuple(widths)


def frame_extra_ft(mullions):
    """Extra curtain wall length beyond (doors x door width) so every door panel is equal.

    Border mullions sit fully inside the wall ends while interior mullions are
    centred on their grid lines, so each panel = door_w - interior and the wall
    must be n*door_w + border1 + border2 - interior.
    """
    b1, b2, m = mullions
    return max(0.0, b1 + b2 - m)


def estimate_door_frame_mullions(door_width_ft, door_height_ft):
    """Mullion widths the cooler door type will have (read-only lookup, before any transaction)."""
    existing, _base = _find_cooler_door_type(door_width_ft, door_height_ft)
    if existing is not None:
        return get_door_frame_mullions(existing)
    return (CAT.DOOR_JAMB_IN / 12.0, CAT.DOOR_JAMB_IN / 12.0, CAT.DOOR_MULLION_IN / 12.0)     # as it will be made


def _frame_mullion_type(base_type, name, width_ft):
    """Rectangular mullion type `name`, width_ft wide: found, or duplicated from the base curtain type's own."""
    from Autodesk.Revit.DB import MullionType
    src = None
    for mt in FilteredElementCollector(doc).OfClass(MullionType):
        if get_element_name(mt) == name:
            return mt
        if src is None and mt.get_Parameter(BuiltInParameter.RECT_MULLION_WIDTH1) is not None:
            src = mt
    p = base_type.get_Parameter(BuiltInParameter.AUTO_MULLION_INTERIOR_VERT) if base_type is not None else None
    own = doc.GetElement(p.AsElementId()) if p is not None else None
    if own is not None and own.get_Parameter(BuiltInParameter.RECT_MULLION_WIDTH1) is not None:
        src = own
    if src is None:
        return None
    mt = src.Duplicate(name)
    for bip in (BuiltInParameter.RECT_MULLION_WIDTH1, BuiltInParameter.RECT_MULLION_WIDTH2):
        mt.get_Parameter(bip).Set(0.5 * width_ft)
    return mt


def _set_frame_mullions(curtain_type):
    """The door frame's mullions on a new cooler door type. Returns True when all were set."""
    mull = _frame_mullion_type(curtain_type, u"ODI - Cooler Door Mullion", CAT.DOOR_MULLION_IN / 12.0)
    jamb = _frame_mullion_type(curtain_type, u"ODI - Cooler Door Jamb", CAT.DOOR_JAMB_IN / 12.0)
    if mull is None or jamb is None:
        return False
    ok = True
    for bip, mt in ((BuiltInParameter.AUTO_MULLION_INTERIOR_VERT, mull), (BuiltInParameter.AUTO_MULLION_BORDER1_VERT, jamb),
                    (BuiltInParameter.AUTO_MULLION_BORDER2_VERT, jamb), (BuiltInParameter.AUTO_MULLION_BORDER1_HORIZ, jamb),
                    (BuiltInParameter.AUTO_MULLION_BORDER2_HORIZ, jamb)):
        p = curtain_type.get_Parameter(bip)
        if p is None or p.IsReadOnly:
            ok = False
            continue
        p.Set(mt.Id)
    return ok


def _embed(curtain_wall, host):
    """Cut the display-door curtain wall into the front panel wall, so both move as one wall."""
    doc.Regenerate()
    p = curtain_wall.WallType.get_Parameter(BuiltInParameter.ALLOW_AUTO_EMBED)
    return bool(p is not None and p.AsInteger() == 1)


def get_or_create_cooler_door_type(door_width_ft, door_height_ft, door_panel_symbol_id=None):
    """Find or create Curtain WallType configured for cooler display doors."""
    target_name = _cooler_door_type_name(door_width_ft, door_height_ft)
    target_type, base_type = _find_cooler_door_type(door_width_ft, door_height_ft)
    if target_type is None:
        if base_type is None:
            raise RuntimeError("No Curtain WallType found in project to duplicate for cooler doors.")
        target_type = base_type.Duplicate(target_name)
        _set_frame_mullions(target_type)

    # Assign the loaded Cooler Door Curtain Panel family
    if door_panel_symbol_id is not None:
        p_panel = target_type.get_Parameter(BuiltInParameter.AUTO_PANEL_WALL)
        if p_panel and not p_panel.IsReadOnly:
            p_panel.Set(door_panel_symbol_id)

    p_embed = target_type.get_Parameter(BuiltInParameter.ALLOW_AUTO_EMBED)      # sits in the front panel wall
    if p_embed and not p_embed.IsReadOnly:
        p_embed.Set(1)

    # No automatic grid layout: vertical grid lines are placed explicitly by
    # _layout_door_grid() so every door panel comes out equal (Revit's Fixed
    # Distance + "Adjust for Mullion Size" short-changes the last panel).
    # Spacing values are still recorded on the type for reference/prefill.
    p_lv = target_type.get_Parameter(BuiltInParameter.SPACING_LAYOUT_VERT)
    if p_lv and not p_lv.IsReadOnly:
        p_lv.Set(0)  # None
    p_sv = target_type.get_Parameter(BuiltInParameter.SPACING_LENGTH_VERT)
    if p_sv and not p_sv.IsReadOnly:
        p_sv.Set(door_width_ft)

    p_lh = target_type.get_Parameter(BuiltInParameter.SPACING_LAYOUT_HORIZ)
    if p_lh and not p_lh.IsReadOnly:
        p_lh.Set(0)  # None (one panel full door height)
    p_sh = target_type.get_Parameter(BuiltInParameter.SPACING_LENGTH_HORIZ)
    if p_sh and not p_sh.IsReadOnly:
        p_sh.Set(door_height_ft)

    return target_type


def _layout_door_grid(door_wall, door_n, door_w, mullions, wing=None):
    """Add (door_n - 1) vertical grid lines so all door panels are equal width.

    Grid line k (measured from the wall's start) sits at
    border_start + k * door_w - interior / 2, giving panels of door_w - interior.
    """
    b_start, _b_end, m = mullions
    grid = door_wall.CurtainGrid
    if grid is None or door_n < 2:
        return 0
    crv = door_wall.Location.Curve
    start = crv.GetEndPoint(0)
    direction = crv.Direction
    z_mid = 0.5 * (door_wall.get_Parameter(BuiltInParameter.WALL_USER_HEIGHT_PARAM).AsDouble())
    added = 0
    for k in range(1, door_n):
        u = b_start + (wing.door_off(k, door_w) if wing is not None else k * door_w) - (0.5 * m)
        pt = XYZ(start.X + direction.X * u, start.Y + direction.Y * u, start.Z + z_mid)
        try:
            grid.AddGridLine(False, pt, False)
            added += 1
        except Exception:
            pass
    return added


def _caster_type(sym):
    """The shelving type on casters: the unit behind the access door rolls out of the way."""
    name = get_element_name(sym) + u" on casters"
    fam = sym.Family
    for sid in fam.GetFamilySymbolIds():
        s = doc.GetElement(sid)
        if get_element_name(s) == name:
            return s
    s = sym.Duplicate(name)
    p = s.get_Parameter(BuiltInParameter.ALL_MODEL_DESCRIPTION)
    if p is not None and not p.IsReadOnly:
        p.Set((p.AsString() or u"") + u", mobile on 5 in casters (two locking): rolls clear of the 36 in access door")
    if not s.IsActive:
        s.Activate()
    return s


def get_or_create_box_floor_type(frozen, insulated, panel_in, mat_tile_id, mat_insul_id, mat_metal_id):
    """Floor of the box: a freezer always has insulated floor panels (steel skin on top); a cooler always has 6" red
    quarry tile, on insulated floor panels when chosen. The panels are set into the slab."""
    if not frozen and not insulated:
        return get_or_create_tile_floor_type(mat_tile_id)
    target_name = ('ODI - Walkin Freezer Insulated Floor {0:.0f}"' if frozen else
                   'ODI - Walkin Cooler Tile on Insulated Floor {0:.0f}"').format(panel_in)
    base_floor = None
    for ft in FilteredElementCollector(doc).OfClass(FloorType):
        if get_element_name(ft) == target_name:
            return ft
        if base_floor is None and not getattr(ft, "IsFoundationSlab", False):
            base_floor = ft
    if base_floor is None:
        raise RuntimeError("No FloorType found in project to duplicate.")
    new_ft = base_floor.Duplicate(target_name)
    layers = List[CompoundStructureLayer]()
    top = CompoundStructureLayer(SKIN_FT, MaterialFunctionAssignment.Finish1, mat_metal_id) if frozen else \
        CompoundStructureLayer(0.25 / 12.0, MaterialFunctionAssignment.Finish1, mat_tile_id)
    layers.Add(top)
    layers.Add(CompoundStructureLayer(panel_in / 12.0 - 2.0 * SKIN_FT, MaterialFunctionAssignment.Structure, mat_insul_id))
    layers.Add(CompoundStructureLayer(SKIN_FT, MaterialFunctionAssignment.Finish2, mat_metal_id))
    cs = CompoundStructure.CreateSimpleCompoundStructure(layers)
    cs.SetNumberOfShellLayers(ShellLayerType.Exterior, 1)
    cs.SetNumberOfShellLayers(ShellLayerType.Interior, 1)
    cs.StructuralMaterialIndex = 1
    cs.EndCap = EndCapCondition.NoEndCap
    cs.OpeningWrapping = getattr(OpeningWrappingCondition, "None")
    new_ft.SetCompoundStructure(cs)
    return new_ft


def get_or_create_tile_floor_type(mat_tile_id):
    """Find or create 1/4\" Quarry Tile FloorType with 6\"x6\" surface pattern."""
    target_name = 'ODI - Walkin Cooler Tile Floor 1/4"'
    base_floor = None
    for ft in FilteredElementCollector(doc).OfClass(FloorType):
        if get_element_name(ft) == target_name:
            return ft
        if base_floor is None:
            # Prefer a non-foundation floor type
            if not getattr(ft, "IsFoundationSlab", False):
                base_floor = ft

    if base_floor is None:
        raise RuntimeError("No FloorType found in project to duplicate.")

    new_ft = base_floor.Duplicate(target_name)
    tile_t = 0.25 / 12.0  # 1/4"
    layers = List[CompoundStructureLayer]()
    layers.Add(CompoundStructureLayer(tile_t, MaterialFunctionAssignment.Structure, mat_tile_id))
    cs = new_ft.GetCompoundStructure()
    if cs is None:
        cs = CompoundStructure.CreateSimpleCompoundStructure(layers)
    else:
        cs.SetLayers(layers)
    cs.SetNumberOfShellLayers(ShellLayerType.Exterior, 0)
    cs.SetNumberOfShellLayers(ShellLayerType.Interior, 0)
    cs.StructuralMaterialIndex = 0
    cs.EndCap = EndCapCondition.NoEndCap
    cs.OpeningWrapping = getattr(OpeningWrappingCondition, "None")
    new_ft.SetCompoundStructure(cs)
    return new_ft


def get_or_create_insulation_ceiling_type(thickness_in, thickness_ft, mat_insul_id, mat_metal_id):
    """Find or create insulated metal panel CeilingType."""
    target_name = 'ODI - Walkin Cooler Ceiling Panel {0:.0f}"'.format(thickness_in)
    base_ceil = None
    for ct in FilteredElementCollector(doc).OfClass(CeilingType):
        if get_element_name(ct) == target_name:
            return ct
        if base_ceil is None:
            base_ceil = ct

    if base_ceil is None:
        return None

    new_ct = base_ceil.Duplicate(target_name)
    try:
        cs = _build_imp_compound_structure(thickness_ft, mat_insul_id, mat_metal_id, is_wall=False)
        new_ct.SetCompoundStructure(cs)
    except Exception:
        # Some basic ceiling types (e.g. legacy generic) may not support compound layers cleanly
        pass
    return new_ct


# =========================================================================
# Geometry & Placement Helpers
# =========================================================================

class CoolerFrame(object):
    """Local (u, v, z) coordinate frame supporting arbitrary rotation of the cooler assembly."""

    def __init__(self, origin, right_vec=None, back_vec=None):
        self.origin = origin
        rv = right_vec if right_vec is not None else XYZ(1.0, 0.0, 0.0)
        bv = back_vec if back_vec is not None else XYZ(0.0, 1.0, 0.0)
        self.right_vec = XYZ(rv.X, rv.Y, 0.0).Normalize()
        self.back_vec = XYZ(bv.X, bv.Y, 0.0).Normalize()
        self.outward_vec = XYZ(-self.back_vec.X, -self.back_vec.Y, 0.0).Normalize()
        self.rot_angle = math.atan2(self.right_vec.Y, self.right_vec.X)

    def to_world(self, u, v, z_val=None):
        z = self.origin.Z if z_val is None else z_val
        return XYZ(
            self.origin.X + (self.right_vec.X * u) + (self.back_vec.X * v),
            self.origin.Y + (self.right_vec.Y * u) + (self.back_vec.Y * v),
            z,
        )

    def rotate_instance(self, inst, world_pt, extra_angle=0.0):
        angle = self.rot_angle + extra_angle
        if abs(angle) > 1e-6:
            try:
                axis = Line.CreateBound(world_pt, XYZ(world_pt.X, world_pt.Y, world_pt.Z + 10.0))
                ElementTransformUtils.RotateElement(doc, inst.Id, axis, angle)
            except Exception:
                pass

    def vec(self, d):
        """World direction of (u, v)."""
        return XYZ(self.right_vec.X * d[0] + self.back_vec.X * d[1], self.right_vec.Y * d[0] + self.back_vec.Y * d[1], 0.0)

    def wing(self, w):
        """The frame of shape.Wing w: its own left-front corner, along its doors, toward its back."""
        if w.corner is None or w.i == 0:
            return self
        return CoolerFrame(self.to_world(*w.o), self.vec(w.A), self.vec(w.B))

    def make_curveloop(self, pts, z_val):
        ps = [self.to_world(u, v, z_val) for u, v in pts]
        loop = CurveLoop()
        for a, b in zip(ps, ps[1:] + ps[:1]):
            loop.Append(Line.CreateBound(a, b))
        return loop

    def make_rect_curveloop(self, u_min, v_min, u_max, v_max, z_val):
        p0 = self.to_world(u_min, v_min, z_val)
        p1 = self.to_world(u_max, v_min, z_val)
        p2 = self.to_world(u_max, v_max, z_val)
        p3 = self.to_world(u_min, v_max, z_val)
        loop = CurveLoop()
        loop.Append(Line.CreateBound(p0, p1))
        loop.Append(Line.CreateBound(p1, p2))
        loop.Append(Line.CreateBound(p2, p3))
        loop.Append(Line.CreateBound(p3, p0))
        return loop


def _tag_element(elem, cooler_id, role, sig=None, wing=0):
    """Embed cooler ID, role and (optional) build signature into ALL_MODEL_INSTANCE_COMMENTS.

    The signature is a short hash of the inputs that produced the element: on Update, an element whose
    signature still matches is kept as it is (so its circuits are never touched)."""
    if elem is None:
        return
    try:
        p = elem.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if p and not p.IsReadOnly:
            txt = "ODI_COOLER_ID={0}|ROLE={1}".format(cooler_id, role)
            if wing:
                txt += "|WING={0}".format(wing + 1)
            if sig:
                txt += "|SIG={0}".format(sig)
            p.Set(txt)
    except Exception:
        pass
    PM.stamp_unit(elem, unit_id(cooler_id), _unit_names.get(cooler_id))


_unit_names = {}        # cooler id -> the unit's name, for the parts tagged in this session


def unit_id(cooler_id):
    """Value of ODI Unit ID on every part of the cooler."""
    return u"WIC-{0}".format(cooler_id)


def unit_name(vm, cooler_id):
    return u"Walk-In {0} {1}".format(u"Freezer" if vm.SelectedBoxType.key == "freezer" else u"Cooler", cooler_id)


def ensure_unit_params():
    """The ODI Unit parameters on the project's categories (its own transaction when none is open)."""
    try:
        PM.ensure_unit_params(doc, HOST_APP.app)
        PM.ensure_item_params(doc, HOST_APP.app)
    except Exception:
        pass


# ---------------------------------------------------------------------------------------------------------------------
# What the user moved, and what is missing. Every movable part carries where the layout put it (ODI Item Offset, inches
# from the box's front-left corner). A part found somewhere else was moved by the user: Update puts its replacement
# back there while that place is still in the box. The numbers of parts built are stored with the design, so a part
# that was deleted shows as missing and Update makes it again.
# ---------------------------------------------------------------------------------------------------------------------
MOVABLE = ("EVAP", "CEIL_LIGHT", "OCC_SENSOR", "SHELVING", "DOOR_SHELF", "DOOR_OUTLET", "SWITCH", "THERMOMETER",
           "ALARM", "BUTTON", "RELIEF_PORT", "EMERGENCY_LIGHT")
COUNTED = MOVABLE + ("COND_UNIT", "DOOR_LIGHT", "SIDE_DOOR")
ROLE_NAMES = {"EVAP": u"unit cooler", "CEIL_LIGHT": u"ceiling light", "OCC_SENSOR": u"occupancy sensor",
              "SHELVING": u"wire shelving unit", "DOOR_SHELF": u"shelving unit behind the doors",
              "DOOR_OUTLET": u"box-top outlet", "SWITCH": u"light switch", "THERMOMETER": u"thermometer", "COND_UNIT": u"condensing unit",
              "DOOR_LIGHT": u"door light", "SIDE_DOOR": u"entry door", "ALARM": u"temperature alarm",
              "BUTTON": u"alarm button", "RELIEF_PORT": u"pressure-relief port", "EMERGENCY_LIGHT": u"emergency light"}


def _spot(el):
    loc = getattr(el.Location, "Point", None) if el.Location is not None else None
    return loc if loc is not None else _plan_point(el)


def _facing(el):
    try:
        fo = el.FacingOrientation
        return math.atan2(fo.Y, fo.X)
    except Exception:
        return None


def _local(p, frame):
    rel = p - frame.origin
    return rel.DotProduct(frame.right_vec), rel.DotProduct(frame.back_vec)


def _stamp_spot(el, frame):
    p = _spot(el)
    if p is not None:
        u, v = _local(p, frame)
        PM.set_value(el, PM.ITEM_OFFSET, u"{0:.2f}, {1:.2f}, 0, 0".format(u * 12.0, v * 12.0))


def _stamped(el):
    try:
        parts = [float(x) for x in (PM.get_text(el, PM.ITEM_OFFSET) or u"").split(u",")]
        return parts[0] / 12.0, parts[1] / 12.0
    except Exception:
        return None


def moved_items(members, frame):
    """[{role, wing, gen, at, facing}] of the parts the user moved away from where the layout put them."""
    out = []
    for el in members:
        role = _parse_cooler_tag(el)[1]
        st, p = (_stamped(el), _spot(el)) if role in MOVABLE else (None, None)
        if st is None or p is None:
            continue
        u, v = _local(p, frame)
        if math.hypot(u - st[0], v - st[1]) > RELOCATION_TOL_FT:
            out.append({"role": role, "wing": wing_of(el), "gen": st, "at": XYZ(p.X, p.Y, p.Z), "facing": _facing(el)})
    return out


def restore_moves(moves, new_els, frame, plan):
    """Move the rebuilt parts back to where the user had them, while that is still in the box. Returns how many."""
    pool, n = {}, 0
    for el in new_els:
        st = _stamped(el)
        if st is not None:
            pool.setdefault((_parse_cooler_tag(el)[1], wing_of(el)), []).append((el, st))
    for m in moves:
        cands = pool.get((m["role"], m["wing"])) or []
        if not cands or not plan.holds(*_local(m["at"], frame)):
            continue
        pick = min(cands, key=lambda c: math.hypot(c[1][0] - m["gen"][0], c[1][1] - m["gen"][1]))
        cands.remove(pick)
        el, p = pick[0], _spot(pick[0])
        try:
            ElementTransformUtils.MoveElement(doc, el.Id, XYZ(m["at"].X - p.X, m["at"].Y - p.Y, 0.0))
            a0, a1 = _facing(el), m["facing"]
            if a0 is not None and a1 is not None and abs(math.sin(0.5 * (a1 - a0))) > 1e-3:
                axis = Line.CreateBound(m["at"], XYZ(m["at"].X, m["at"].Y, m["at"].Z + 10.0))
                ElementTransformUtils.RotateElement(doc, el.Id, axis, a1 - a0)
            n += 1
        except Exception:
            pass
    return n


def role_counts(ids):
    out = {}
    for i in ids:
        el = doc.GetElement(i)
        role = _parse_cooler_tag(el)[1] if el is not None else None
        if role in COUNTED:
            out[role] = out.get(role, 0) + 1
    return out


def built_counts(existing_ctx):
    """{role: number} the tool built for this cooler, as stored with its design ({} for one placed before this)."""
    try:
        return dict(json.loads(read_design(existing_ctx) or "{}").get("Built") or {})
    except Exception:
        return {}


def missing_items(existing_ctx):
    """[(role, in the model, built)] of the parts that were deleted since the cooler was built."""
    want = built_counts(existing_ctx)
    have = role_counts(list(existing_ctx["delete_ids"]) + list(existing_ctx["extra_ids"]))
    return [(r, have.get(r, 0), want[r]) for r in COUNTED if have.get(r, 0) < want.get(r, 0)]


def missing_text(missing):
    return u", ".join(u"{0} {1}{2}".format(w - h, ROLE_NAMES[r], u"s" if w - h > 1 else u"") for r, h, w in missing)


def select_unit(ctx):
    """Select every part of the cooler: the box, equipment, pipes, clearances and its reference planes."""
    ids = List[ElementId]()
    for i in list(ctx["delete_ids"]) + list(ctx["extra_ids"]):
        if doc.GetElement(i) is not None and not ids.Contains(i):
            ids.Add(i)
    uidoc.Selection.SetElementIds(ids)
    return ids.Count


def _tag_part(elem, name):
    """The value of "name=" in an element's cooler tag, or None."""
    try:
        p = elem.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        txt = (p.AsString() or "") if (p is not None and p.HasValue) else ""
    except Exception:
        return None
    for part in txt.split("|"):
        if part.startswith(name + "="):
            return part.split("=", 1)[1].strip() or None
    return None


def _parse_cooler_sig(elem):
    """The build signature in an element's cooler tag, or None."""
    return _tag_part(elem, "SIG")


def wing_of(elem):
    """0 for wing 1 (and everything of a rectangle), 1 for wing 2 of an L."""
    return 1 if _tag_part(elem, "WING") == "2" else 0


def _sig(*parts):
    return hashlib.md5(repr(parts).encode("utf-8")).hexdigest()[:10]


def _label(opt):
    return getattr(opt, "Label", None) if opt is not None else None


def _rnd(x, step=1.0 / 192.0):
    """Round a length (ft) to 1/16" so tiny floating differences don't count as a change."""
    return int(round(float(x) / step))


def equipment_selection(vm):
    """(loadcalc.Selection, layout.Plan with the unit coolers) for the window's settings, or (None, None)."""
    try:
        plan0 = LY.plan_from(vm)
        if not plan0.ok:
            return None, None
        sel = LC.design(LY.box_design(vm, plan0))
        return sel, LY.plan_from(vm, sel)
    except Exception:
        return None, None


def _equipment_keys(vm, sel, plan):
    """(evaporator key, condensing-unit key) for the signatures."""
    if sel is None or plan is None or not getattr(vm, "AddEquipment", True):
        return None, None
    ev = sel.evaporator
    evk = None
    if ev is not None:
        rects = tuple((_rnd(it.rect.u0), _rnd(it.rect.v0), _rnd(it.rect.u1), _rnd(it.rect.v1))
                      for it in plan.items if it.kind == "evap")
        evk = (ev.model, sel.evap_count, plan.evap_wall, rects)
    cu = sel.condensing_unit
    cuk = (cu.model, vm.SelectedVoltage.key) if cu is not None else None
    return evk, cuk


def build_signatures(vm, frame, level, door_n, dims, mullions, sel=None, eplan=None):
    """Signatures of the model inputs: 'all' (the whole cooler) and one per kept-on-update subsystem."""
    o = frame.origin
    # + 0.0 turns -0.0 into 0.0: a direction read back from the model must give the same signature
    fkey = (_rnd(o.X), _rnd(o.Y), _rnd(o.Z), round(frame.right_vec.X, 4) + 0.0, round(frame.right_vec.Y, 4) + 0.0,
            round(frame.back_vec.X, 4) + 0.0, round(frame.back_vec.Y, 4) + 0.0, get_id_val(level.Id))
    dkey = tuple(_rnd(dims[k]) for k in sorted(dims))
    door_w = vm.SelectedDoorSize.width_ft
    door_h = vm.SelectedDoorSize.height_ft
    panel = vm.SelectedPanelThickness.thickness_in
    ceil_h = vm.SelectedCeilingHeight.height_ft
    if SH.is_l(vm):
        door_n = (door_n, vm.get_parsed_door_count_2())
    door = _sig("door", fkey, door_n, _rnd(door_w), _rnd(door_h), panel, dkey, tuple(_rnd(m) for m in mullions),
                vm.AddDoorLights, _label(vm.SelectedDoorLightingFamily), SH.access(vm, "far")[0],
                sorted((getattr(vm, "shared", None) or {}).items()), SH.has_cave(vm))
    ceiling = _sig("ceiling", fkey, dkey, panel, _rnd(ceil_h))
    ceil_lights = _sig("ceil_lights", ceiling, vm.AddLights, _label(vm.SelectedLightingFamily),
                       _label(vm.SelectedLightSpacing), *_arranged_part(vm, ("light",)))
    outlets = _sig("outlets", ceiling, door, vm.AddDoorOutlets, _label(vm.SelectedReceptacleFamily),
                   vm.get_parsed_lights_per_outlet())
    try:
        shelf = vm.get_door_shelf_spec()
    except Exception:
        shelf = None
    evk, cuk = _equipment_keys(vm, sel, eplan)
    evap = _sig("evap", ceiling, evk)
    cu = _sig("cu", cuk)
    roof = (getattr(vm, "AddEquipment", True), (getattr(vm, "RoofElevationFt", "") or "").strip())
    everything = _sig(
        "all", door, ceiling, ceil_lights, outlets, _label(vm.SelectedHingeSide),
        None if SH.is_l(vm) else _label(vm.SelectedSideDoor),
        _label(vm.SelectedSideDoorFamily), _label(vm.SelectedDisplayDoorFamily), vm.AddBackShelving,
        vm.AddDoorShelving, shelf, vm.CreateCircuit, vm.CreateDoorLightCircuit,
        repr(sorted((getattr(vm, "keep_door_layout", None) or {}).items())), evap, cu, roof,
        vm.SelectedPanelFinish.key, vm.SelectedBoxType.key, vm.FloorInsulated, "one front wall",
        *((("in a room",) if getattr(vm, "room_ref", None) else ())
          + (("L", vm.SelectedEntryEnd.key, _l_lengths(vm)) if SH.is_l(vm) else ())
          + (("shift", _l_lengths(vm)) if not SH.is_l(vm) and (getattr(vm, "DoorShiftFt", "") or "").strip() else ())
          + _arranged_part(vm, ("shelf", "camshelf"))))
    return {"all": everything, "door": door, "ceiling": ceiling, "ceil_lights": ceil_lights, "outlets": outlets,
            "evap": evap, "cu": cu}


# Roles kept on Update when their signature still matches, and the signature each one is compared with.
KEEP_ROLES = {
    "DOOR_LIGHT": "door",
    "INSUL_CEILING": "ceiling",
    "CEIL_LIGHT": "ceil_lights",
    "OCC_SENSOR": "ceil_lights",
    "DOOR_OUTLET": "outlets",
    "EVAP": "evap",
    "COND_UNIT": "cu",
}
EQUIPMENT_ROLES = ("EVAP", "COND_UNIT")
# Parts of the design that can be made again on their own (place(..., redo=roles)): key, button text, roles.
CATEGORIES = (
    ("lights", u"Ceiling lights", ("CEIL_LIGHT", "OCC_SENSOR")),
    ("door_lights", u"Door lights", ("DOOR_LIGHT", "DOOR_OUTLET")),
    ("shelving", u"Shelving", ("SHELVING", "DOOR_SHELF")),
    ("equipment", u"Equipment", ("EVAP", "COND_UNIT")),
    ("devices", u"Switch, thermometer and safety devices", ("SWITCH", "THERMOMETER", "ALARM", "BUTTON", "RELIEF_PORT",
                                                            "EMERGENCY_LIGHT")),
)
ALL_REDO = tuple(r for _k, _t, roles in CATEGORIES for r in roles)


def lights_to_turn(ctx, frame, vm):
    """The ceiling lights across the aisle that the user did not choose to leave so."""
    if "lights_across" in (getattr(vm, "accepted", None) or []):
        return []
    try:
        return lights_across(_unit_parts(ctx, ("CEIL_LIGHT",)), _wing_along(frame, vm))
    except Exception:
        return []


def plan_keep(members, sigs, cooler_id, want=None):
    """{role: [elements]} of existing cooler members that can stay untouched on Update.

    A role is kept only if every one of its elements carries the current signature. Ceiling-hosted
    elements (ceiling lights, sensor, outlets) are kept only with their ceiling; outlets only with the door
    lights. The door-light reference plane is kept with the door lights."""
    by_role = {}
    for el in members:
        _cid, role = _parse_cooler_tag(el)
        if role in KEEP_ROLES:
            by_role.setdefault(role, []).append(el)
    keep = {}
    for role, els in by_role.items():
        sig = sigs.get(KEEP_ROLES[role])
        if sig and all(_parse_cooler_sig(e) == sig for e in els) and len(els) >= (want or {}).get(role, 0):
            keep[role] = els                                    # all there: one that was deleted is made again
    if "INSUL_CEILING" not in keep:
        for role in ("CEIL_LIGHT", "OCC_SENSOR", "DOOR_OUTLET", "EVAP"):
            keep.pop(role, None)
    # The roof reference plane is the user's to move: always kept while equipment is modelled.
    roof_name = roof_plane_name(cooler_id)
    roof = [el for el in members if isinstance(el, ReferencePlane) and el.Name == roof_name]
    if roof:
        keep["ROOF_PLANE"] = roof[:1]
    else:
        keep.pop("COND_UNIT", None)
    if "DOOR_LIGHT" not in keep:
        keep.pop("DOOR_OUTLET", None)
    else:
        planes = []
        for k in sorted(set(wing_of(el) for el in keep["DOOR_LIGHT"])):
            name = door_light_plane_name(cooler_id, k)
            got = [el for el in members if isinstance(el, ReferencePlane) and el.Name == name] or [
                rp for rp in FilteredElementCollector(doc).OfClass(ReferencePlane) if rp.Name == name]
            planes.append(got[0] if got else None)
        if planes and None not in planes:
            keep["PLANE"] = planes
        else:
            keep.pop("DOOR_LIGHT", None)
            keep.pop("DOOR_OUTLET", None)
    return keep


# ---------------------------------------------------------------------------------------------------------------------
# Units side by side. Two boxes standing against each other have two panels back to back: one is enough. The thicker
# one stays (a freezer's); the other unit stores that its wall is the neighbour's ("Shared") and is not built again.
# A door between them goes through that panel: the freezer is entered through the cooler.
# ---------------------------------------------------------------------------------------------------------------------
SHARABLE = {"LEFT_WALL": "Left", "RIGHT_WALL": "Right", "BACK_WALL": "Back"}
BESIDE_GAP_FT = 0.25            # panels this close face to face stand against each other
BESIDE_IN_FT = 1.5              # a panel standing this far inside the other unit is still that unit's neighbour
ANCHOR_MAX_FT = 3.0             # a unit is brought to the panel it shares from no further than this


def live_shared(vm):
    """vm.shared without the walls whose neighbour is gone: those are built again."""
    return dict((r, i) for r, i in (getattr(vm, "shared", None) or {}).items() if r in SHARABLE and tagged_elements(i))


def _panel_of(other_id, pt):
    """The neighbour unit's wall panel nearest to pt."""
    walls = [e for e in tagged_elements(other_id) if isinstance(e, Wall) and e.CurtainGrid is None
             and _parse_cooler_tag(e)[1] in SHARABLE] if other_id else []
    if not walls:
        return None
    return min(walls, key=lambda x: x.Location.Curve.Distance(XYZ(pt.X, pt.Y, x.Location.Curve.GetEndPoint(0).Z)))


def _beside(a, b):
    """Two wall panels stand against (or in) each other: parallel, face to face, 2 ft or more along each other."""
    ca, cb = a.Location.Curve, b.Location.Curve
    d = ca.Direction
    if abs(d.DotProduct(cb.Direction)) < 0.995:
        return False
    n = XYZ(-d.Y, d.X, 0.0)
    gap = cb.GetEndPoint(0) - ca.GetEndPoint(0)
    off = abs(gap.DotProduct(n))
    try:                                # one box has grown into the other: its panel is past the neighbour's
        inside = gap.DotProduct(a.Orientation) < -1e-6 or gap.DotProduct(b.Orientation) > 1e-6
    except Exception:
        inside = False
    if off > (BESIDE_IN_FT if inside else 0.5 * (a.Width + b.Width) + BESIDE_GAP_FT):
        return False
    sa = sorted((ca.GetEndPoint(k) - ca.GetEndPoint(0)).DotProduct(d) for k in (0, 1))
    sb = sorted((cb.GetEndPoint(k) - ca.GetEndPoint(0)).DotProduct(d) for k in (0, 1))
    return min(sa[1], sb[1]) - max(sa[0], sb[0]) >= 2.0


def neighbours(ctx):
    """[{side, role, mine, theirs, their_id, their_name, shared}] of the units standing against this one: found where
    panels are back to back, and from the stored sharing (mine None: that wall is theirs; theirs None: they use mine)."""
    out, cid = [], ctx["cooler_id"]
    mine = {}
    for i in ctx["delete_ids"]:
        el = doc.GetElement(i)
        role = _parse_cooler_tag(el)[1] if el is not None else None
        if role in SHARABLE and isinstance(el, Wall) and not wing_of(el):
            mine[role] = el
    try:
        stored = json.loads(read_design(ctx) or "{}")
    except Exception:
        stored = {}
    seen = set()
    for key, flag in (("Shared", "theirs"), ("Serves", "mine")):
        for role, other in (stored.get(key) or {}).items():
            els = tagged_elements(other) if role in SHARABLE else []
            if not els:
                continue
            seen.add(role)
            out.append({"side": SHARABLE[role], "role": role, "mine": mine.get(role), "theirs": None,
                        "their_id": other, "their_name": PM.get_text(els[0], PM.UNIT_NAME) or u"another unit",
                        "shared": flag})
    if mine:
        pid = ElementId(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        try:
            rule = ParameterFilterRuleFactory.CreateContainsRule(pid, "ODI_COOLER_ID=")
        except TypeError:
            rule = ParameterFilterRuleFactory.CreateContainsRule(pid, "ODI_COOLER_ID=", False)
        for el in FilteredElementCollector(doc).OfClass(Wall).WherePasses(ElementParameterFilter(rule)):
            oid, orole = _parse_cooler_tag(el)
            if oid == cid or orole not in SHARABLE or el.CurtainGrid is not None:
                continue
            for role, w in mine.items():
                if role not in seen and _beside(w, el):
                    seen.add(role)
                    out.append({"side": SHARABLE[role], "role": role, "mine": w, "theirs": el, "their_id": oid,
                                "their_name": PM.get_text(el, PM.UNIT_NAME) or u"another unit", "shared": None})
    return out


def sync_sharing(vm, ctx):
    """The panels a placed unit shares are what is stored with it, not what a window opened earlier remembers:
    a panel shared since (from the Check tab, or by the unit beside it) is not built again by that window."""
    try:
        d = json.loads(read_design(ctx) or "{}")
    except Exception:
        return
    vm.shared, vm.serves = dict(d.get("Shared") or {}), dict(d.get("Serves") or {})


def _shared_face(other_id, along, pt):
    """(panel, its centre line's distance from pt along `along`) of the neighbour's panel across `along`, nearest pt."""
    best = None
    for e in tagged_elements(other_id) if other_id else []:
        if not isinstance(e, Wall) or e.CurtainGrid is not None or _parse_cooler_tag(e)[1] not in SHARABLE:
            continue
        c = e.Location.Curve
        if abs(c.Direction.DotProduct(along)) > 0.1:
            continue
        d = (c.Evaluate(0.5, True) - pt).DotProduct(along)
        if best is None or abs(d) < abs(best[1]):
            best = (e, d)
    return best


def anchor_to_shared(vm, ctx, door_n):
    """A unit that shares a panel stands against that panel: when its size changes it grows away from the unit beside
    it, never into it. Sets ctx["box_origin"] so the shared side stays at the neighbour's panel."""
    shared = live_shared(vm)
    if not shared or SH.is_l(vm) or ctx.get("box_origin") is None:
        return
    base = ctx.setdefault("anchor_from", ctx["box_origin"])
    rv, bv = ctx["right_vec"], ctx["back_vec"]
    dims = compute_cooler_dims(vm, door_n, estimate_door_frame_mullions(vm.SelectedDoorSize.width_ft,
                                                                        vm.SelectedDoorSize.height_ft))
    ext_w, ext_d = dims["ext_w"], dims["ext_d"]
    du = dv = 0.0
    if "LEFT_WALL" in shared:
        hit = _shared_face(shared["LEFT_WALL"], rv, base + bv * (0.5 * ext_d))
        if hit and abs(hit[1] + 0.5 * hit[0].Width) <= ANCHOR_MAX_FT:
            du = hit[1] + 0.5 * hit[0].Width
    elif "RIGHT_WALL" in shared:
        hit = None
        for guess in (ctx.get("old_clear_w"), None):               # near where the unit ended, else where it will
            w = (guess + 2.0 * (ctx.get("old_panel_t") or 0.0)) if guess else ext_w
            hit = _shared_face(shared["RIGHT_WALL"], rv, base + rv * w + bv * (0.5 * ext_d))
            if hit and abs(hit[1] - 0.5 * hit[0].Width) <= ANCHOR_MAX_FT:      # from where it ended to that panel
                du = (w + hit[1] - 0.5 * hit[0].Width) - ext_w
                break
    if "BACK_WALL" in shared:
        hit = _shared_face(shared["BACK_WALL"], bv, base + rv * (0.5 * ext_w) + bv * ext_d)
        if hit and abs(hit[1] - 0.5 * hit[0].Width) <= ANCHOR_MAX_FT:
            dv = hit[1] - 0.5 * hit[0].Width
    if abs(du) < 1e-6 and abs(dv) < 1e-6:
        ctx["box_origin"] = base
        return
    ctx.setdefault("old_origin", base)
    ctx["box_origin"] = base + rv * du + bv * dv


def unit_door_wall(cooler_id):
    """The door wall (wing 1's) of the unit with this id, or None."""
    for e in tagged_elements(cooler_id):
        if isinstance(e, Wall) and e.CurtainGrid is not None and not wing_of(e):
            return e
    return None


def share_beside(cooler_id):
    """After a unit is built: where one of its panels stands against (or in) a panel of the unit beside it, that
    unit's panel serves both and this unit's is taken away. Not when this unit's panel is the thicker one: then the
    other unit has to give way, which the Check tab offers. Returns what was done, as lines of text."""
    said = []
    for _try in range(3):
        wall = unit_door_wall(cooler_id)
        if wall is None:
            break
        ctx = detect_existing_cooler_selection([wall.Id])
        todo = [n for n in neighbours(ctx) if n["shared"] is None and n["theirs"].Width >= n["mine"].Width - 1e-6
                and not wing_of(n["theirs"])]
        if not todo:
            break
        try:
            said.append(share_walls(todo[0]["theirs"], todo[0]["mine"]))
        except ValueError:
            break
    return said


def _edit_design(wall, change):
    """Change the stored design of the unit `wall` belongs to; returns (ctx, the design as changed)."""
    ctx = detect_existing_cooler_selection([wall.Id])
    try:
        d = json.loads(read_design(ctx) or "{}")
    except Exception:
        d = {}
    change(d)
    store_design(json.dumps(d), None, ctx["door_wall"])
    return ctx, d


def share_walls(wall_a, wall_b, door=False):
    """One panel instead of the two that stand back to back between two units: the thicker one stays (wall_a's when
    they are equal). door: an entry door through it, for the freezer of the two (else for the unit that lost its
    panel). Opens its own transactions and updates the units it changes. Returns what was done, as text.
    Raises ValueError when the two are not panels of two units standing against each other."""
    (ida, ra), (idb, rb) = _parse_cooler_tag(wall_a), _parse_cooler_tag(wall_b)
    if not ida or not idb or ida == idb or ra not in SHARABLE or rb not in SHARABLE or wing_of(wall_a) or wing_of(wall_b):
        raise ValueError(u"Select one side or back panel of each of two units.")
    if not _beside(wall_a, wall_b):
        raise ValueError(u"The two panels do not stand against each other.")
    keep, lose = (wall_b, wall_a) if wall_b.Width > wall_a.Width + 1e-6 else (wall_a, wall_b)
    (idk, rk), (idl, rl) = _parse_cooler_tag(keep), _parse_cooler_tag(lose)
    names = [PM.get_text(x, PM.UNIT_NAME) or u"unit" for x in (keep, lose)]
    keep_dw = detect_existing_cooler_selection([keep.Id])["door_wall"]
    lose_dw = detect_existing_cooler_selection([lose.Id])["door_wall"]
    freezer = [u"Freezer" in n for n in names]
    owner = None
    if door:
        owner = "keep" if freezer[0] and not freezer[1] else "lose"
        role = rk if owner == "keep" else rl
        if role == "BACK_WALL" or SH_is_l_wall(keep_dw if owner == "keep" else lose_dw):
            raise ValueError(u"A door between the units needs a side panel of a rectangular unit.")
    with Transaction(doc, "Walk-In Cooler: share one panel") as t:
        t.Start()
        doc.Delete(lose.Id)
        t.Commit()
    _edit_design(keep_dw, lambda d: d.setdefault("Serves", {}).update({rk: idl}))
    _edit_design(lose_dw, lambda d: d.setdefault("Shared", {}).update({rl: idk}))
    for which, dw, role in (("lose", lose_dw, rl), ("keep", keep_dw, rk)):
        ctx = detect_existing_cooler_selection([dw.Id])
        vm, _n = new_viewmodel(ctx)
        if which == owner:
            vm.SelectedSideDoor = [o for o in vm.SideDoorOptions if o.wall == SHARABLE[role]][0]
        elif which == "keep":
            continue                                    # nothing of it changes
        res = place(vm, ctx, None)
        if res is not None:
            s = vm.settings()
            s["Built"] = res[0].get("built") or {}
            store_design(json.dumps(s), None, door_wall_of(res[0].get("created_ids")))
    text = u"{0} and {1} now share one panel ({2}'s).".format(names[0], names[1], names[0])
    if door:
        text += u" {0} is entered through it.".format(names[0] if owner == "keep" else names[1])
    return text


def SH_is_l_wall(door_wall):
    """The unit of this door wall is an L (it has a second door wall)."""
    return any(wing_of(e) for e in tagged_elements(_parse_cooler_tag(door_wall)[0]))


ROOF_GAP_FT = 3.0               # service space kept between the condensing unit and other equipment on the roof


def _roof_others(frame, rz, cooler_id):
    """[(u0, v0, u1, v1, name)] of the other mechanical equipment standing at the roof reference."""
    out = []
    for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_MechanicalEquipment)             .WhereElementIsNotElementType():
        bb = e.get_BoundingBox(None)
        if bb is None or bb.Max.Z < rz - 1.0 or bb.Min.Z > rz + 8.0 or _parse_cooler_tag(e)[0] == cooler_id:
            continue
        us, vs = [], []
        for x in (bb.Min.X, bb.Max.X):
            for y in (bb.Min.Y, bb.Max.Y):
                rel = XYZ(x, y, frame.origin.Z) - frame.origin
                us.append(rel.DotProduct(frame.right_vec))
                vs.append(rel.DotProduct(frame.back_vec))
        out.append((min(us), min(vs), max(us), max(vs), get_element_name(e) or u"equipment"))
    return out


def roof_spot(want, frame, rz, cu_sel, plan, cooler_id):
    """((u, v), note) for the condensing unit: `want` when it is over the box and ROOF_GAP_FT clear of the other
    equipment on the roof, else the nearest such spot over the box (the best there is when none is clear)."""
    hw, hd = 0.5 * cu_sel.w_in / 12.0, 0.5 * cu_sel.d_in / 12.0
    others = _roof_others(frame, rz, cooler_id)

    def gap(p):
        out = 99.0
        for u0, v0, u1, v1, _n in others:
            du = max(u0 - (p[0] + hw), (p[0] - hw) - u1, 0.0)
            dv = max(v0 - (p[1] + hd), (p[1] - hd) - v1, 0.0)
            out = min(out, math.hypot(du, dv) if du or dv else -1.0)
        return out

    def over(p):
        return all(plan.holds(p[0] + a, p[1] + b) for a in (-hw, hw) for b in (-hd, hd))
    if over(want) and gap(want) >= ROOF_GAP_FT - 1e-6:
        return want, None
    u0, v0, u1, v1 = plan.extent()
    cands = [(u0 + hw + 0.5 * i, v0 + hd + 0.5 * j) for i in range(int(2 * max(u1 - u0 - 2 * hw, 0)) + 1)
             for j in range(int(2 * max(v1 - v0 - 2 * hd, 0)) + 1)]
    cands = [p for p in cands if over(p)]
    if not cands:
        return want, None
    clear = [p for p in cands if gap(p) >= ROOF_GAP_FT - 1e-6]
    near = lambda p: math.hypot(p[0] - want[0], p[1] - want[1])
    if clear:
        best = min(clear, key=near)
        why = u"it was off the box" if not over(want) else u"{0} was within {1} of it".format(
            min(others, key=lambda o: math.hypot(max(o[0] - want[0], want[0] - o[2], 0.0),
                                                 max(o[1] - want[1], want[1] - o[3], 0.0)))[4],
            format_feet_inches(ROOF_GAP_FT))
        return best, u"moved {0}: {1}".format(format_feet_inches(near(best)), why)
    best = max(cands, key=gap)
    return best, u"no spot over the box is {0} clear of the other roof equipment: placed with {1}".format(
        format_feet_inches(ROOF_GAP_FT), format_feet_inches(max(gap(best), 0.0)))


def roof_plane_name(cooler_id):
    return "ODI Cooler Roof Reference - {0}".format(cooler_id)


DEFAULT_ROOF_ABOVE_BOX_FT = 10.0


def _view3d():
    for v in FilteredElementCollector(doc).OfClass(View3D):
        if not v.IsTemplate:
            return v
    return None


def find_roof_above(frame, ext_w, ext_d, top_z):
    """(top-face z, element) of the highest roof above the box centre (the highest floor when there is no roof), or (None, None)."""
    v3 = _view3d()
    if v3 is None:
        return None, None
    cats = List[BuiltInCategory]()
    cats.Add(BuiltInCategory.OST_Roofs)
    cats.Add(BuiltInCategory.OST_Floors)
    try:
        ri = ReferenceIntersector(ElementMulticategoryFilter(cats), FindReferenceTarget.Element, v3)
        c = frame.to_world(0.5 * ext_w, 0.5 * ext_d, top_z + 0.05)
        hits = list(ri.Find(c, XYZ.BasisZ))
        if not hits:
            return None, None
        roof_cat = int(BuiltInCategory.OST_Roofs)

        def rank(h):
            cat = doc.GetElement(h.GetReference().ElementId).Category
            return (cat is not None and get_id_val(cat.Id) == roof_cat, h.Proximity)
        hit = max(hits, key=rank)
        el = doc.GetElement(hit.GetReference().ElementId)
        bb = el.get_BoundingBox(None)
        z = bb.Max.Z if bb is not None else hit.GetReference().GlobalPoint.Z
        try:
            down = ReferenceIntersector(el.Id, FindReferenceTarget.Face, v3)
            top = down.FindNearest(XYZ(c.X, c.Y, z + 1.0), XYZ(0.0, 0.0, -1.0))
            if top is not None:
                z = top.GetReference().GlobalPoint.Z
        except Exception:
            pass
        return z, el
    except Exception:
        return None, None


def roof_reference_z(vm, frame, level, ext_w, ext_d, top_z):
    """(z, note): the 'Roof elevation' field (above the cooler's level), else the roof level (layout.roof_level),
    else a roof modelled above the box, else 10 ft above the box for the user to align later."""
    txt = (getattr(vm, "RoofElevationFt", "") or "").strip()
    if txt:
        try:
            return level.Elevation + float(txt), "at the entered roof elevation ({0} ft)".format(txt)
        except ValueError:
            pass
    lv = LY.roof_level([(x.Name, x.ProjectElevation) for x in FilteredElementCollector(doc).OfClass(Level)], top_z)
    if lv is not None:
        return lv[1], "aligned with level {0}".format(lv[0])
    z, el = find_roof_above(frame, ext_w, ext_d, top_z)
    if z is not None:
        return z, "on the roof found above the box ({0})".format(get_element_name(el))
    return (top_z + DEFAULT_ROOF_ABOVE_BOX_FT,
            "no roof level or roof found, placed 10 ft above the box: align it with the roof later")


def create_roof_plane(frame, extent, z, cooler_id):
    """Horizontal ReferencePlane (normal up) over the box (extent: u0, v0, u1, v1), named for the cooler."""
    u0, v0, u1, v1 = extent
    p_a = frame.to_world(u0 - 2.0, 0.5 * (v0 + v1), z)
    p_b = frame.to_world(u1 + 2.0, 0.5 * (v0 + v1), z)
    rp = None
    for view in (_reference_plane_view(), _view3d()):
        if view is None:
            continue
        try:
            # normal = cut vector x (free - bubble): with -back x right that is +Z, no flip needed
            rp = doc.Create.NewReferencePlane(p_a, p_b, XYZ(-frame.back_vec.X, -frame.back_vec.Y, 0.0), view)
            break
        except Exception:
            rp = None
    if rp is None:
        return None
    if rp.Normal.Z < 0.0:
        rp.Flip()
    try:
        rp.Name = roof_plane_name(cooler_id)
    except Exception:
        pass
    return rp


def evaporator_targets(plan, frame, z):
    """[(world point at the back-centre of the unit, discharge direction, wing index)] for the plan's unit coolers."""
    out = []
    for it in plan.items:
        if it.kind != "evap":
            continue
        k = it.extra["wing"]
        w = plan.wings[k]
        f, r, wall = frame.wing(w), w.rect_ab(it.rect), it.extra["wall"]
        if wall == "Back":
            a, b, disch = 0.5 * (r.u0 + r.u1), r.v1, f.outward_vec
        elif wall == "Right":
            a, b, disch = r.u1, 0.5 * (r.v0 + r.v1), f.vec((-1.0, 0.0))
        else:
            a, b, disch = r.u0, 0.5 * (r.v0 + r.v1), f.right_vec
        out.append((f.to_world(a, b, z), disch, k))
    return out


def _hang(inst, z):
    """A unit drawn standing on its origin (most vendor families; the ODI one hangs below it) would sit in the ceiling:
    lower it on its host by what is above z."""
    bb = inst.get_BoundingBox(None)
    up = (bb.Max.Z - z) if bb is not None else 0.0
    p = inst.get_Parameter(BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM)
    if up < 0.05 or p is None or p.IsReadOnly:
        return
    was = p.AsDouble()
    for v in (was + up, was - up):                      # the offset goes along the face's normal: either way down
        p.Set(v)
        doc.Regenerate()
        bb = inst.get_BoundingBox(None)
        if bb is not None and bb.Max.Z <= z + 0.05:
            return
    p.Set(was)


def place_unit_cooler(symbol, ceiling, pt, disch):
    """Unit cooler on the underside of the ceiling, back at pt, blowing along disch."""
    ref, face = _host_face_ref(ceiling, XYZ(0.0, 0.0, -1.0))
    if ref is None:
        return None
    try:
        proj = face.Project(pt)
        if proj is not None:
            pt = proj.XYZPoint
    except Exception:
        pass
    hand = disch.CrossProduct(XYZ(0.0, 0.0, -1.0)).Normalize()
    inst = doc.Create.NewFamilyInstance(ref, pt, hand, symbol)
    doc.Regenerate()
    _hang(inst, pt.Z)
    try:
        if inst.FacingOrientation.DotProduct(disch) < 0.0:
            axis = Line.CreateBound(pt, XYZ(pt.X, pt.Y, pt.Z + 1.0))
            ElementTransformUtils.RotateElement(doc, inst.Id, axis, math.pi)
    except Exception:
        pass
    return inst


def _equipment_circuits(members):
    """{role: (first ElectricalSystem, [circuited element ids])} for the old unit coolers / condensing unit."""
    out = {}
    for el in members:
        _cid, role = _parse_cooler_tag(el)
        if role not in EQUIPMENT_ROLES:
            continue
        got = _systems_of(el)
        if got:
            sys_, ids = out.get(role, (None, []))
            out[role] = (sys_ or got[0], ids + [el.Id])
    return out


def _set_circuit_rating(es, amps):
    """Breaker rating of a new circuit (Revit's default is 20 A)."""
    if es is None or not amps:
        return
    try:
        p = es.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_RATING_PARAM)
        if p is not None and not p.IsReadOnly:
            from Autodesk.Revit.DB import UnitTypeId, UnitUtils
            p.Set(UnitUtils.ConvertToInternalUnits(float(amps), UnitTypeId.Amperes))
    except Exception:
        pass


def _delete_if_spare(es):
    """Delete a circuit left with nothing on it (Revit would keep it as a spare and ask)."""
    try:
        if es is not None and es.IsValidObject and es.Elements.Size == 0:
            doc.Delete(es.Id)
    except Exception:
        pass


def _equipment_circuit(new_ids, old, label, rating_a=None):
    """Carry an old equipment circuit over to the new units (same panel / circuit number) when it still fits
    them, else give them a new circuit rated rating_a. Old units and an emptied old circuit are removed."""
    if not new_ids:
        old_sys, old_ids = old if old else (None, [])
        dead = List[ElementId]([i for i in old_ids if doc.GetElement(i) is not None])
        if dead.Count:
            doc.Delete(dead)
        _delete_if_spare(old_sys)
        return "Not placed"
    old_sys, old_ids = old if old else (None, [])
    carried = False
    if old_sys is not None and old_sys.IsValidObject:
        try:
            es = doc.Application.Create.NewElementSet()
            for i in new_ids:
                es.Insert(doc.GetElement(i))
            old_sys.AddToCircuit(es)
            doc.Regenerate()
            carried = all(any(get_id_val(x.Id) == get_id_val(old_sys.Id) for x in _systems_of(doc.GetElement(i)))
                          for i in new_ids)
        except Exception:
            carried = False
    dead = List[ElementId]([i for i in old_ids if doc.GetElement(i) is not None])
    if dead.Count:
        try:
            doc.Delete(dead)
        except Exception:
            pass
    if carried:
        _set_circuit_rating(old_sys, rating_a)
        return "existing {0} circuit kept, new unit(s) on it".format(label)
    _delete_if_spare(old_sys)
    try:
        es = ElectricalSystem.Create(doc, List[ElementId](new_ids), ElectricalSystemType.PowerCircuit)
        _set_circuit_rating(es, rating_a)
        return "new circuit, {0} A".format(int(rating_a)) if rating_a else "new circuit"
    except Exception as ex:
        return "not circuited ({0})".format(ex)


def _evap_breaker(sel):
    """Breaker for the unit-cooler circuit: 125 % of the units' current, at least 15 A (TYP)."""
    if sel is None or sel.evaporator is None:
        return None
    from walkincooler import catalog as C
    va, volts, _poles = equipment_family.unit_cooler_values(sel.evaporator)
    amps = va * max(1, sel.evap_count) / volts
    return max(15, C.std_ocpd_up(1.25 * amps))


def stored_signature(existing_ctx):
    """The whole-cooler signature recorded on an existing cooler's display-door wall, or None."""
    if existing_ctx is None:
        return None
    wall = existing_ctx.get("door_wall")
    return _parse_cooler_sig(wall) if wall is not None else None


def _parse_cooler_tag(elem):
    """Extract (cooler_id, role) from ALL_MODEL_INSTANCE_COMMENTS, or (None, None)."""
    if elem is None:
        return None, None
    try:
        p = elem.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
        if not p or not p.HasValue:
            return None, None
        txt = p.AsString() or ""
        if "ODI_COOLER_ID=" not in txt:
            return None, None
        cid = None
        role = None
        for part in txt.split("|"):
            if part.startswith("ODI_COOLER_ID="):
                cid = part.split("=", 1)[1].strip()
            elif part.startswith("ROLE="):
                role = part.split("=", 1)[1].strip()
        return cid, role
    except Exception:
        return None, None


def _make_rect_curveloop(x_min, y_min, x_max, y_max, z_val):
    p0 = XYZ(x_min, y_min, z_val)
    p1 = XYZ(x_max, y_min, z_val)
    p2 = XYZ(x_max, y_max, z_val)
    p3 = XYZ(x_min, y_max, z_val)
    loop = CurveLoop()
    loop.Append(Line.CreateBound(p0, p1))
    loop.Append(Line.CreateBound(p1, p2))
    loop.Append(Line.CreateBound(p2, p3))
    loop.Append(Line.CreateBound(p3, p0))
    return loop


def _ensure_exterior_facing(wall, outward_vec):
    """Flip a wall if needed so its exterior face (Wall.Orientation) points along outward_vec."""
    if wall is None or outward_vec is None:
        return
    try:
        o = wall.Orientation
        if XYZ(o.X, o.Y, 0.0).DotProduct(XYZ(outward_vec.X, outward_vec.Y, 0.0)) < 0.0:
            wall.Flip()
    except Exception:
        pass


def _curtain_exterior_vec(wall):
    """Return the XY direction a curtain wall's panels actually face (its visible exterior).

    Wall.Orientation is unreliable for curtain walls: it points opposite to a basic
    wall drawn the same way, and Wall.Flip() turns the panels around without ever
    updating it. Prefer the first panel's FacingOrientation; otherwise derive it
    from Orientation + Flipped.
    """
    try:
        grid = wall.CurtainGrid
        if grid is not None:
            for pid in grid.GetPanelIds():
                pe = doc.GetElement(pid)
                fo = getattr(pe, "FacingOrientation", None)
                if fo is not None and XYZ(fo.X, fo.Y, 0.0).GetLength() > 1e-6:
                    return XYZ(fo.X, fo.Y, 0.0).Normalize()
    except Exception:
        pass
    try:
        o = wall.Orientation
        v = XYZ(-o.X, -o.Y, 0.0)
        if wall.Flipped:
            v = XYZ(o.X, o.Y, 0.0)
        if v.GetLength() > 1e-6:
            return v.Normalize()
    except Exception:
        pass
    return None


def _ensure_curtain_exterior_facing(wall, outward_vec):
    """Flip a curtain wall if its panels face away from outward_vec. Requires a regenerated wall."""
    ext = _curtain_exterior_vec(wall)
    if ext is None or outward_vec is None:
        return
    if ext.DotProduct(XYZ(outward_vec.X, outward_vec.Y, 0.0)) < 0.0:
        try:
            wall.Flip()
        except Exception:
            pass


def _create_floor(loop, floor_type_id, level, offset_ft):
    """Create a Floor across Revit 2019-2026+ APIs."""
    if hasattr(Floor, "Create"):
        loops = List[CurveLoop]()
        loops.Add(loop)
        fl = Floor.Create(doc, loops, floor_type_id, level.Id)
    else:
        from Autodesk.Revit.DB import CurveArray
        ca = CurveArray()
        for crv in loop:
            ca.Append(crv)
        fl = doc.Create.NewFloor(ca, doc.GetElement(floor_type_id), level, False)

    p_off = fl.get_Parameter(BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM)
    if p_off and not p_off.IsReadOnly:
        p_off.Set(offset_ft)
    return fl


def _create_ceiling(loop, ceiling_type_id, level, height_above_level_ft, fallback_floor_type_id):
    """Create a Ceiling at the given height above level."""
    if ceiling_type_id is not None and hasattr(Ceiling, "Create"):
        loops = List[CurveLoop]()
        loops.Add(loop)
        ceil = Ceiling.Create(doc, loops, ceiling_type_id, level.Id)
        p_off = ceil.get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
        if p_off and not p_off.IsReadOnly:
            p_off.Set(height_above_level_ft)
        return ceil

    # Fallback if Ceiling.Create is unavailable (Revit < 2022)
    return _create_floor(loop, fallback_floor_type_id, level, height_above_level_ft)


def _place_light_fixture(symbol, world_pt, elev_offset, level, host_elem=None, frame=None):
    """Place a lighting fixture instance at world_pt (X, Y), supporting hosted & unhosted families and rotation."""
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()

    placement_type = symbol.Family.FamilyPlacementType
    inst = None

    if placement_type == FamilyPlacementType.OneLevelBasedHosted and host_elem is not None:
        pt = XYZ(world_pt.X, world_pt.Y, level.Elevation + elev_offset)
        try:
            inst = doc.Create.NewFamilyInstance(pt, symbol, host_elem, level, StructuralType.NonStructural)
        except Exception:
            inst = doc.Create.NewFamilyInstance(pt, symbol, host_elem, StructuralType.NonStructural)
    else:
        pt = XYZ(world_pt.X, world_pt.Y, level.Elevation)
        inst = doc.Create.NewFamilyInstance(pt, symbol, level, StructuralType.NonStructural)
        p_elev = inst.get_Parameter(BuiltInParameter.INSTANCE_ELEVATION_PARAM)
        if p_elev and not p_elev.IsReadOnly:
            p_elev.Set(elev_offset)
        else:
            p_free = inst.get_Parameter(BuiltInParameter.INSTANCE_FREE_HOST_OFFSET_PARAM)
            if p_free and not p_free.IsReadOnly:
                p_free.Set(elev_offset)
        if frame is not None:
            frame.rotate_instance(inst, pt)

    return inst


def _create_power_circuit(fixture_ids, enabled):
    """Attempt to create an ElectricalSystem PowerCircuit for the given fixture IDs."""
    if not enabled:
        return "Not requested"
    if fixture_ids.Count == 0:
        return "Skipped (no fixtures placed)"
    try:
        elec_sys = ElectricalSystem.Create(doc, fixture_ids, ElectricalSystemType.PowerCircuit)
        if elec_sys is not None:
            return "Created Power Circuit ({0} fixture(s))".format(fixture_ids.Count)
        return "Skipped (ElectricalSystem.Create returned None)"
    except Exception as ex:
        return "Skipped ({0})".format(str(ex))


def _symbol_label(sym):
    return "{0} : {1}".format(sym.FamilyName, get_element_name(sym)) if sym.FamilyName else get_element_name(sym)


def _symbol_options(category, keep=None, light=False):
    """[CatalogOption] of the category's loaded FamilySymbols. keep(family name in lower case) -> bool.
    light: with the type's lumens, length_ft and watts where it gives them."""
    out = []
    for sym in FilteredElementCollector(doc).OfCategory(category).OfClass(FamilySymbol):
        if keep is None or keep((sym.FamilyName or "").lower()):
            out.append(CatalogOption(_symbol_label(sym), symbol_id=sym.Id, **(light_data(sym) if light else {})))
    return out


def _named_number(sym, names, unit=None, bip=None):
    """A positive number of a family type: the built-in parameter, else the first of the named ones."""
    from Autodesk.Revit.DB import UnitUtils
    ps = [sym.get_Parameter(bip)] if bip is not None else []
    ps += [sym.LookupParameter(n) for n in names]
    for p in ps:
        try:
            if p is not None and p.HasValue and p.StorageType == StorageType.Double:
                v = p.AsDouble()
                if unit is not None:
                    v = UnitUtils.ConvertFromInternalUnits(v, unit)
                if v > 1e-6:
                    return v
        except Exception:
            pass
    return None


def light_data(sym):
    """{lumens, length_ft, watts} a lighting family type gives (only what it has)."""
    from Autodesk.Revit.DB import UnitTypeId
    B_ = BuiltInParameter
    vals = (("lumens", _named_number(sym, ("Luminous Flux", "Lumens", "Initial Lumens"), UnitTypeId.Lumens,
                                     B_.FBX_LIGHT_LIMUNOUS_FLUX)),
            ("length_ft", _named_number(sym, ("Length", "Fixture Length", "Nominal Length", "L"))),
            ("watts", _named_number(sym, ("Wattage", "Input Watts"), UnitTypeId.Watts, B_.FBX_LIGHT_WATTAGE)))
    out = dict((k, v) for k, v in vals if v)
    if out.get("length_ft", 1.0) < 0.5 or out.get("length_ft", 1.0) > 12.0:
        out.pop("length_ft", None)
    return out


def catalog_light_data(fam, type_name):
    """The same from the family's type catalog (.txt) in _Resources, for a type that is not loaded yet."""
    import io
    path = _resource_path(fam)
    txt = os.path.splitext(path)[0] + ".txt" if path else None
    if not txt or not os.path.isfile(txt):
        return {}
    try:
        with io.open(txt, "rb") as f:
            raw = f.read()
        if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
            text = raw.decode("utf-16")
        else:
            try:
                text = raw.decode("utf-8")
            except Exception:
                text = raw.decode("cp1252")
        text = text.replace(u"\ufeff", u"").replace(u"\x00", u"")
        rows = [ln.strip().split(u",") for ln in text.splitlines() if ln.strip()]
    except Exception:
        rows = []
    if len(rows) < 2:
        return {}
    cols = [c.split(u"##")[0].strip().lower() for c in rows[0]]
    out = {}
    for row in rows[1:]:
        if row[0].strip().strip(u'"') != type_name:
            continue
        for key, name in (("lumens", u"luminous flux"), ("length_ft", u"length"), ("watts", u"wattage")):
            try:
                v = float(row[cols.index(name)])
                if v > 0:
                    out[key] = v
            except Exception:
                pass
    return out


def _with_resources(options, resources):
    """options plus the _Resources families (or types) the project does not have yet."""
    have = set(o.Label for o in options)
    fams = set(label.split(" : ")[0] for label in have)
    for fam, types in resources:
        if types is None:
            missing = [(fam, None)] if fam not in fams else []
        else:
            missing = [("{0} : {1}".format(fam, tn), tn) for tn in types if "{0} : {1}".format(fam, tn) not in have]
        if missing and _resource_path(fam):
            options += [CatalogOption(label, symbol_id=None, resource=(fam, tn),
                                      **(catalog_light_data(fam, tn) if resources is RESOURCE_LIGHTS and tn else {}))
                        for label, tn in missing]
    return options


def _sorted_options(options, first=None):
    """By label; those with `first` in the label come first."""
    return sorted(options, key=lambda o: (0 if first is None or first in o.Label.lower() else 1, o.Label.lower()))


def _is_curtain_family(fam):
    return "cw" in fam or "curtain" in fam


def family_options():
    """The window's family lists, as CoolerAppViewModel arguments."""
    C = BuiltInCategory
    lights = _with_resources(_symbol_options(C.OST_LightingFixtures, None, True), RESOURCE_LIGHTS)
    side = _with_resources(_symbol_options(C.OST_Doors, lambda f: not _is_curtain_family(f)), RESOURCE_SIDE_DOORS)
    display = _symbol_options(C.OST_CurtainWallPanels) + _symbol_options(
        C.OST_Doors, lambda f: _is_curtain_family(f) or "cooler door" in f)
    receptacles = [o for o in _symbol_options(C.OST_ElectricalFixtures)
                   if any(w in o.Label.lower() for w in ("receptacle", "outlet", "duplex"))]
    return dict(lighting_families=_sorted_options(lights),
                side_door_families=_sorted_options(side, "walk_in_door"),
                display_door_families=_sorted_options(_with_resources(display, RESOURCE_DISPLAY_DOORS), "cooler door"),
                receptacle_families=_sorted_options(receptacles, "duplex"))


_options_cache = [None, 0, None]      # document, number of family types, family_options()


def cached_family_options():
    """family_options(), kept until types are added or removed: for reading a cooler back after every change."""
    n = FilteredElementCollector(doc).OfClass(FamilySymbol).GetElementCount()
    d = _options_cache[0]
    if d is None or not d.IsValidObject or not d.Equals(doc) or _options_cache[1] != n:
        _options_cache[:] = [doc, n, family_options()]
    return _options_cache[2]


def _project_bbox_uv(elem, frame):
    """Project all 8 corners of an element's BoundingBox onto frame's (right_vec, back_vec)."""
    bb = elem.get_BoundingBox(None)
    if bb is None:
        return None
    xs = (bb.Min.X, bb.Max.X)
    ys = (bb.Min.Y, bb.Max.Y)
    zs = (bb.Min.Z, bb.Max.Z)
    us = []
    vs = []
    for x in xs:
        for y in ys:
            for z in zs:
                rel = XYZ(x, y, z) - frame.origin
                us.append(rel.DotProduct(frame.right_vec))
                vs.append(rel.DotProduct(frame.back_vec))
    return min(us), max(us), min(vs), max(vs)


# =========================================================================
# Core Builder
# =========================================================================

def _read_symbol_dim(symbol, names, default_val):
    """Safely read a dimension parameter (in feet) from a FamilySymbol."""
    for name in names:
        try:
            p = symbol.LookupParameter(name)
            if p and p.HasValue:
                val = p.AsDouble()
                if val > 0.25:
                    return val
        except Exception:
            pass
    return default_val


def _get_element_xy(elem):
    """Get representative XYZ point for a Wall, Floor, Ceiling, or FamilyInstance."""
    loc = getattr(elem, "Location", None)
    if loc is None:
        return None
    if hasattr(loc, "Point") and loc.Point is not None:
        return loc.Point
    if hasattr(loc, "Curve") and loc.Curve is not None:
        return loc.Curve.Evaluate(0.5, True)
    try:
        bb = elem.get_BoundingBox(None)
        if bb is not None:
            return (bb.Min + bb.Max) * 0.5
    except Exception:
        pass
    return None


def _is_nearby_cooler_element(elem):
    """Identify ungrouped, untagged elements belonging to a Walk-In Cooler assembly."""
    if elem is None:
        return False
    t_name = ""
    f_name = ""
    try:
        tid = elem.GetTypeId()
        if tid != ElementId.InvalidElementId:
            et = doc.GetElement(tid)
            t_name = get_element_name(et).lower()
            f_name = getattr(et, "FamilyName", "").lower()
    except Exception:
        pass

    markers = (
        "odi - walkin cooler",
        "cooler doors",
        "egl_open_wire_shelving",
        "odi - camshelving",
        "walk_in_door-elt",
        "wtz-linear-vapor-tight",
    )
    for m in markers:
        if m in t_name or m in f_name:
            return True
    return False


NL = chr(10)
RELOCATION_TOL_FT = 1.0 / 12.0  # moves smaller than 1" are treated as "not moved"


def measure_existing_layout(ctx):
    """Measure an existing tagged cooler against the layout the tool would generate.

    Returns:
      box_origin       exterior front-left corner (from the LEFT/RIGHT walls) so the
                       rebuilt box stays put even if the doors were moved
      bank_left_jamb   measured door-bank offset from the inside face of the left wall
      bank_shift_ft    how far that differs from the nearest standard hinge offset
      old_clear_w      measured clear width of the box
      side_door_v      side walk-in door position (depth from the box front)
      side_shift_ft    how far it sits off the centre of its wall
    """
    out = {}
    rv = ctx["right_vec"]
    bv = ctx["back_vec"]
    by_role, second = {}, {}
    for eid in ctx.get("delete_ids", []):
        el = doc.GetElement(eid)
        if el is None:
            continue
        _, role = _parse_cooler_tag(el)
        if role:
            (second if wing_of(el) else by_role).setdefault(role, el)
    if second.get("DOOR_CW") is not None:
        return _measure_l(ctx, by_role, second)

    left = by_role.get("LEFT_WALL")
    right = by_role.get("RIGHT_WALL")
    front = by_role.get("FRONT_WALL")
    if not isinstance(left, Wall):
        left = None                     # its panel is a neighbour's (shared): measure from the front wall
    if left is None and not isinstance(front, Wall):
        return out
    try:
        panel_t = (left or front).Width
        half_t = 0.5 * panel_t
        lc = (left or right if isinstance(right, Wall) else left)
        lc = lc.Location.Curve if lc is not None else None
        ds = ctx["door_start_pt"]

        def v_of(p):
            return (p - ds).DotProduct(bv)

        if left is not None:
            front_l = min((lc.GetEndPoint(0), lc.GetEndPoint(1)), key=v_of)
        else:
            fc = front.Location.Curve
            front_l = min((fc.GetEndPoint(0), fc.GetEndPoint(1)), key=lambda p: (p - ds).DotProduct(rv))
        box_origin = XYZ(
            front_l.X - rv.X * half_t - bv.X * half_t,
            front_l.Y - rv.Y * half_t - bv.Y * half_t,
            front_l.Z,
        )
        out["box_origin"] = box_origin
        out["old_panel_t"] = panel_t

        def u_of(p):
            return (p - box_origin).DotProduct(rv)

        # Door bank: door_start_u = panel_t + left_jamb
        left_jamb = u_of(ds) - panel_t
        out["bank_left_jamb"] = left_jamb
        nearest = min(HINGE_SIDE_OPTIONS, key=lambda o: abs(o.left_ft - left_jamb))
        out["bank_shift_ft"] = left_jamb - nearest.left_ft
        if right is not None and isinstance(right, Wall):
            ext_w = u_of(right.Location.Curve.Evaluate(0.5, True)) + half_t
            out["old_clear_w"] = ext_w - 2.0 * panel_t
        elif isinstance(front, Wall):
            out["old_clear_w"] = front.Location.Curve.Length - panel_t

        # Side walk-in door: generated centred on its wall
        sd = by_role.get("SIDE_DOOR")
        if sd is not None:
            pt = _get_element_xy(sd)
            if pt is not None:
                v_sd = (pt - box_origin).DotProduct(bv)
                out["side_door_v"] = v_sd
                if lc is not None:
                    out["side_shift_ft"] = v_sd - 0.5 * (lc.Length + panel_t)
    except Exception:
        pass
    return out


def _measure_l(ctx, one, two):
    """measure_existing_layout for an L, from its walls: {"box_origin", "old_panel_t", "l"}; l: turn, face (as the window's
    keys), outer (world point of the outer corner), counts, depths (clear), hinge, shifts of the two door banks to
    the right, and the entry door: entry (wing index), entry_b, entry_shift. one, two: {role: element} of the wings."""
    rv, bv, o = ctx["right_vec"], ctx["back_vec"], ctx["door_start_pt"]
    end1 = one.get("RIGHT_WALL") or one.get("LEFT_WALL")
    end2 = two.get("RIGHT_WALL") or two.get("LEFT_WALL")
    if any(not isinstance(w, Wall) for w in (end1, end2, one.get("DOOR_CW"), two.get("BACK_WALL"))):
        return {}
    t = end1.Width
    h = 0.5 * t

    def ends(wall):
        c = wall.Location.Curve
        return c.GetEndPoint(0), c.GetEndPoint(1)

    def mid_u(wall):
        p, q = ends(wall)
        return (0.5 * (p + q) - o).DotProduct(rv)

    def at(u, v):
        return XYZ(o.X + rv.X * u + bv.X * v, o.Y + rv.Y * u + bv.Y * v, o.Z)
    turn = "left" if one.get("RIGHT_WALL") is not None else "right"
    face = _curtain_exterior_vec(two["DOOR_CW"])
    inside = (face is not None and face.DotProduct(rv) > 0.0) == (turn == "left")
    v0, d1 = min((p - o).DotProduct(bv) for p in ends(end1)) - h, end1.Location.Curve.Length + t
    side = two["BACK_WALL"] if inside else two["DOOR_CW"]
    if turn == "left":
        u0, u1 = mid_u(side) - h, mid_u(end1) + h
    else:
        u0, u1 = mid_u(end1) - h, mid_u(side) + h

    def gap(cw, end):
        """Solid panel between a door bank and its wing's end wall."""
        d, p = cw.Location.Curve.Direction, end.Location.Curve.GetEndPoint(0)
        return min(abs((p - q).DotProduct(d)) for q in ends(cw)) - h
    # wing 1's free end is on its right for a left turn; wing 2's on its left
    far = ("right_ft", "left_ft") if turn == "left" else ("left_ft", "right_ft")
    gaps = [gap(one["DOOR_CW"], end1), gap(two["DOOR_CW"], end2)]
    hinge = min(HINGE_SIDE_OPTIONS, key=lambda x: sum(abs(getattr(x, a) - g) for a, g in zip(far, gaps)))
    off = [g - getattr(hinge, a) for a, g in zip(far, gaps)]
    out = {"turn": turn, "face": "inside" if inside else "outside",
           "outer": at(u0 if turn == "left" else u1, v0 + d1 if inside else v0),
           "counts": [len(list(x["DOOR_CW"].CurtainGrid.GetVGridLineIds())) + 1 for x in (one, two)],
           "depths": [x.Location.Curve.Length - t for x in (end1, end2)],
           "hinge": hinge,
           "shifts": [-off[0] if turn == "left" else off[0], off[1] if turn == "left" else -off[1]],
           "gaps": gaps,
           "entry": None, "entry_b": None, "entry_shift": None}
    for k, x, end in ((0, one, end1), (1, two, end2)):
        pt = _get_element_xy(x["SIDE_DOOR"]) if x.get("SIDE_DOOR") is not None else None
        if pt is None:
            continue
        d, front = end.Location.Curve.Direction, x["DOOR_CW"].Location.Curve.GetEndPoint(0)
        b = abs((XYZ(pt.X, pt.Y, 0.0) - XYZ(front.X, front.Y, 0.0)).DotProduct(d)) + h
        out.update(entry=k, entry_b=b, entry_shift=b - 0.5 * (end.Location.Curve.Length + t))
    return {"box_origin": at(u0, v0), "old_panel_t": t, "l": out}


def describe_relocations(ctx):
    """Human-readable notes for doors that were moved away from the generated layout."""
    notes = []
    ell = ctx.get("l")
    if ell:
        for k, x in enumerate(ell["shifts"]):
            if abs(x) > RELOCATION_TOL_FT:
                notes.append("Display doors of wing {0} are {1} {2} of the standard position.".format(
                    k + 1, format_feet_inches(abs(x)), "right" if x > 0 else "left"))
        x = ell["entry_shift"]
        if x is not None and abs(x) > RELOCATION_TOL_FT:
            notes.append("Entry door is {0} {1} of the wall centre.".format(
                format_feet_inches(abs(x)), "toward the back" if x > 0 else "toward the front"))
        return notes
    shift = ctx.get("bank_shift_ft")
    if shift is not None and abs(shift) > RELOCATION_TOL_FT:
        notes.append("Display doors are {0} {1} of the standard hinge-side position.".format(
            format_feet_inches(abs(shift)), "right" if shift > 0 else "left"))
    s_shift = ctx.get("side_shift_ft")
    if s_shift is not None and abs(s_shift) > RELOCATION_TOL_FT:
        notes.append("Side walk-in door is {0} {1} of the wall centre.".format(
            format_feet_inches(abs(s_shift)), "toward the back" if s_shift > 0 else "toward the front"))
    return notes


def _arranged_part(vm, kinds):
    """() when nothing of these kinds was arranged by hand (so an older signature stays the same), else its record."""
    a = AR.state(vm)
    moves = sorted((k, tuple(round(x, 3) for x in v)) for k, v in a["moves"].items() if AR.kind_of(k) in kinds)
    out = sorted(k for k in a["out"] if AR.kind_of(k) in kinds)
    return (repr((moves, out)),) if (moves or out) else ()


def _l_lengths(vm):
    """What sets an L's wing lengths and door places: the actual lengths and shifts (so a held area that comes out the
    same is not a change)."""
    try:
        ws = SH.wings(vm)
    except SH.ShapeError:
        return None
    return tuple((round(w.length, 3), round(w.left, 3), round(w.right, 3)) for w in ws)


def _shifts_from_design(vm, ell):
    """An L's measured door shifts, against the design stored with it (its wing lengths and typed shifts) instead of
    the hinge side's jambs: a longer wing or a typed shift is not a move by hand."""
    gaps = ell.get("gaps")
    if not gaps:
        return
    keep, vm.keep_door_layout = getattr(vm, "keep_door_layout", None), None
    try:
        ws = SH.wings(vm)
    except SH.ShapeError:
        ws = []
    finally:
        vm.keep_door_layout = keep
    if len(ws) != 2:
        return
    k = ell.get("entry")
    if k is not None and ell.get("entry_b") is not None and k < len(ws) and ws[k].entry:
        ell["entry_shift"] = ell["entry_b"] - ws[k].entry_b      # from where the design puts it (Entry door place)
    shifts = []
    for w, g in zip(ws, gaps):
        far = w.right if w.far == "Right" else w.left           # the jamb at the wing's free end, as designed
        shifts.append(far - g if w.far == "Right" else g - far)
    ell["shifts"] = shifts


def _bank_shift_from_design(vm, ctx):
    """A rectangle's measured door bank move, against the design stored with it (a typed Doors shift is not a move)."""
    keep, vm.keep_door_layout = getattr(vm, "keep_door_layout", None), None
    try:
        ws = SH.wings(vm)
    except SH.ShapeError:
        ws = []
    finally:
        vm.keep_door_layout = keep
    if len(ws) == 1:
        ctx["bank_shift_ft"] = ctx["bank_left_jamb"] - ws[0].left
        if ctx.get("side_door_v") is not None and ws[0].entry:
            ctx["side_shift_ft"] = ctx["side_door_v"] - ws[0].entry_b


def kept_layout_l(ell):
    """vm.keep_door_layout of an L whose doors the user moved (only real moves: measuring noise is not one)."""
    def real(x):
        return x if x is not None and abs(x) > RELOCATION_TOL_FT else None
    return {"shifts": [real(x) or 0.0 for x in ell["shifts"]],
            "entry_b": ell["entry_b"] if real(ell["entry_shift"]) is not None else None}


def tagged_elements(cooler_id):
    """Every element whose Comments carry this cooler's tag (a parameter filter, so it stays quick in big models)."""
    pid = ElementId(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS)
    text = "ODI_COOLER_ID={0}".format(cooler_id)
    try:
        rule = ParameterFilterRuleFactory.CreateContainsRule(pid, text)
    except TypeError:                                   # before Revit 2023
        rule = ParameterFilterRuleFactory.CreateContainsRule(pid, text, False)
    col = FilteredElementCollector(doc).WhereElementIsNotElementType().WherePasses(ElementParameterFilter(rule))
    # a pipe's or fitting's centre line shows its owner's Comments too: it has a subcategory, and goes with its owner
    return [el for el in col if _parse_cooler_tag(el)[0] == cooler_id
            and not (el.Category is not None and el.Category.Parent is not None)]


def _plan_point(el):
    """Representative point of an element, reference plane or group (its middle), or None."""
    if isinstance(el, ReferencePlane):
        return (el.BubbleEnd + el.FreeEnd) * 0.5
    bb = el.get_BoundingBox(None)
    return (bb.Min + bb.Max) * 0.5 if bb is not None else None


def _extras_of(group, cooler_id):
    """Ids tagged with the cooler but outside its group: roof unit and plane, pipes, clearances. A copied cooler
    carries the same id: the other copies' members are left alone, and each loose element goes with the nearest."""
    groups, loose = {get_id_val(group.Id): group}, []
    for el in tagged_elements(cooler_id):
        gid = getattr(el, "GroupId", ElementId.InvalidElementId)
        if gid is None or gid == ElementId.InvalidElementId:
            loose.append(el)
        elif isinstance(doc.GetElement(gid), Group):
            groups[get_id_val(gid)] = doc.GetElement(gid)
    loose += [rp for rp in FilteredElementCollector(doc).OfClass(ReferencePlane)
              if rp.Name == roof_plane_name(cooler_id)]
    if len(groups) == 1:
        return [el.Id for el in loose]
    centres = dict((k, _plan_point(g)) for k, g in groups.items())

    def nearest(el):
        p = _plan_point(el)
        if p is None:
            return None
        return min((k for k in centres if centres[k] is not None),
                   key=lambda k: math.hypot(centres[k].X - p.X, centres[k].Y - p.Y))
    return [el.Id for el in loose if nearest(el) == get_id_val(group.Id)]


def _own_copy(els, anchor):
    """(owns, copies): a cooler that was copied carries one id twice; every copy has its own floor, and a part goes
    with the floor it stands on or is nearest to. owns(el): it belongs to the copy the anchor element is part of."""
    floors = [e.get_BoundingBox(None) for e in els if _parse_cooler_tag(e)[1] == "TILE_FLOOR"]
    floors = [b for b in floors if b is not None]
    if len(floors) < 2:
        return (lambda el: True), 1

    def at(el):
        p = _plan_point(el)
        if p is None:
            return None
        return min(range(len(floors)), key=lambda k: math.hypot(
            max(floors[k].Min.X - p.X, 0.0, p.X - floors[k].Max.X), max(floors[k].Min.Y - p.Y, 0.0, p.Y - floors[k].Max.Y)))
    me = at(anchor) if anchor is not None else 0
    return (lambda el: at(el) == me), len(floors)


def claim_copy(ctx):
    """Give a copied cooler an id of its own, on all its parts (its own transaction). Its named reference planes did
    not come along with the copy: Update makes them again."""
    old, new = ctx["cooler_id"], str(uuid.uuid4())[:8]
    with Transaction(doc, "Walk-In Cooler: make the copy its own unit") as t:
        t.Start()
        name = None
        for i in list(ctx["delete_ids"]) + list(ctx["extra_ids"]):
            el = doc.GetElement(i)
            p = el.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS) if el is not None else None
            txt = (p.AsString() or "") if p is not None and p.HasValue else ""
            if "ODI_COOLER_ID=" + old not in txt:
                continue
            if not p.IsReadOnly:
                p.Set(txt.replace("ODI_COOLER_ID=" + old, "ODI_COOLER_ID=" + new))
            name = name or (PM.get_text(el, PM.UNIT_NAME) or u"").replace(old, new) or None
            PM.stamp_unit(el, unit_id(new), name)
        t.Commit()
    if name:
        _unit_names[new] = name
    ctx["cooler_id"], ctx["copies"], ctx["claimed"] = new, 1, True
    return new


def detect_existing_cooler_selection(sel_ids=None):
    """The cooler Group or Curtain Wall (grouped or ungrouped) among sel_ids, by default the Revit selection."""
    if sel_ids is None:
        sel_ids = list(uidoc.Selection.GetElementIds())
    if not sel_ids:
        return None

    group = None
    door_wall = None
    tagged_cid = None
    anchor, copies = None, 1

    for eid in sel_ids:
        el = doc.GetElement(eid)
        if el is None:
            continue
        if isinstance(el, Group):
            group = el
            break
        gid = getattr(el, "GroupId", ElementId.InvalidElementId)
        if gid is not None and gid != ElementId.InvalidElementId:
            grp_el = doc.GetElement(gid)
            if isinstance(grp_el, Group):
                group = grp_el
                break
        if isinstance(el, Wall) and el.CurtainGrid is not None:
            door_wall = anchor = el
            tagged_cid, _ = _parse_cooler_tag(el)
            break
        cid, _ = _parse_cooler_tag(el)
        if cid:
            tagged_cid, anchor = cid, anchor or el

    if group is None and tagged_cid:
        # e.g. the condensing unit (kept outside the group) was selected: edit its cooler's group
        near = _plan_point(doc.GetElement(sel_ids[0]))
        found = {}
        for el in tagged_elements(tagged_cid):
            gid = getattr(el, "GroupId", ElementId.InvalidElementId)
            if gid is not None and gid != ElementId.InvalidElementId and isinstance(doc.GetElement(gid), Group):
                found[get_id_val(gid)] = doc.GetElement(gid)
        if found:
            group = min(found.values(), key=lambda g: _plan_point(g).DistanceTo(near) if near is not None else 0.0)

    delete_ids = []
    extra_ids = []
    is_grouped = False
    back_wall_el = None

    if group is not None:
        is_grouped = True
        for mid in group.GetMemberIds():
            m_el = doc.GetElement(mid)
            if m_el is None:
                continue
            delete_ids.append(mid)
            m_cid, role = _parse_cooler_tag(m_el)
            if m_cid and not tagged_cid:
                tagged_cid = m_cid  # keep the same cooler id across updates
            if isinstance(m_el, Wall):
                if m_el.CurtainGrid is not None and (role == "DOOR_CW" and not wing_of(m_el) or door_wall is None):
                    door_wall = m_el
                elif role == "BACK_WALL" and not wing_of(m_el):
                    back_wall_el = m_el
        # Roof equipment and its reference plane live outside the group (the plane is the user's to move)
        if tagged_cid:
            extra_ids = _extras_of(group, tagged_cid)
    elif tagged_cid:
        # Collect all ungrouped elements across the model sharing this ODI_COOLER_ID (of this copy of it)
        every = tagged_elements(tagged_cid)
        owns, copies = _own_copy(every, anchor)
        if copies > 1 and door_wall is not None and wing_of(door_wall):
            door_wall = None
        for el in every:
            if not owns(el):
                continue
            role = _parse_cooler_tag(el)[1]
            delete_ids.append(el.Id)
            if isinstance(el, Wall):
                if el.CurtainGrid is not None and (role == "DOOR_CW" and not wing_of(el) or door_wall is None):
                    door_wall = el
                elif role == "BACK_WALL" and not wing_of(el):
                    back_wall_el = el
        # Door-light reference plane can't carry a comment tag; it is matched by name
        plane_names = (door_light_plane_name(tagged_cid), door_light_plane_name(tagged_cid, 1), roof_plane_name(tagged_cid))
        for rp in FilteredElementCollector(doc).OfClass(ReferencePlane):
            if rp.Name in plane_names and owns(rp):
                delete_ids.append(rp.Id)
    elif door_wall is not None:
        delete_ids.append(door_wall.Id)

    if door_wall is None:
        return None

    # Derive local coordinate vectors from the selected Curtain Wall (verified against opposite back_wall if present)
    outward_vec = _curtain_exterior_vec(door_wall)
    if outward_vec is None:
        outward_vec = XYZ(0.0, -1.0, 0.0)
    back_vec = XYZ(-outward_vec.X, -outward_vec.Y, 0.0).Normalize()

    if back_wall_el is not None:
        try:
            dm = door_wall.Location.Curve.Evaluate(0.5, True)
            bm = back_wall_el.Location.Curve.Evaluate(0.5, True)
            to_back = XYZ(bm.X - dm.X, bm.Y - dm.Y, 0.0)
            if to_back.GetLength() > 1e-6 and to_back.DotProduct(back_vec) < 0.0:
                back_vec = XYZ(-back_vec.X, -back_vec.Y, 0.0).Normalize()
        except Exception:
            pass

    right_vec = back_vec.CrossProduct(XYZ.BasisZ).Normalize()

    curve = door_wall.Location.Curve
    p0 = curve.GetEndPoint(0)
    p1 = curve.GetEndPoint(1)
    door_start_pt = p0 if p0.DotProduct(right_vec) <= p1.DotProduct(right_vec) else p1
    door_bank_len = curve.Length

    # If ungrouped and untagged (or only curtain wall selected), scan nearby view elements inside cooler footprint
    if not is_grouped and not tagged_cid and doc.ActiveView is not None:
        seen = set([get_id_val(i) for i in delete_ids])
        for el in FilteredElementCollector(doc, doc.ActiveView.Id).WhereElementIsNotElementType():
            if get_id_val(el.Id) in seen:
                continue
            if not _is_nearby_cooler_element(el):
                continue
            pt = _get_element_xy(el)
            if pt is None:
                continue
            rel = pt - door_start_pt
            u = rel.DotProduct(right_vec)
            v = rel.DotProduct(back_vec)
            if -3.0 <= u <= (door_bank_len + 3.0) and -1.5 <= v <= 20.0:
                delete_ids.append(el.Id)
                seen.add(get_id_val(el.Id))

    ctx = {
        "is_grouped": is_grouped,
        "group": group,
        "door_wall": door_wall,
        "door_start_pt": door_start_pt,
        "door_bank_len": door_bank_len,
        "right_vec": right_vec,
        "back_vec": back_vec,
        "delete_ids": delete_ids,
        "extra_ids": extra_ids,
        "cooler_id": tagged_cid or str(uuid.uuid4())[:8],
        "copies": copies,
    }
    if copies > 1 and not doc.IsModifiable and not doc.IsReadOnly:
        try:
            claim_copy(ctx)
        except Exception:
            pass
    ctx.update(measure_existing_layout(ctx))
    return ctx


def _option_by_symbol(options, symbol_id):
    """Return the CatalogOption whose symbol_id matches symbol_id, or None."""
    if symbol_id is None or symbol_id == ElementId.InvalidElementId:
        return None
    target = get_id_val(symbol_id)
    for opt in options or []:
        sid = getattr(opt, "symbol_id", None)
        if sid is not None and get_id_val(sid) == target:
            return opt
    return None


def _nearest_option(options, attr, value, tol):
    """Return the option whose numeric attribute is closest to value (within tol), or None."""
    best = None
    best_diff = None
    for opt in options or []:
        v = getattr(opt, attr, None)
        if v is None:
            continue
        diff = abs(v - value)
        if best_diff is None or diff < best_diff:
            best, best_diff = opt, diff
    if best is not None and best_diff <= tol:
        return best
    return None


def _has_circuit(elem):
    """True if a family instance is assigned to any ElectricalSystem."""
    mep = getattr(elem, "MEPModel", None)
    if mep is None:
        return False
    try:
        if hasattr(mep, "GetElectricalSystems"):
            return bool(list(mep.GetElectricalSystems() or []))
        if hasattr(mep, "ElectricalSystems"):
            return bool(list(mep.ElectricalSystems or []))
    except Exception:
        pass
    return False


def _wall_height(wall):
    p = wall.get_Parameter(BuiltInParameter.WALL_USER_HEIGHT_PARAM)
    if p and p.HasValue:
        return p.AsDouble()
    return None


def _prefill_vm_from_context(vm, ctx):
    """Prefill the ViewModel with the settings the existing cooler was built with.

    Reads back door size/count, display & side door families, panel thickness,
    ceiling height, clear depth, hinge offsets, shelving, and ceiling/door light
    families + spacing + circuit toggles from the tagged cooler elements, so that
    re-running the tool keeps the user's previous choices instead of defaults.
    """
    if not ctx or not ctx.get("door_wall"):
        return
    dw = ctx["door_wall"]

    # --- Collect existing members by role ---
    by_role = {}
    untagged_lights = []
    light_cat_val = get_id_val(ElementId(BuiltInCategory.OST_LightingFixtures))
    for eid in ctx.get("delete_ids", []):
        el = doc.GetElement(eid)
        if el is None:
            continue
        _, role = _parse_cooler_tag(el)
        if role:
            by_role.setdefault(role, []).append(el)
        else:
            cat = getattr(el, "Category", None)
            if cat is not None and get_id_val(cat.Id) == light_cat_val:
                untagged_lights.append(el)
    is_tagged = bool(by_role)

    def first(role):
        items = by_role.get(role) or []
        return min(items, key=wing_of) if items else None

    # --- Door count & size ---
    door_count = None
    grid = dw.CurtainGrid
    if grid:
        try:
            door_count = len(list(grid.GetVGridLineIds())) + 1
            if 1 <= door_count <= 50:
                vm.DoorCount = str(door_count)
            else:
                door_count = None
        except Exception:
            door_count = None

    try:
        dw_type = doc.GetElement(dw.GetTypeId())
        door_w = None
        if door_count:
            # Measured: the door bank is door_count x door width + the frame allowance. The spacing stored on the
            # type is not reliable (Revit keeps the duplicated type's value while the grid layout is "None").
            extra = frame_extra_ft(get_door_frame_mullions(dw_type))
            door_w = (ctx["door_bank_len"] - extra) / float(door_count)
            if not any(_parse_cooler_tag(doc.GetElement(i))[1] == "SIDE_DOOR" for i in ctx["delete_ids"]):
                # no entry door: one of the doors is the 36" access door
                net = ctx["door_bank_len"] - extra
                # (or none of them is: a box nobody walks into). Spacings of this version and of the one before.
                door_w = min([o.width_ft for o in vm.DoorSizeOptions] + [o.leaf_w_ft for o in vm.DoorSizeOptions],
                             key=lambda x: min(abs(door_count * x - net),
                                               abs(door_count * x + max(0.0, SH.ACCESS_CELL_FT - x) - net)))
        if door_w is None and dw_type is not None:
            p_sv = dw_type.get_Parameter(BuiltInParameter.SPACING_LENGTH_VERT)
            if p_sv and p_sv.HasValue and p_sv.AsDouble() > 0.5:
                door_w = p_sv.AsDouble()
        door_h = _wall_height(dw)
        if door_w is not None:
            candidates = list(vm.DoorSizeOptions)
            if door_h:
                # a bank made before the frame data: its spacing is the leaf width, its height the leaf height
                candidates.sort(key=lambda o: min(abs(o.width_ft - door_w) + abs(o.height_ft - door_h),
                                                  abs(o.leaf_w_ft - door_w) + abs(o.leaf_h_ft - door_h)))
            else:
                candidates.sort(key=lambda o: min(abs(o.width_ft - door_w), abs(o.leaf_w_ft - door_w)))
            vm.SelectedDoorSize = candidates[0]

        # Display door (curtain panel) family from the curtain wall type
        if dw_type is not None:
            p_panel = dw_type.get_Parameter(BuiltInParameter.AUTO_PANEL_WALL)
            if p_panel and p_panel.HasValue:
                opt = _option_by_symbol(vm.DisplayDoorFamilyOptions, p_panel.AsElementId())
                if opt is not None:
                    vm.SelectedDisplayDoorFamily = opt
    except Exception:
        pass

    # --- Panel thickness, ceiling height, clear depth (from the side/back walls) ---
    side_wall = first("LEFT_WALL") or first("RIGHT_WALL") or first("BACK_WALL")
    panel_t = vm.SelectedPanelThickness.thickness_ft
    if side_wall is not None:
        try:
            opt = _nearest_option(vm.PanelThicknessOptions, "thickness_ft", side_wall.Width, 0.5 / 12.0)
            if opt is not None:
                vm.SelectedPanelThickness = opt
                panel_t = opt.thickness_ft
        except Exception:
            pass
        h = _wall_height(side_wall)
        if h:
            opt = _nearest_option(vm.CeilingHeightOptions, "height_ft", h, 0.25)
            if opt is not None:
                vm.SelectedCeilingHeight = opt
    depth_wall = first("LEFT_WALL") or first("RIGHT_WALL")
    if depth_wall is not None:
        try:
            # Side wall runs from half_t to ext_d - half_t  =>  length = clear_d + panel_t
            clear_d = depth_wall.Location.Curve.Length - panel_t
            if clear_d > 0.5:
                vm.ClearDepthFt = "{0:.2f}".format(clear_d).rstrip("0").rstrip(".")
        except Exception:
            pass

    # --- Hinge side (left jamb length = half_t + left_jamb) ---
    lj = first("LEFT_JAMB") or first("FRONT_WALL")
    if lj is not None:
        try:
            if _parse_cooler_tag(lj)[1] == "FRONT_WALL":                 # from its left end to the first door
                c = lj.Location.Curve
                left_jamb = min((ctx["door_start_pt"] - c.GetEndPoint(k)).DotProduct(ctx["right_vec"])
                                for k in (0, 1)) - 0.5 * panel_t
            else:
                left_jamb = lj.Location.Curve.Length - 0.5 * panel_t
            opt = _nearest_option(vm.HingeSideOptions, "left_ft", left_jamb, 0.2)
            if opt is not None:
                vm.SelectedHingeSide = opt
        except Exception:
            pass

    # --- Side walk-in door: wall side + family ---
    sd = first("SIDE_DOOR")
    if sd is not None:
        try:
            pt = _get_element_xy(sd)
            if pt is not None:
                u = (pt - ctx["door_start_pt"]).DotProduct(ctx["right_vec"])
                side = "Left" if u < 0.5 * ctx["door_bank_len"] else "Right"
                for opt in vm.SideDoorOptions:
                    if getattr(opt, "wall", None) == side:
                        vm.SelectedSideDoor = opt
                        break
            opt = _option_by_symbol(vm.SideDoorFamilyOptions, sd.Symbol.Id)
            if opt is not None:
                vm.SelectedSideDoorFamily = opt
        except Exception:
            pass
    elif is_tagged:
        for opt in vm.SideDoorOptions:
            if getattr(opt, "wall", "x") is None:
                vm.SelectedSideDoor = opt
                break

    # --- L-shape: turn, side of the doors, wing 2 and the entry door's wing ---
    ell = ctx.get("l")
    if ell:
        vm.select_key("Shape", "L")
        vm.select_key("Turn", ell["turn"])
        vm.select_key("DoorsFace", ell["face"])
        vm.select_key("EntryEnd", "none" if ell["entry"] is None else str(ell["entry"] + 1))
        vm.SelectedHingeSide = ell["hinge"]
        vm.DoorCount2 = str(ell["counts"][1])
        d1, d2 = ell["depths"]
        vm.ClearDepthFt = "{0:.4f}".format(d1).rstrip("0").rstrip(".")
        vm.ClearDepth2Ft = "" if abs(d1 - d2) < 1.0 / 192.0 else "{0:.4f}".format(d2).rstrip("0").rstrip(".")

    # --- Back wall shelving ---
    if is_tagged:
        vm.AddBackShelving = bool(by_role.get("SHELVING"))

    # --- Camshelving behind the doors: depth, height, shelf mix from the type ---
    if is_tagged:
        door_shelves = by_role.get("DOOR_SHELF") or []
        vm.AddDoorShelving = bool(door_shelves)
        if door_shelves:
            try:
                sym = doc.GetElement(door_shelves[0].GetTypeId())
                d_in = sym.LookupParameter("Depth").AsDouble() * 12.0
                h_in = sym.LookupParameter("Height").AsDouble() * 12.0
                opt = _nearest_option(vm.ShelfDepthOptions, "depth_in", d_in, 0.6)
                if opt is not None:
                    vm.SelectedShelfDepth = opt
                opt = _nearest_option(vm.ShelfHeightOptions, "height_in", h_in, 0.6)
                if opt is not None:
                    vm.SelectedShelfHeight = opt
                code = get_element_name(sym)[9:]  # CPU243072 + V4
                for opt in vm.ShelfMixOptions:
                    if opt.code == code:
                        vm.SelectedShelfMix = opt
                        break
            except Exception:
                pass

    # --- Ceiling lights: family, spacing, circuit ---
    ceil_lights = by_role.get("CEIL_LIGHT") or ([] if is_tagged else untagged_lights)
    if ceil_lights:
        vm.AddLights = True
        try:
            opt = _option_by_symbol(vm.LightingFamilyOptions, ceil_lights[0].Symbol.Id)
            if opt is not None:
                vm.SelectedLightingFamily = opt
        except Exception:
            pass
        vm.CreateCircuit = any(_has_circuit(l) for l in ceil_lights)
        # Pick the spacing whose layout reproduces the existing fixture count
        try:
            n = vm.get_parsed_door_count()
            cd = vm.get_parsed_clear_depth_ft()
            if ell:
                ws = SH.wings(vm)
                matches = [o for o in vm.LightSpacingOptions
                           if sum(len(LY.light_points(w, o.spacing_ft)) for w in ws) == len(ceil_lights)]
                if matches and vm.SelectedLightSpacing not in matches:
                    vm.SelectedLightSpacing = matches[0]
            elif n and cd:
                hs = vm.SelectedHingeSide
                clear_w = n * vm.SelectedDoorSize.width_ft + vm.FrameExtraFt + hs.left_ft + hs.right_ft
                matches = [
                    o for o in vm.LightSpacingOptions
                    if len(compute_light_offsets(clear_w, cd, o.spacing_ft)) == len(ceil_lights)
                ]
                if matches and vm.SelectedLightSpacing not in matches:
                    vm.SelectedLightSpacing = matches[0]
        except Exception:
            pass
    elif is_tagged:
        vm.AddLights = False

    # --- Door mullion lights: family, circuit ---
    door_lights = by_role.get("DOOR_LIGHT") or []
    if door_lights:
        vm.AddDoorLights = True
        try:
            opt = _option_by_symbol(vm.DoorLightingFamilyOptions, door_lights[0].Symbol.Id)
            # The built-in light replaces our own ODI family and the old auto-picked WTZ vapor-tight fixture
            # (a ceiling fixture that lay sideways on the mullion plane).
            if door_lights[0].Symbol.FamilyName in (doorlight_family.FAMILY_NAME, "WTZ-Linear-Vapor-Tight"):
                opt = next((o for o in vm.DoorLightingFamilyOptions if getattr(o, "builtin", False)), opt)
            if opt is not None:
                vm.SelectedDoorLightingFamily = opt
        except Exception:
            pass
        vm.CreateDoorLightCircuit = any(_has_circuit(l) for l in door_lights)
    elif is_tagged:
        vm.AddDoorLights = False

    # --- Box-top door-light outlets: family and lights per outlet ---
    # Coolers built before outlets existed have none; keep the default (on) for them.
    outlets = by_role.get("DOOR_OUTLET") or []
    if outlets:
        vm.AddDoorOutlets = True
        try:
            opt = _option_by_symbol(vm.ReceptacleFamilyOptions, outlets[0].Symbol.Id)
            if opt is not None:
                vm.SelectedReceptacleFamily = opt
        except Exception:
            pass
        rows = [len([x for x in door_lights if wing_of(x) == k]) for k in (0, 1)]
        if door_lights and sum(outlet_count(n, vm.get_parsed_lights_per_outlet()) for n in rows if n) != len(outlets):
            vm.LightsPerOutlet = str(int(math.ceil(len(door_lights) / float(len(outlets)))))


def _find_existing_circuits(elem_ids):
    """Detect existing ElectricalSystems on cooler lighting fixtures so circuits stay untouched."""
    ceil_sys = None
    door_sys = None
    ceil_light_ids = []
    door_light_ids = []
    for eid in elem_ids:
        el = doc.GetElement(eid)
        if el is None:
            continue
        mep = getattr(el, "MEPModel", None)
        if mep is None:
            continue
        systems = []
        try:
            if hasattr(mep, "GetElectricalSystems"):
                systems = list(mep.GetElectricalSystems() or [])
            elif hasattr(mep, "ElectricalSystems"):
                systems = list(mep.ElectricalSystems or [])
        except Exception:
            systems = []
        if not systems:
            continue
        _, role = _parse_cooler_tag(el)
        if role in EQUIPMENT_ROLES:
            continue   # unit coolers / condensing unit: see _equipment_circuits
        if role in ("DOOR_LIGHT", "DOOR_OUTLET"):
            door_light_ids.append(eid)
            if door_sys is None:
                door_sys = systems[0]
        else:
            ceil_light_ids.append(eid)
            if ceil_sys is None:
                ceil_sys = systems[0]
    return ceil_sys, door_sys, ceil_light_ids, door_light_ids


def _reconcile_circuit(placed_ids, existing_sys, old_ids, enabled, groups=None):
    """Preserve existing ElectricalSystem if present; otherwise create a new PowerCircuit."""
    if existing_sys is not None:
        # Attach new fixtures to the existing circuit before deleting old fixtures
        if placed_ids.Count > 0:
            try:
                es = doc.Application.Create.NewElementSet()
                for lid in placed_ids:
                    el = doc.GetElement(lid)
                    if el is not None:
                        es.Insert(el)
                existing_sys.AddToCircuit(es)
                del_old = List[ElementId]()
                for oid in old_ids:
                    if doc.GetElement(oid) is not None:
                        del_old.Add(oid)
                if del_old.Count > 0:
                    doc.Delete(del_old)
                return "Preserved existing circuit ({0} fixture(s))".format(placed_ids.Count)
            except Exception:
                # Leave existing circuit and its fixtures untouched rather than breaking it
                return "Existing circuit left untouched"
        return "Existing circuit left untouched"

    if groups:
        return _create_grouped_circuits(groups, enabled)
    return _create_chunked_circuits(placed_ids, enabled)


def _systems_of(elem):
    mep = getattr(elem, "MEPModel", None) if elem is not None else None
    if mep is None:
        return []
    try:
        if hasattr(mep, "GetElectricalSystems"):
            return list(mep.GetElectricalSystems() or [])
        return list(mep.ElectricalSystems or [])
    except Exception:
        return []


def _kept_circuit_status(kept_ids, enabled):
    """Ceiling lights kept on Update: leave their circuits alone; circuit them only if they have none."""
    if any(_systems_of(doc.GetElement(i)) for i in kept_ids):
        return "existing circuit(s) kept unchanged"
    if enabled and kept_ids:
        return _create_chunked_circuits(List[ElementId](kept_ids), True)
    return "kept, not circuited"


def _kept_door_circuits(lights_of, kept_outlets, new_groups, enabled):
    """Door lights (each wing's (position, id)) kept on Update. Circuits that exist stay as they are; a re-made box-top
    outlet joins the circuit of its group's lights; groups without any circuit get one when circuits are wanted."""
    if kept_outlets or not new_groups:
        ids = [lid for row in lights_of for _u, lid in row] + [o.Id for o in kept_outlets]
        if any(_systems_of(doc.GetElement(i)) for i in ids):
            return "existing circuit(s) kept unchanged"
        if not enabled:
            return "kept, not circuited"
        groups, loose = [], []
        for k, row in enumerate(lights_of):
            lights = [lid for _u, lid in sorted(row, key=lambda x: x[0])]
            # outlets in the order of the lights they stand over
            at = [getattr(doc.GetElement(lights[0]).Location, "Point", XYZ.Zero)] if lights else [XYZ.Zero]
            outs = sorted((o for o in kept_outlets if wing_of(o) == k),
                          key=lambda o: getattr(o.Location, "Point", XYZ.Zero).DistanceTo(at[0]))
            if outs:
                per = int(math.ceil(len(lights) / float(len(outs))))
                groups += [(lights[i * per:(i + 1) * per], outs[i].Id) for i in range(len(outs))]
            else:
                loose += lights
        if groups:
            return _create_grouped_circuits(groups + ([(loose, None)] if loose else []), True)
        return _create_chunked_circuits(List[ElementId](loose), True)
    joined = 0
    made = []
    for light_ids, outlet_id in new_groups:
        sys_ = None
        for lid in light_ids:
            got = _systems_of(doc.GetElement(lid))
            if got:
                sys_ = got[0]
                break
        if sys_ is not None and outlet_id is not None:
            try:
                es = doc.Application.Create.NewElementSet()
                es.Insert(doc.GetElement(outlet_id))
                sys_.AddToCircuit(es)
                joined += 1
            except Exception:
                pass
        elif sys_ is None and enabled:
            made.append((light_ids, outlet_id))
    msg = "existing circuit(s) kept; {0} new outlet(s) added to them".format(joined)
    if made:
        msg += "; " + _create_grouped_circuits(made, True)
    return msg


def _create_grouped_circuits(groups, enabled):
    """Create one PowerCircuit per group, e.g. 8 door lights + the box-top outlet feeding them.

    If Revit refuses a group (e.g. the outlet's connector doesn't match the
    lights'), that group is retried with the lights only.
    """
    if not enabled:
        return "Not requested"
    made = 0
    total = 0
    errors = []
    for light_ids, outlet_id in groups:
        ids = list(light_ids) + ([outlet_id] if outlet_id is not None else [])
        if not ids:
            continue
        batch = List[ElementId](ids)
        status = _create_power_circuit(batch, True)
        if not status.startswith("Created") and outlet_id is not None and light_ids:
            errors.append("outlet not circuited ({0})".format(status))
            batch = List[ElementId](list(light_ids))
            status = _create_power_circuit(batch, True)
        if status.startswith("Created"):
            made += 1
            total += batch.Count
        else:
            errors.append(status)
    msg = "{0} circuit(s) for {1} element(s), one per outlet group".format(made, total)
    if errors:
        msg += "; " + errors[0]
    return msg


def _active_design_option_name():
    """Name of the active design option, or None when editing the main model."""
    try:
        from Autodesk.Revit.DB import DesignOption
        oid = DesignOption.GetActiveDesignOptionId(doc)
        if oid is None or oid == ElementId.InvalidElementId:
            return None
        opt = doc.GetElement(oid)
        return opt.Name if opt is not None else "?"
    except Exception:
        return None


MAX_FIXTURES_PER_CIRCUIT = 8


def _create_chunked_circuits(fixture_ids, enabled, chunk=MAX_FIXTURES_PER_CIRCUIT):
    """Create one PowerCircuit per `chunk` fixtures (default 8)."""
    if not enabled:
        return "Not requested"
    ids = list(fixture_ids)
    if not ids:
        return "Skipped (no fixtures placed)"
    made = 0
    errors = []
    for i in range(0, len(ids), chunk):
        batch = List[ElementId]()
        for eid in ids[i:i + chunk]:
            batch.Add(eid)
        status = _create_power_circuit(batch, True)
        if status.startswith("Created"):
            made += 1
        else:
            errors.append(status)
    msg = "{0} circuit(s) for {1} fixture(s) (max {2}/circuit)".format(made, len(ids), chunk)
    if errors:
        msg += "; " + errors[0]
    return msg


def _host_face_ref(host, want_normal):
    """Return (Reference, Face) of the host planar face whose normal best matches want_normal."""
    opt = Options()
    opt.ComputeReferences = True
    best = None
    best_dot = 0.5
    best_area = 0.0
    try:
        geo = host.get_Geometry(opt)
    except Exception:
        return None, None
    if geo is None:
        return None, None
    stack = list(geo)
    while stack:
        g = stack.pop()
        if isinstance(g, GeometryInstance):
            try:
                stack.extend(list(g.GetInstanceGeometry()))
            except Exception:
                pass
            continue
        if not isinstance(g, Solid) or g.Faces.Size == 0:
            continue
        for f in g.Faces:
            if not isinstance(f, PlanarFace) or f.Reference is None:
                continue
            d = f.FaceNormal.DotProduct(want_normal)
            if d > best_dot or (abs(d - best_dot) < 1e-6 and f.Area > best_area):
                best, best_dot, best_area = f, d, f.Area
    if best is None:
        return None, None
    return best.Reference, best


def _place_on_face(symbol, host, want_normal, target_pt, ref_dir):
    """Place a face-based (WorkPlaneBased) family on the host face nearest to want_normal."""
    ref, face = _host_face_ref(host, want_normal)
    if ref is None:
        return None
    try:
        proj = face.Project(target_pt)
        pt = proj.XYZPoint if proj is not None else target_pt
    except Exception:
        pt = target_pt
    return doc.Create.NewFamilyInstance(ref, pt, ref_dir, symbol)


def _place_hosted(symbol, host, want_normal, target_pt, ref_dir, level, fallback_elev, frame=None):
    """Place a family on a host surface: face-based, host-based, or level-based fallback."""
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()
    ptype = symbol.Family.FamilyPlacementType
    if ptype == FamilyPlacementType.WorkPlaneBased and host is not None:
        inst = _place_on_face(symbol, host, want_normal, target_pt, ref_dir)
        if inst is not None:
            return inst
    if ptype == FamilyPlacementType.OneLevelBasedHosted and host is not None:
        try:
            return doc.Create.NewFamilyInstance(target_pt, symbol, host, level, StructuralType.NonStructural)
        except Exception:
            pass
    pt = XYZ(target_pt.X, target_pt.Y, level.Elevation)
    inst = doc.Create.NewFamilyInstance(pt, symbol, level, StructuralType.NonStructural)
    p = inst.get_Parameter(BuiltInParameter.INSTANCE_ELEVATION_PARAM)
    if p and not p.IsReadOnly:
        p.Set(fallback_elev)
    if frame is not None:
        frame.rotate_instance(inst, pt)
    return inst


def _place_safety(vm, cooler_id, host, wf, out_uv, out_n, in_uv, mid, level, z0, ceil_h, created):
    """The safety devices by the way in (device_family): the high-temperature alarm outside above the switch; inside,
    the emergency light over the door side and, for a freezer, the lighted alarm button at 48 in and the heated
    pressure-relief port high on the same panel. The alarm and the port heater share one 120 V circuit; the emergency
    light has its own, to go on the emergency panel. Returns the status text."""
    freezer = vm.SelectedBoxType.key == "freezer"
    inward = XYZ(-out_n.X, -out_n.Y, 0.0)
    rows = [("ALARM", device_family.ALARM_FAMILY, out_uv, out_n, device_family.ALARM_AFF_FT),
            ("EMERGENCY_LIGHT", device_family.EMERGENCY_FAMILY, in_uv, inward,
             ceil_h - device_family.EMERGENCY_BELOW_CEILING_FT)]
    if freezer:
        rows += [("BUTTON", device_family.BUTTON_FAMILY, in_uv, inward, device_family.BUTTON_AFF_FT),
                 ("RELIEF_PORT", device_family.RELIEF_FAMILY, out_uv, out_n,
                  ceil_h - device_family.RELIEF_BELOW_CEILING_FT)]
    placed, said = {}, []
    for role, fam, uv, facing, aff in rows:
        sym = _find_symbol_by_family(fam)
        if sym is None:
            said.append(u"{0} skipped (no family)".format(ROLE_NAMES[role]))
            continue
        try:
            dev = _place_device(sym, wf.to_world(uv[0], uv[1], z0), facing, level, aff)
            _tag_element(dev, cooler_id, role)
            created.Add(dev.Id)
            placed[role] = dev
        except Exception as ex:
            said.append(u"{0} skipped ({1})".format(ROLE_NAMES[role], ex))
    if placed:
        said.insert(0, u", ".join(ROLE_NAMES[r] for r in ("ALARM", "BUTTON", "RELIEF_PORT", "EMERGENCY_LIGHT")
                                  if r in placed))
    if getattr(vm, "CreateCircuit", False):
        for roles, what in ((("ALARM", "RELIEF_PORT"), u"alarm circuit"), (("EMERGENCY_LIGHT",), u"emergency light circuit")):
            ids = List[ElementId]([placed[r].Id for r in roles if r in placed])
            if ids.Count:
                try:
                    doc.Regenerate()
                    ElectricalSystem.Create(doc, ids, ElectricalSystemType.PowerCircuit)
                    said.append(u"{0} made".format(what))
                except Exception as ex:
                    said.append(u"{0} not made ({1})".format(what, ex))
    return u"; ".join(said) or u"Not placed"


def _place_device(symbol, face_pt, facing, level, aff_ft):
    """A device family that stands against a wall (device_family: +y away from the wall): at the wall face point,
    aff_ft above the level, looking along facing."""
    if not symbol.IsActive:
        symbol.Activate()
        doc.Regenerate()
    pt = XYZ(face_pt.X, face_pt.Y, level.Elevation)
    inst = doc.Create.NewFamilyInstance(pt, symbol, level, StructuralType.NonStructural)
    p = inst.get_Parameter(BuiltInParameter.INSTANCE_ELEVATION_PARAM)
    if p and not p.IsReadOnly:
        p.Set(face_pt.Z - level.Elevation + aff_ft)
    angle = math.atan2(facing.Y, facing.X) - 0.5 * math.pi
    if abs(angle) > 1e-9:
        ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(pt, pt + XYZ.BasisZ), angle)
    return inst


def _long_axis(inst):
    """World direction of a placed fixture's length, None when it is not clearly longer one way (not linear)."""
    tr = inst.GetTransform()
    inv = tr.Inverse
    lo, hi = [1e9, 1e9], [-1e9, -1e9]

    def walk(geom):
        for g in geom:
            if isinstance(g, GeometryInstance):
                walk(g.GetInstanceGeometry())
            elif isinstance(g, Solid) and g.Volume > 1e-9:
                for e in g.Edges:
                    for p in e.Tessellate():
                        q = inv.OfPoint(p)
                        lo[0], hi[0], lo[1], hi[1] = min(lo[0], q.X), max(hi[0], q.X), min(lo[1], q.Y), max(hi[1], q.Y)
    try:
        walk(inst.get_Geometry(Options()))
    except Exception:
        return None
    dx, dy = hi[0] - lo[0], hi[1] - lo[1]
    if dx <= 0.0 or max(dx, dy) < 1.5 * min(dx, dy):
        return None
    return tr.BasisX if dx > dy else tr.BasisY


def lights_across(insts, along_of):
    """The linear fixtures whose length is not along their aisle. along_of(inst) -> the aisle's direction."""
    out = []
    for inst in insts:
        try:
            v, a = _long_axis(inst), along_of(inst)
            if v is not None and abs(v.X * a.X + v.Y * a.Y) < 0.7:
                out.append(inst)
        except Exception:
            pass
    return out


def align_linear_lights(insts, along_of):
    """Turn the linear fixtures that lie across their aisle so that their length runs along it: a row of vapor-tight
    fixtures down a cooler's aisle is mounted end to end, never across it. Returns how many were turned."""
    if not insts:
        return 0
    doc.Regenerate()
    n = 0
    for inst in lights_across(insts, along_of):
        try:
            pt = inst.Location.Point
            v, a = _long_axis(inst), along_of(inst)
            angle = math.atan2(a.Y, a.X) - math.atan2(v.Y, v.X)
            ElementTransformUtils.RotateElement(doc, inst.Id, Line.CreateBound(pt, pt + XYZ.BasisZ), angle)
            n += 1
        except Exception:
            pass
    return n


def _unit_parts(ctx, roles):
    els = [doc.GetElement(i) for i in list(ctx["delete_ids"]) + list(ctx.get("extra_ids") or [])]
    return [e for e in els if e is not None and _parse_cooler_tag(e)[1] in roles]


def _wing_along(frame, vm):
    """along_of for lights_across: the door wall's direction of the wing a light belongs to."""
    fs = [frame.wing(w) for w in SH.wings(vm)]
    return lambda el: fs[min(wing_of(el), len(fs) - 1)].right_vec


def turn_lights(ctx, frame, vm):
    """Check tab: turn the ceiling lights that lie across the aisle. Own transaction. Returns how many."""
    with Transaction(doc, "Walk-In Cooler: turn lights along the aisle") as t:
        t.Start()
        n = align_linear_lights(_unit_parts(ctx, ("CEIL_LIGHT",)), _wing_along(frame, vm))
        t.Commit()
    return n


def moved_now(ctx, frame):
    """moved_items of the unit as it stands, each with its element under "el"."""
    out = []
    for el in _unit_parts(ctx, MOVABLE):
        for m in moved_items([el], frame):
            m["el"] = el
            out.append(m)
    return out


def reset_moves(ctx, frame):
    """Check tab: put the parts the user moved back where the layout had them. Own transaction. Returns how many."""
    n = 0
    with Transaction(doc, "Walk-In Cooler: parts back as designed") as t:
        t.Start()
        for m in moved_now(ctx, frame):
            try:
                p = _spot(m["el"])
                du, dv = _local(p, frame)
                d = frame.vec((m["gen"][0] - du, m["gen"][1] - dv))
                ElementTransformUtils.MoveElement(doc, m["el"].Id, d)
                n += 1
            except Exception:
                pass
        t.Commit()
    return n


def accept_finding(ctx, key, on=True):
    """Remember with the unit that the user leaves a Check finding as it is (or no longer does)."""
    def change(d):
        acc = [k for k in d.get("Accepted") or [] if k != key]
        d["Accepted"] = acc + [key] if on else acc
    _edit_design(ctx["door_wall"], change)


def _find_device_symbol(keywords):
    """Find a Lighting Device / Electrical Fixture symbol whose name matches any keyword."""
    for cat in (BuiltInCategory.OST_LightingDevices, BuiltInCategory.OST_ElectricalFixtures):
        for sym in FilteredElementCollector(doc).OfCategory(cat).OfClass(FamilySymbol):
            label = (getattr(sym, "FamilyName", "") + " " + get_element_name(sym)).lower()
            for kw in keywords:
                if kw in label:
                    return sym
    return None


DOOR_SHELF_GAP_FT = 1.0 / 12.0  # clearance behind the mullions / deepest door strip light

MIN_JAMB_FT = 0.5  # narrowest solid panel kept beside a relocated door bank


def get_jambs(vm, bank_w):
    """(left_jamb, right_jamb) beside the door bank.

    Normally the hinge-side catalog offsets. When the user chose to keep doors they
    had relocated (vm.keep_door_layout), the measured left offset is kept and the
    right side absorbs the rest of the existing clear width, so the box stays the
    same size; it only grows if the new door bank no longer fits.
    """
    hinge = vm.SelectedHingeSide
    keep = getattr(vm, "keep_door_layout", None)
    if not keep or keep.get("left") is None:
        sh = SH._typed(vm, "DoorShiftFt")          # Doors shift: the bank moves, the box stays (as shape._jambs)
        if not sh:
            return hinge.left_ft, hinge.right_ft
        sh = min(max(sh, MIN_JAMB_FT - hinge.left_ft), hinge.right_ft - MIN_JAMB_FT)
        return hinge.left_ft + sh, hinge.right_ft - sh
    tol = 1.0 / 64.0 / 12.0  # measured walls carry float noise; 1/64" is "exactly the minimum"
    left = max(MIN_JAMB_FT, keep["left"])
    old_clear_w = keep.get("old_clear_w")
    right = (old_clear_w - bank_w - left) if old_clear_w else hinge.right_ft
    if right < MIN_JAMB_FT - tol:
        right = hinge.right_ft  # new door bank no longer fits: box grows on the right
    else:
        right = max(right, MIN_JAMB_FT)
    return left, right


def compute_cooler_dims(vm, door_n, mullions):
    """Overall cooler dimensions (feet) for door_n doors, including the door-frame mullion allowance. An L: wing 1's,
    with what fixes wing 2 under "l_..." keys."""
    if SH.is_l(vm):
        w, w2 = SH.wings(vm, n=door_n)
        return {
            "left_jamb": w.left, "right_jamb": w.right, "bank_w": w.bank_w, "clear_w": w.clear_len, "clear_d": w.clear_d,
            "ext_w": w.length, "ext_d": w.depth, "l_length": w2.length, "l_depth": w2.depth, "l_bank0": w2.bank0,
            "l_bank_w": w2.bank_w, "l_turn": 1.0 if w.corner == "Left" else 2.0, "l_inside": 1.0 if w.inside else 2.0,
        }
    door_w = vm.SelectedDoorSize.width_ft
    panel_t = vm.SelectedPanelThickness.thickness_ft
    bank_w = (door_n * door_w) + frame_extra_ft(mullions) + SH.access(vm)[1]
    left_jamb, right_jamb = get_jambs(vm, bank_w)
    clear_w = bank_w + left_jamb + right_jamb
    clear_d = vm.get_parsed_clear_depth_ft()
    return {
        "left_jamb": left_jamb,
        "right_jamb": right_jamb,
        "bank_w": bank_w,
        "clear_w": clear_w,
        "clear_d": clear_d,
        "ext_w": clear_w + (2.0 * panel_t),
        "ext_d": clear_d + (2.0 * panel_t),
    }


def wings_for(vm, door_n, dims):
    """[shape.Wing] to build."""
    if SH.is_l(vm):
        return SH.wings(vm, n=door_n)
    panel_t = vm.SelectedPanelThickness.thickness_ft
    w = SH.Wing(0, door_n, panel_t, dims["ext_d"], dims["left_jamb"], dims["right_jamb"], dims["bank_w"])
    w.access, w.access_extra = SH.access(vm)
    side = vm.SelectedSideDoor
    if side is not None and side.wall in ("Left", "Right"):
        w.entry = side.wall
    keep = getattr(vm, "keep_door_layout", None)
    if keep and keep.get("side_door_v") is not None:
        # Keep the user's relocated position, clear of the box corners
        w.entry_b = min(max(keep["side_door_v"], panel_t + 1.5), w.depth - panel_t - 1.5)
    SH.entry_anchor(vm, w)                      # the user's own place for it wins
    return [w]


def resolve_cooler_frame(vm, origin, level, right_vec=None, back_vec=None, existing_ctx=None):
    """Local frame of the cooler.

    Update Mode anchors to the existing box walls (exterior front-left corner), so
    moved doors never drag the box along; older/partial coolers without a tagged
    left wall fall back to the existing door bank start.
    """
    panel_t = vm.SelectedPanelThickness.thickness_ft
    left_jamb = vm.SelectedHingeSide.left_ft
    z0 = level.Elevation
    rv = right_vec if right_vec is not None else XYZ(1.0, 0.0, 0.0)
    bv = back_vec if back_vec is not None else XYZ(0.0, 1.0, 0.0)
    held = existing_ctx.get("l") if existing_ctx is not None and SH.is_l(vm) else None
    if held and held["turn"] == vm.SelectedTurn.key and held["face"] == vm.SelectedDoorsFace.key:
        cu, cv = SH.outer_corner(SH.wings(vm))                     # an L keeps its outer corner when it grows
        o = held["outer"]
        origin = XYZ(o.X - rv.X * cu - bv.X * cv, o.Y - rv.Y * cu - bv.Y * cv, z0)
    elif existing_ctx is not None and existing_ctx.get("box_origin") is not None:
        origin = existing_ctx["box_origin"]
    elif existing_ctx is not None and existing_ctx.get("door_start_pt") is not None:
        ds = existing_ctx["door_start_pt"]
        origin = XYZ(
            ds.X - (rv.X * (panel_t + left_jamb)) - (bv.X * (0.5 * panel_t)),
            ds.Y - (rv.Y * (panel_t + left_jamb)) - (bv.Y * (0.5 * panel_t)),
            z0,
        )
    return CoolerFrame(XYZ(origin.X, origin.Y, z0), rv, bv)


class _QuietBuildWarnings(IFailuresPreprocessor):
    """Drops the warnings a rebuild raises on its own way to a good result: a new circuit is over Revit's default
    20 A rating until the tool sets the real breaker, and the rebuilt group is edited outside group edit mode."""
    QUIET = ("exceeding 80% of the defined rating", "changed outside group edit mode")

    def PreprocessFailures(self, accessor):
        for fm in list(accessor.GetFailureMessages()):
            try:
                if fm.GetSeverity() == FailureSeverity.Warning and any(
                        q in (fm.GetDescriptionText() or "") for q in self.QUIET):
                    accessor.DeleteWarning(fm)
            except Exception:
                pass
        return FailureProcessingResult.Continue


def _not_room_bounding(*walls):
    """The room the cooler stands in stays one Room, so it can be read again and followed."""
    for w in walls:
        p = w.get_Parameter(BuiltInParameter.WALL_ATTR_ROOM_BOUNDING)
        if p is not None and not p.IsReadOnly:
            p.Set(0)


def build_walkin_cooler(vm, origin, level, right_vec=None, back_vec=None, existing_ctx=None, door_n=None):
    """Create or update the complete Walk-In Cooler assembly (grouped or ungrouped)."""
    door_w = vm.SelectedDoorSize.width_ft
    door_h = vm.SelectedDoorSize.height_ft
    if door_n is None:
        door_n = vm.get_parsed_door_count()
    panel_in = vm.SelectedPanelThickness.thickness_in
    panel_t = vm.SelectedPanelThickness.thickness_ft
    ceil_h = vm.SelectedCeilingHeight.height_ft
    light_spacing = VM_light_spacing(vm)

    mullions = estimate_door_frame_mullions(door_w, door_h)
    dims = compute_cooler_dims(vm, door_n, mullions)
    left_jamb = dims["left_jamb"]
    right_jamb = dims["right_jamb"]
    clear_w = dims["clear_w"]
    clear_d = dims["clear_d"]
    ext_w = dims["ext_w"]
    ext_d = dims["ext_d"]
    z0 = level.Elevation
    tile_t = 0.25 / 12.0

    frame = resolve_cooler_frame(vm, origin, level, right_vec, back_vec, existing_ctx)
    wings = wings_for(vm, door_n, dims)
    frames = [frame.wing(w) for w in wings]
    an_l = len(wings) > 1
    door_total = sum(w.door_n for w in wings)
    shape_plan = LY.Plan()                      # where the box is, for what hangs over all of it
    shape_plan.wings, shape_plan.ext_w, shape_plan.ext_d = wings, ext_w, ext_d

    cooler_id = (existing_ctx.get("cooler_id") if existing_ctx else None) or str(uuid.uuid4())[:8]
    should_group = False        # never a Revit group: the parts carry ODI Unit ID and are selected with Select unit
    _unit_names[cooler_id] = unit_name(vm, cooler_id)
    ensure_unit_params()
    eq_sel, eq_plan = equipment_selection(vm) if getattr(vm, "AddEquipment", True) else (None, None)
    sigs = build_signatures(vm, frame, level, door_n, dims, mullions, eq_sel, eq_plan)
    keep = {}           # role -> existing elements kept untouched (see plan_keep)
    old_equipment = {}  # role -> (circuit, ids) of circuited old unit coolers / condensing unit
    old_cu_point = None
    old_roof_txt = _stored_roof_elevation(existing_ctx)
    old_systems = []    # every circuit the old cooler's fixtures were on: removed at the end if left empty
    evap_status = cu_status = roof_status = "Not requested"
    evap_circuit_status = cu_circuit_status = ""
    placed_evap_ids = []
    placed_cu_ids = []
    moves, moved_back = [], 0
    shared = live_shared(vm)
    cave_status = u"none"
    access_status = u"36\" display door at the {0} end".format(wings[0].access.lower()) if wings[0].access \
        else u"not needed (entry door)"

    created_model_ids = List[ElementId]()
    placed_light_ids = List[ElementId]()
    placed_door_light_ids = List[ElementId]()
    placed_outlet_ids = List[ElementId]()
    door_circuit_groups = []   # [[light ids..., outlet id], ...]
    outlet_status = "Not requested"
    door_panel_loaded = False
    side_door_status = "None"
    side_door_info = None
    shelving_count = 0
    door_shelf_status = "Not requested"
    door_shelf_count = 0

    existing_ceil_sys = None
    existing_door_sys = None
    old_ceil_light_ids = []
    old_door_light_ids = []

    tx_title = "Update Walk-In Cooler" if existing_ctx is not None else "Create Walk-In Cooler"
    with Transaction(doc, tx_title) as t:
        opts = t.GetFailureHandlingOptions()
        opts.SetFailuresPreprocessor(_QuietBuildWarnings())
        t.SetFailureHandlingOptions(opts)
        t.Start()

        # 0. In Update Mode: ungroup, keep the subsystems whose signature still matches (plan_keep), detect
        # existing circuits, and remove the rest of the prior cooler (circuited fixtures are deferred so
        # their circuits can be carried over).
        if existing_ctx is not None:
            grp = existing_ctx.get("group") if existing_ctx.get("is_grouped") else None
            if grp is not None:
                try:
                    candidate_ids = list(grp.UngroupMembers())   # read members only after ungrouping
                except Exception:
                    candidate_ids = []
                    try:
                        doc.Delete(grp.Id)
                    except Exception:
                        pass
            else:
                candidate_ids = list(existing_ctx.get("delete_ids", []))
            candidate_ids += list(existing_ctx.get("extra_ids", []))
            members = [m for m in (doc.GetElement(i) for i in candidate_ids) if m is not None]
            have = set(get_id_val(m.Id) for m in members)
            for name in (door_light_plane_name(cooler_id), door_light_plane_name(cooler_id, 1), roof_plane_name(cooler_id)):
                members += [rp for rp in FilteredElementCollector(doc).OfClass(ReferencePlane)
                            if rp.Name == name and get_id_val(rp.Id) not in have]
            old_frame = CoolerFrame(existing_ctx.get("old_origin") or existing_ctx.get("box_origin") or frame.origin,
                                    frame.right_vec, frame.back_vec)
            redo = set(existing_ctx.get("redo") or ())
            moves = [m for m in moved_items(members, old_frame) if m["role"] not in redo]
            keep = plan_keep(members, sigs, cooler_id, built_counts(existing_ctx))
            for role in redo:
                keep.pop(role, None)
            if "CEIL_LIGHT" in redo:
                vm.accepted = [k for k in getattr(vm, "accepted", None) or [] if k != "lights_across"]
            if not getattr(vm, "AddEquipment", True):
                keep.pop("ROOF_PLANE", None)
            for m in members:
                if _parse_cooler_tag(m)[1] == "COND_UNIT":
                    old_cu_point = getattr(m.Location, "Point", None)
            old_equipment = _equipment_circuits(members)
            old_systems = [x for m in members for x in _systems_of(m)]
            kept_ids = set(get_id_val(e.Id) for els in keep.values() for e in els)
            existing_ceil_sys, existing_door_sys, old_ceil_light_ids, old_door_light_ids = _find_existing_circuits(
                [m.Id for m in members])
            deferred_ids = set(get_id_val(i) for i in (old_ceil_light_ids + old_door_light_ids)) | kept_ids
            for _sys, ids in old_equipment.values():
                deferred_ids.update(get_id_val(i) for i in ids)
            # Ungrouping also returns a kept element's own parts (a ceiling's Sketch and SketchPlane):
            # deleting those would take the kept element with them.
            for els in keep.values():
                for e in els:
                    try:
                        for x in e.GetDependentElements(None):
                            if _parse_cooler_tag(doc.GetElement(x))[1] is None:   # its parts, not hosted fixtures
                                deferred_ids.add(get_id_val(x))
                    except Exception:
                        pass
            del_ids = List[ElementId]()
            for m in members:
                if get_id_val(m.Id) not in deferred_ids and doc.GetElement(m.Id) is not None:
                    del_ids.Add(m.Id)
            if del_ids.Count > 0:
                doc.Delete(del_ids)
            doc.Regenerate()
            # A kept element may have gone with something it depended on: then rebuild that subsystem.
            for role in list(keep):
                if any(not e.IsValidObject for e in keep[role]):
                    keep.pop(role)
            if "INSUL_CEILING" not in keep:
                for role in ("CEIL_LIGHT", "OCC_SENSOR", "DOOR_OUTLET", "EVAP"):
                    keep.pop(role, None)
            if "ROOF_PLANE" not in keep:
                keep.pop("COND_UNIT", None)
            for role in EQUIPMENT_ROLES:
                if role in keep:
                    old_equipment.pop(role, None)
            if "DOOR_LIGHT" not in keep or "PLANE" not in keep:
                for role in ("DOOR_LIGHT", "PLANE", "DOOR_OUTLET"):
                    keep.pop(role, None)
            # Only now, with the final keep set: circuited old fixtures of rebuilt subsystems are carried
            # over by _reconcile_circuit; kept ones are left alone.
            kept_ids = set(get_id_val(e.Id) for els in keep.values() for e in els)
            old_ceil_light_ids = [i for i in old_ceil_light_ids
                                  if get_id_val(i) not in kept_ids and doc.GetElement(i) is not None]
            old_door_light_ids = [i for i in old_door_light_ids
                                  if get_id_val(i) not in kept_ids and doc.GetElement(i) is not None]
            if "CEIL_LIGHT" in keep:
                existing_ceil_sys = None
            if "DOOR_LIGHT" in keep:
                existing_door_sys = None
            if existing_ceil_sys is not None and not existing_ceil_sys.IsValidObject:
                existing_ceil_sys = None
            if existing_door_sys is not None and not existing_door_sys.IsValidObject:
                existing_door_sys = None

        # 1. Cooler Door Panel Family & Types
        door_panel_symbol_id = None
        if vm.SelectedDisplayDoorFamily is not None and getattr(vm.SelectedDisplayDoorFamily, "symbol_id", None) is not None:
            door_panel_symbol_id = vm.SelectedDisplayDoorFamily.symbol_id
        if door_panel_symbol_id is None:
            door_panel_symbol_id = ensure_cooler_door_panel_symbol()
        door_panel_loaded = door_panel_symbol_id is not None

        if door_panel_symbol_id is not None:
            dp_sym = doc.GetElement(door_panel_symbol_id)
            if dp_sym is not None and not dp_sym.IsActive:
                dp_sym.Activate()
                doc.Regenerate()

        finish = vm.SelectedPanelFinish
        mat_insul, mat_metal, mat_tile, mat_out = ensure_cooler_materials(finish)
        wall_type = get_or_create_insulation_wall_type(panel_in, panel_t, mat_insul, mat_metal, mat_out,
                                                       finish.key.capitalize())
        door_wall_type = get_or_create_cooler_door_type(door_w, door_h, door_panel_symbol_id)
        frozen = vm.SelectedBoxType.key == "freezer"
        floor_type = get_or_create_box_floor_type(frozen, vm.FloorInsulated, panel_in, mat_tile, mat_insul, mat_metal)
        floor_text = get_element_name(floor_type).replace("ODI - Walkin ", "")
        ceiling_type = get_or_create_insulation_ceiling_type(panel_in, panel_t, mat_insul, mat_metal)

        # 2. Perimeter insulated walls of every wing + solid end jambs beside the doors (no auto-join).
        # Every wall runs clockwise round the box, so its exterior skin faces outward.
        half_t = 0.5 * panel_t
        in_room = bool(getattr(vm, "room_ref", None))
        door_walls = []
        access_front = None                     # (front wall, wing, frame) of the wing with the 36" access door
        for w, wf in zip(wings, frames):
            (f0, f1), (b0, b1) = w.front_line(), w.back_line()
            lines = []
            if "Left" in w.end_walls():
                lines.append(("LEFT_WALL", wf.vec((-1.0, 0.0)), (half_t, half_t), (half_t, w.depth - half_t)))
            lines.append(("BACK_WALL", wf.back_vec, (b0, w.depth - half_t), (b1, w.depth - half_t)))
            if "Right" in w.end_walls():
                lines.append(("RIGHT_WALL", wf.right_vec, (w.length - half_t, w.depth - half_t), (w.length - half_t, half_t)))
            lines.append(("FRONT_WALL", wf.outward_vec, (f1, half_t), (f0, half_t)))   # the doors are embedded in it
            if w.i == 0:
                lines = [x for x in lines if x[0] not in shared]        # a neighbour's panel stands there
            made = {}
            for role, _out, p, q in lines:
                made[role] = Wall.Create(doc, Line.CreateBound(wf.to_world(p[0], p[1], z0), wf.to_world(q[0], q[1], z0)),
                                         wall_type.Id, level.Id, ceil_h, 0.0, False, False)
            for role, out_vec, _p, _q in lines:
                _ensure_exterior_facing(made[role], out_vec)
                _tag_element(made[role], cooler_id, role, wing=w.i)
                created_model_ids.Add(made[role].Id)
            if w.access and access_front is None:
                access_front = (made["FRONT_WALL"], w, wf)

            # 3. Front Curtain Wall (Cooler Doors)
            # Drawn right-to-left like the jambs/header (panels face outward natively).
            # Facing is then verified from the door panels themselves, NOT Wall.Orientation,
            # which is reversed for curtain walls and not updated by Flip().
            door_line = Line.CreateBound(wf.to_world(w.bank1, half_t, z0), wf.to_world(w.bank0, half_t, z0))
            door_wall = Wall.Create(doc, door_line, door_wall_type.Id, level.Id, door_h, 0.0, False, False)
            doc.Regenerate()
            _embed(door_wall, made["FRONT_WALL"])
            # Equal door panels: wall length already includes the mullion allowance
            # (frame_extra_ft); now drop one grid line per door joint.
            _layout_door_grid(door_wall, w.door_n, door_w, get_door_frame_mullions(door_wall_type), w)
            doc.Regenerate()
            _ensure_curtain_exterior_facing(door_wall, wf.outward_vec)
            doc.Regenerate()
            _tag_element(door_wall, cooler_id, "DOOR_CW", sigs["all"], wing=w.i)
            created_model_ids.Add(door_wall.Id)
            door_walls.append(door_wall)
            if in_room:
                _not_room_bounding(*(list(made.values()) + [door_wall]))

            # 4. (The panel above the doors is part of the front wall.)
            header_h = 0.0
            if header_h > 0.05:
                header_line = Line.CreateBound(wf.to_world(w.bank1, half_t, z0), wf.to_world(w.bank0, half_t, z0))
                header_wall = Wall.Create(doc, header_line, wall_type.Id, level.Id, header_h, door_h, False, False)
                _ensure_exterior_facing(header_wall, wf.outward_vec)
                _tag_element(header_wall, cooler_id, "HEADER_WALL", wing=w.i)
                if in_room:
                    _not_room_bounding(header_wall)
                created_model_ids.Add(header_wall.Id)

            # 4b. Beer cave: a partition panel across the wing, and the customer door in wing 1's front
            side_sym = None
            if w.entry or w.cave:
                if vm.SelectedSideDoorFamily is not None and getattr(vm.SelectedSideDoorFamily, "symbol_id", None) is not None:
                    side_sym = doc.GetElement(vm.SelectedSideDoorFamily.symbol_id)
                if side_sym is None:
                    side_sym = _load_resource(RESOURCE_SIDE_DOORS[0][0], ENTRY_DOOR_TYPE)
                if side_sym is not None and not side_sym.IsActive:
                    side_sym.Activate()
                    doc.Regenerate()
            if w.cave:
                ca, cd = w.cave
                part = Wall.Create(doc, Line.CreateBound(wf.to_world(ca, panel_t, z0), wf.to_world(ca, w.depth - panel_t, z0)),
                                   wall_type.Id, level.Id, ceil_h, 0.0, False, False)
                _tag_element(part, cooler_id, "CAVE_WALL", wing=w.i)
                created_model_ids.Add(part.Id)
                if in_room:
                    _not_room_bounding(part)
                if cave_status == u"none":
                    cave_status = u"corner closed off with partition panels"
                if cd is not None and side_sym is not None:
                    try:
                        cdoor = doc.Create.NewFamilyInstance(wf.to_world(cd, half_t, z0), side_sym, made["FRONT_WALL"],
                                                             level, StructuralType.NonStructural)
                        _tag_element(cdoor, cooler_id, "CAVE_DOOR", wing=w.i)
                        created_model_ids.Add(cdoor.Id)
                        cave_status = u"two partition panels and a 36\" customer door in wing 1's front"
                    except Exception as ex:
                        cave_status = u"partition panels; customer door skipped ({0})".format(ex)

            # 5. Walk-In Access Door (centered on an end wall)
            if not w.entry:
                continue
            if side_sym is None:
                side_door_status = "Skipped (family not loaded)"
                continue
            side_pt = wf.to_world(half_t if w.entry == "Left" else (w.length - half_t), w.entry_b, z0)
            e_role = "LEFT_WALL" if w.entry == "Left" else "RIGHT_WALL"
            host_wall = made.get(e_role) or _panel_of(shared.get(e_role), side_pt)     # through the neighbour's panel
            if host_wall is None:
                side_door_status = "Skipped (no panel to put it in)"
                continue
            try:
                sd_inst = doc.Create.NewFamilyInstance(side_pt, side_sym, host_wall, level, StructuralType.NonStructural)
                if sd_inst is not None:
                    side_door_info = (host_wall, w, wf, side_sym)
                    _tag_element(sd_inst, cooler_id, "SIDE_DOOR", wing=w.i)
                    created_model_ids.Add(sd_inst.Id)
                    side_door_status = "{0} ({1})".format(
                        vm.SelectedEntryEnd.Label if an_l else vm.SelectedSideDoor.Label,
                        vm.SelectedSideDoorFamily.Label if vm.SelectedSideDoorFamily else "",
                    )
            except Exception as ex:
                side_door_status = "Skipped ({0})".format(str(ex))

        # 6. 1/4" Quarry Tile Floor (over regular floor)
        inner = SH.outline(wings, panel_t)
        if shared and not an_l:                 # up to the neighbour's panel where it stands in for this unit's wall
            u0 = 0.0 if "LEFT_WALL" in shared else panel_t
            u1 = ext_w - (0.0 if "RIGHT_WALL" in shared else panel_t)
            v1 = ext_d - (0.0 if "BACK_WALL" in shared else panel_t)
            inner = [(u0, panel_t), (u1, panel_t), (u1, v1), (u0, v1)]
        inner_loop = frame.make_curveloop(inner, z0)
        tile_floor = _create_floor(inner_loop, floor_type.Id, level, 0.0 if frozen else tile_t)
        _tag_element(tile_floor, cooler_id, "TILE_FLOOR")
        created_model_ids.Add(tile_floor.Id)

        # 7. Insulated Ceiling
        if "INSUL_CEILING" in keep:
            ceil_elem = keep["INSUL_CEILING"][0]
        else:
            outer_loop = frame.make_curveloop(SH.outline(wings), z0)
            ceil_elem = _create_ceiling(
                outer_loop,
                ceiling_type.Id if ceiling_type is not None else None,
                level,
                ceil_h,
                floor_type.Id
            )
            _tag_element(ceil_elem, cooler_id, "INSUL_CEILING", sigs["ceiling"])
        created_model_ids.Add(ceil_elem.Id)

        # 8. Back Wall Open Wire Shelving Arrangement (BoundingBox-aligned, edge-to-edge, centered between Left & Right walls)
        if vm.AddBackShelving:
            shelf_sym = _find_symbol_by_family(BACK_SHELF_FAMILY)
            if shelf_sym is not None:
                if not shelf_sym.IsActive:
                    shelf_sym.Activate()
                    doc.Regenerate()
                for w, wf in zip(wings, frames):
                    r0, r1 = LY.back_row(w, vm)
                    base_pt = wf.to_world(0.0, 0.0, z0)
                    try:
                        first_shelf = doc.Create.NewFamilyInstance(
                            base_pt, shelf_sym, level, StructuralType.NonStructural
                        )
                        if first_shelf is not None:
                            doc.Regenerate()
                            square = CoolerFrame(wf.origin)         # measured before turning: a turned box is too large
                            proj = _project_bbox_uv(first_shelf, square)
                            if proj is not None:
                                u_min, u_max, v_min, v_max = proj
                                if (v_max - v_min) > (u_max - u_min):
                                    axis = Line.CreateBound(base_pt, XYZ(base_pt.X, base_pt.Y, base_pt.Z + 10.0))
                                    ElementTransformUtils.RotateElement(doc, first_shelf.Id, axis, math.pi / 2.0)
                                    doc.Regenerate()
                                    u_min, u_max, v_min, v_max = _project_bbox_uv(first_shelf, square)
                                wf.rotate_instance(first_shelf, base_pt)

                                shelf_w = u_max - u_min
                                usable_w = max(0.0, r1 - r0 - 0.5)
                                count = int(usable_w // shelf_w) if shelf_w > 0.25 else 0
                                total_w = count * shelf_w
                                at_u = [u_ for _k, (u_, _v) in AR.arranged(
                                    vm, "shelf", w.i, [(r0 + 0.5 * (r1 - r0 - total_w) + i_ * shelf_w, 0.0)
                                                       for i_ in range(count)])]
                                if at_u:
                                    desired_u_min = at_u[0]
                                    desired_v_max = w.depth - panel_t - 0.08
                                    delta = XYZ(
                                        (wf.right_vec.X * (desired_u_min - u_min)) + (wf.back_vec.X * (desired_v_max - v_max)),
                                        (wf.right_vec.Y * (desired_u_min - u_min)) + (wf.back_vec.Y * (desired_v_max - v_max)),
                                        0.0,
                                    )
                                    ElementTransformUtils.MoveElement(doc, first_shelf.Id, delta)
                                    _tag_element(first_shelf, cooler_id, "SHELVING", wing=w.i)
                                    created_model_ids.Add(first_shelf.Id)
                                    shelving_count += 1

                                    for idx in range(1, len(at_u)):
                                        step_vec = XYZ(
                                            wf.right_vec.X * (at_u[idx] - at_u[0]),
                                            wf.right_vec.Y * (at_u[idx] - at_u[0]),
                                            0.0,
                                        )
                                        copied_ids = ElementTransformUtils.CopyElement(doc, first_shelf.Id, step_vec)
                                        for cid in copied_ids:
                                            c_el = doc.GetElement(cid)
                                            _tag_element(c_el, cooler_id, "SHELVING", wing=w.i)
                                            created_model_ids.Add(cid)
                                            shelving_count += 1
                                else:
                                    doc.Delete(first_shelf.Id)
                            else:
                                doc.Delete(first_shelf.Id)
                    except Exception:
                        pass

        # 9. Ceiling Vapor-Tight Light Fixtures (surface-hosted on ceiling underside)
        down = XYZ(0.0, 0.0, -1.0)
        kept_ceil_light_ids = [e.Id for e in keep.get("CEIL_LIGHT", [])]
        for kid in kept_ceil_light_ids:
            created_model_ids.Add(kid)
        if "CEIL_LIGHT" in keep:
            if "lights_across" not in (getattr(vm, "accepted", None) or []):      # where they are, along the aisle
                fs_ = dict((w.i, wf) for w, wf in zip(wings, frames))
                align_linear_lights(keep["CEIL_LIGHT"], lambda el: fs_.get(wing_of(el), frame).right_vec)
        elif vm.AddLights and vm.SelectedLightingFamily and vm.SelectedLightingFamily.symbol_id is not None:
            symbol = doc.GetElement(vm.SelectedLightingFamily.symbol_id)
            if symbol is not None:
                doc.Regenerate()
                for w, wf, (la, lb) in [(w, wf, pt) for w, wf in zip(wings, frames)
                                        for pt in LY.light_points(w, light_spacing, vm)]:
                    l_pt = wf.to_world(la, lb, z0 + ceil_h)
                    try:
                        light_inst = _place_hosted(
                            symbol, ceil_elem, down, l_pt, wf.right_vec, level, ceil_h, frame=wf
                        )
                        if light_inst is not None:
                            _tag_element(light_inst, cooler_id, "CEIL_LIGHT", sigs["ceil_lights"], wing=w.i)
                            created_model_ids.Add(light_inst.Id)
                            placed_light_ids.Add(light_inst.Id)
                    except Exception:
                        pass
                fs_ = dict((w.i, wf) for w, wf in zip(wings, frames))
                align_linear_lights([doc.GetElement(i) for i in placed_light_ids],
                                    lambda el: fs_.get(wing_of(el), frame).right_vec)

        # 10. Vertical door strip lights, one per mullion (between doors + ends), hosted on a
        # reference plane against the interior face of the mullions. Mullion faces don't
        # reliably accept face-based hosting, and the old level fallback dropped the lights
        # flat on the floor. The built-in ODI door light (doorlight_family) is made for this
        # plane: its top end is its origin and it hangs along the mullion from there.
        lights_of = [[] for _w in wings]            # (position along the doors, id) of each wing's door lights
        dl_opt = vm.SelectedDoorLightingFamily
        dl_builtin = bool(getattr(dl_opt, "builtin", False))
        door_light_status = None
        if "DOOR_LIGHT" in keep:
            for rp in keep["PLANE"]:
                created_model_ids.Add(rp.Id)
            for el in keep["DOOR_LIGHT"]:
                pt = getattr(el.Location, "Point", None)
                k = wing_of(el)
                lu = (pt - frames[k].origin).DotProduct(frames[k].right_vec) if pt is not None else 0.0
                created_model_ids.Add(el.Id)
                lights_of[k].append((lu, el.Id))
            door_light_status = None   # reported in "Kept Unchanged"
        elif vm.AddDoorLights and dl_opt is not None and (dl_builtin or getattr(dl_opt, "symbol_id", None) is not None):
            door_light_sym = None
            light_len = None
            if dl_builtin:
                dl_fam = doorlight_family.find_loaded_family(doc)
                if dl_fam is not None:
                    light_len = doorlight_family.length_for_door(vm.SelectedDoorSize.leaf_h_ft) / 12.0
                    door_light_sym = doorlight_family.get_or_create_type(doc, dl_fam, light_len * 12.0)
            else:
                door_light_sym = doc.GetElement(dl_opt.symbol_id)
            if door_light_sym is not None:
                if not door_light_sym.IsActive:
                    door_light_sym.Activate()
                doc.Regenerate()
                if light_len is None:
                    light_len = _read_symbol_dim(door_light_sym, ("Length", "Fixture Length", "Overall Length"), 4.0)
                # Top-aligned with door head if the door is taller than the light; otherwise centered
                center_z = (door_h - 0.5 * light_len) if door_h >= light_len else (0.5 * door_h)
                # Built-in light: centred on the door height (equal gaps at the head and sill rails)
                top_z = 0.5 * (door_h + light_len)
                plane_v = half_t + 0.5 * _door_mullion_depth(door_wall_type)
                errors = []
                for w, wf in zip(wings, frames):
                    door_light_plane = None
                    if door_light_sym.Family.FamilyPlacementType == FamilyPlacementType.WorkPlaneBased:
                        try:
                            door_light_plane = _create_door_light_plane(
                                wf, w.bank0, w.bank1, plane_v, z0, cooler_id, w.i
                            )
                            created_model_ids.Add(door_light_plane.Id)
                        except Exception:
                            door_light_plane = None
                    # Collect vertical mullions deduplicated by u-coordinate (keeping tallest at each position)
                    mullions_by_u = {}
                    try:
                        for mid in door_walls[w.i].CurtainGrid.GetMullionIds():
                            m = doc.GetElement(mid)
                            crv = getattr(m.Location, "Curve", None) if m is not None else None
                            if crv is not None and abs(crv.Direction.Z) > 0.9:
                                mp = crv.Evaluate(0.5, True)
                                mu = (mp - wf.origin).DotProduct(wf.right_vec)
                                key = round(mu, 1)
                                prev = mullions_by_u.get(key)
                                if prev is None or crv.Length > prev[2]:
                                    mullions_by_u[key] = (mu, m, crv.Length)
                    except Exception:
                        mullions_by_u = {}
                    targets = [(mu, m) for mu, m, _ln in sorted(mullions_by_u.values(), key=lambda x: x[0])]
                    if not targets:
                        # Mullion centrelines: end mullions sit inside the bank ends,
                        # interior ones on the grid lines from _layout_door_grid().
                        b_l, b_r, m_i = mullions
                        targets = [(w.bank0 + 0.5 * b_l, None)]
                        targets += [(w.bank0 + b_l + w.door_off(k, door_w) - 0.5 * m_i, None)
                                    for k in range(1, w.door_n)]
                        targets.append((w.bank1 - 0.5 * b_r, None))
                    for lu, mull in targets:
                        try:
                            if door_light_plane is not None:
                                # refDir = +Z: the fixture's length axis runs vertically
                                z_at = top_z if dl_builtin else center_z
                                dl_pt = wf.to_world(lu, plane_v, z0 + z_at)
                                dl_inst = doc.Create.NewFamilyInstance(
                                    door_light_plane.GetReference(), dl_pt, XYZ.BasisZ, door_light_sym
                                )
                            else:
                                dl_pt = wf.to_world(lu, half_t, z0 + center_z)
                                dl_inst = _place_hosted(
                                    door_light_sym, mull, wf.back_vec, dl_pt, XYZ.BasisZ, level, center_z, frame=wf
                                )
                            if dl_inst is not None:
                                if not dl_builtin:
                                    _fit_vertical_light(dl_inst, z0 + door_h, z0)
                                _tag_element(dl_inst, cooler_id, "DOOR_LIGHT", sigs["door"], wing=w.i)
                                created_model_ids.Add(dl_inst.Id)
                                placed_door_light_ids.Add(dl_inst.Id)
                                lights_of[w.i].append((lu, dl_inst.Id))
                        except Exception as ex:
                            errors.append(str(ex))
                if errors:
                    door_light_status = "; " + errors[0]
            elif dl_builtin:
                door_light_status = "; ODI door light family not loaded"

        # 10a. Camshelving behind the display doors: one stationary unit per door,
        # centred on its door opening, front set back behind the mullions and the
        # door strip lights so the doors and lights stay clear.
        if vm.AddDoorShelving:
            shelf_fam = camshelving_family.find_loaded_family(doc)
            if shelf_fam is None:
                door_shelf_status = "Skipped (Camshelving family not loaded)"
            else:
                s_d, s_l, s_h, s_code = vm.get_door_shelf_spec()
                shelf_sym = camshelving_family.get_or_create_type(doc, shelf_fam, s_d, s_l, s_h, s_code)
                if shelf_sym is not None and not shelf_sym.IsActive:
                    shelf_sym.Activate()
                doc.Regenerate()
                b_l, b_r, m_i = mullions
                shelf_errors = []
                caster_sym = None
                if any(w.access for w in wings) and shelf_sym is not None:
                    caster_sym = _caster_type(shelf_sym)
                for w, wf in zip(wings, frames):
                    mull_u = [w.bank0 + 0.5 * b_l]
                    mull_u += [w.bank0 + b_l + w.door_off(k, door_w) - 0.5 * m_i for k in range(1, w.door_n)]
                    mull_u.append(w.bank1 - 0.5 * b_r)
                    # Clear the back of the mullions and the deepest door strip light.
                    shelf_front_v = half_t + 0.5 * _door_mullion_depth(door_wall_type)
                    for _lu, lid in lights_of[w.i]:
                        lv = _solid_v_max(doc.GetElement(lid), wf)
                        if lv is not None and lv < 0.5 * w.depth:
                            shelf_front_v = max(shelf_front_v, lv)
                    shelf_front_v += DOOR_SHELF_GAP_FT
                    shelf_v = shelf_front_v + 0.5 * s_d / 12.0
                    for k in range(w.door_n):
                        if AR.taken_out(vm, AR.ref("camshelf", w.i, k)):
                            continue
                        su = 0.5 * (mull_u[k] + mull_u[k + 1])
                        s_pt = wf.to_world(su, shelf_v, z0)
                        try:
                            on_casters = caster_sym is not None and k == w.access_k
                            s_inst = doc.Create.NewFamilyInstance(s_pt, caster_sym if on_casters else shelf_sym, level,
                                                                  StructuralType.NonStructural)
                            wf.rotate_instance(s_inst, s_pt)
                            _tag_element(s_inst, cooler_id, "DOOR_SHELF", wing=w.i)
                            if on_casters:
                                access_status = u"display door {0}{1} is 36\" wide; the shelf unit behind it is on " \
                                                u"casters".format(k + 1, u" of wing 1" if len(wings) > 1 else u"")
                            created_model_ids.Add(s_inst.Id)
                            door_shelf_count += 1
                        except Exception as ex:
                            shelf_errors.append(str(ex))
                door_shelf_status = "{0} x {1}".format(
                    door_shelf_count, get_element_name(shelf_sym) if shelf_sym else "?")
                if shelf_errors:
                    door_shelf_status += "; " + shelf_errors[0]

        # 10b. Box-top outlets for the door lights: surface-mounted on the TOP face of
        # the insulated ceiling, just behind the door line, one per N door lights
        # (centred over its group) so the strip-light cords can be plugged in from the
        # accessible space above the box.
        lights_per_outlet = vm.get_parsed_lights_per_outlet() or 8
        kept_outlets = keep.get("DOOR_OUTLET", [])
        if kept_outlets:
            for el in kept_outlets:
                created_model_ids.Add(el.Id)
            outlet_status = "{0} kept unchanged".format(len(kept_outlets))
        elif vm.AddDoorLights and vm.AddDoorOutlets and any(lights_of):
            rec_opt = vm.SelectedReceptacleFamily
            rec_sym = doc.GetElement(rec_opt.symbol_id) if rec_opt is not None and getattr(rec_opt, "symbol_id", None) is not None else None
            light_groups = []
            for k, lights in enumerate(lights_of):
                row = sorted(lights, key=lambda x: x[0])
                light_groups += [(k, row[i:i + lights_per_outlet]) for i in range(0, len(row), lights_per_outlet)]
            up = XYZ.BasisZ
            outlet_v = panel_t + 0.5  # 6" behind the inside face of the front (door) wall
            outlet_errors = []
            for k, grp in light_groups:
                wf = frames[k]
                outlet_id = None
                if rec_sym is not None:
                    gu = sum(u for u, _ in grp) / float(len(grp))
                    o_pt = wf.to_world(gu, outlet_v, z0 + ceil_h + panel_t)
                    try:
                        o_inst = _place_hosted(rec_sym, ceil_elem, up, o_pt, wf.right_vec, level, ceil_h + panel_t, frame=wf)
                        if o_inst is not None:
                            _tag_element(o_inst, cooler_id, "DOOR_OUTLET", sigs["outlets"], wing=k)
                            created_model_ids.Add(o_inst.Id)
                            placed_outlet_ids.Add(o_inst.Id)
                            outlet_id = o_inst.Id
                    except Exception as ex:
                        outlet_errors.append(str(ex))
                door_circuit_groups.append(([lid for _, lid in grp], outlet_id))
            if rec_sym is None:
                outlet_status = "Skipped (no receptacle family in project)"
            else:
                outlet_status = "{0} on top of ceiling ({1} door light(s) per outlet)".format(
                    placed_outlet_ids.Count, lights_per_outlet
                )
                if outlet_errors:
                    outlet_status += "; " + outlet_errors[0]
        elif vm.AddDoorLights and vm.AddDoorOutlets:
            outlet_status = "Skipped (no door lights placed)"

        # 10c. Occupancy Sensor (ceiling, center of box) for the vapor-tight light circuit
        sensor_status = "Not placed"
        if "OCC_SENSOR" in keep:
            for el in keep["OCC_SENSOR"]:
                created_model_ids.Add(el.Id)
            sensor_status = "kept unchanged"
        elif vm.AddLights:
            occ_sym = _find_device_symbol(("occupancy", "occ sensor", "motion", "sensor"))
            if occ_sym is not None:
                try:
                    cu_, cv_ = shape_plan.centre()
                    s_pt = frame.to_world(cu_, cv_, z0 + ceil_h)
                    occ = _place_hosted(occ_sym, ceil_elem, down, s_pt, frame.right_vec, level, ceil_h, frame=frame)
                    if occ is not None:
                        _tag_element(occ, cooler_id, "OCC_SENSOR", sigs["ceil_lights"])
                        created_model_ids.Add(occ.Id)
                        sensor_status = getattr(occ_sym, "FamilyName", "Occupancy Sensor")
                except Exception as ex:
                    sensor_status = "Skipped ({0})".format(str(ex))
            else:
                sensor_status = "Skipped (no occupancy sensor family in project)"

        # 10d. Light switch outside beside the door at 48" AFF, and the ambient thermometer inside beside it at 60":
        # by the entry door, or on the front beside the 36" access door when there is none.
        switch_status, thermo_status, safety_status = "Not placed", "Not placed", "Not placed"
        spot = None                             # (wall, wing frame, (u, v) on the outside face, outward, same inside)
        if side_door_info is not None:
            sd_wall, w, wf, sd_sym = side_door_info
            sd_w = _read_symbol_dim(sd_sym, ("Width",), 4.0)
            p_w = sd_sym.get_Parameter(BuiltInParameter.DOOR_WIDTH)
            if p_w and p_w.HasValue and p_w.AsDouble() > 0.5:
                sd_w = p_w.AsDouble()
            sw_v = max(panel_t + 0.5, 0.5 * w.depth - (0.5 * sd_w + 0.5))
            left = w.entry == "Left"
            spot = (sd_wall, wf, (0.0 if left else w.length, sw_v), wf.vec((-1.0, 0.0)) if left else wf.right_vec,
                    (panel_t if left else w.length - panel_t, sw_v))
        elif access_front is not None:
            fw, w, wf = access_front
            f0, f1 = w.front_line()
            sw_u = 0.5 * (f0 + w.bank0) if w.access == "Left" else 0.5 * (w.bank1 + f1)
            spot = (fw, wf, (sw_u, 0.0), wf.outward_vec, (sw_u, panel_t))
        if spot is not None:
            host, wf, (ou, ov), out_n, (iu, iv) = spot
            mid = (0.5 * (ou + iu), 0.5 * (ov + iv))
            for role, sym, uv, facing, aff in (
                    ("SWITCH", _find_device_symbol(("switch",)), (ou, ov), out_n, device_family.SWITCH_AFF_FT),
                    ("THERMOMETER", _find_symbol_by_family(device_family.THERMOMETER_FAMILY), (iu, iv),
                     XYZ(-out_n.X, -out_n.Y, 0.0), device_family.THERMOMETER_AFF_FT)):
                if sym is None:
                    status = "Skipped (no family)"
                else:
                    try:
                        if sym.Family.FamilyPlacementType == FamilyPlacementType.OneLevelBased:
                            dev = _place_device(sym, wf.to_world(uv[0], uv[1], z0), facing, level, aff)
                        else:
                            dev = _place_hosted(sym, host, facing, wf.to_world(mid[0], mid[1], z0 + aff), XYZ.BasisZ,
                                                level, aff, frame=wf)
                        _tag_element(dev, cooler_id, role)
                        created_model_ids.Add(dev.Id)
                        status = getattr(sym, "FamilyName", role.lower())
                        if side_door_info is None:
                            status += u", beside the access door"
                    except Exception as ex:
                        status = "Skipped ({0})".format(str(ex))
                if role == "SWITCH":
                    switch_status = status
                else:
                    thermo_status = status
            safety_status = _place_safety(vm, cooler_id, host, wf, (ou, ov), out_n, (iu, iv), mid, level, z0, ceil_h,
                                          created_model_ids)

        # 10e. Refrigeration equipment: unit cooler(s) under the ceiling (loadcalc selection, layout position),
        # condensing unit on the roof reference plane. The plane and the condensing unit stay outside the group:
        # the plane is the user's to move to the real roof, and the unit moves with it.
        if getattr(vm, "AddEquipment", True):
            if eq_sel is None or eq_sel.evaporator is None:
                evap_status = "Skipped (no unit cooler selected: check the refrigeration inputs)"
            elif "EVAP" in keep:
                for el in keep["EVAP"]:
                    created_model_ids.Add(el.Id)
                evap_status = "{0} x {1} kept unchanged".format(len(keep["EVAP"]), eq_sel.evaporator.model)
            else:
                uc_sym = equipment_family.unit_cooler_type(doc, eq_sel.evaporator)
                if uc_sym is None:
                    evap_status = "Skipped (unit cooler family not loaded)"
                else:
                    if not uc_sym.IsActive:
                        uc_sym.Activate()
                        doc.Regenerate()
                    errs = []
                    for pt, disch, k in evaporator_targets(eq_plan, frame, z0 + ceil_h):
                        try:
                            uc = place_unit_cooler(uc_sym, ceil_elem, pt, disch)
                            if uc is not None:
                                _tag_element(uc, cooler_id, "EVAP", sigs["evap"], wing=k)
                                created_model_ids.Add(uc.Id)
                                placed_evap_ids.append(uc.Id)
                        except Exception as ex:
                            errs.append(str(ex))
                    evap_status = "{0} x {1} on the {2} wall".format(
                        len(placed_evap_ids), eq_sel.evaporator.model, (eq_plan.evap_wall or "side").lower()) \
                        if not an_l else "{0} x {1}, {2}".format(
                            len(placed_evap_ids), eq_sel.evaporator.model, ", ".join("{0} in wing {1}".format(
                                w.evap_n, w.i + 1) for w in eq_plan.wings))
                    if errs:
                        evap_status += "; " + errs[0]

            mid = shape_plan.centre()
            roof_plane = keep["ROOF_PLANE"][0] if "ROOF_PLANE" in keep else None
            if roof_plane is not None:
                if (getattr(vm, "RoofElevationFt", "") or "").strip() != old_roof_txt:
                    # the field was changed: move the plane (the condensing unit follows)
                    rz, note = roof_reference_z(vm, frame, level, 2.0 * mid[0], 2.0 * mid[1], z0 + ceil_h + panel_t)
                    ElementTransformUtils.MoveElement(doc, roof_plane.Id, XYZ(0.0, 0.0, rz - roof_plane.BubbleEnd.Z))
                    doc.Regenerate()
                    roof_status = "moved, {0}, {1} above the level".format(note, format_feet_inches(rz - z0))
                else:
                    roof_status = "kept where it is (z {0})".format(format_feet_inches(roof_plane.BubbleEnd.Z - z0))
            else:
                rz, note = roof_reference_z(vm, frame, level, 2.0 * mid[0], 2.0 * mid[1], z0 + ceil_h + panel_t)
                roof_plane = create_roof_plane(frame, shape_plan.extent(), rz, cooler_id)
                roof_status = ("{0}, {1} above the level".format(note, format_feet_inches(rz - z0))
                               if roof_plane is not None else "Skipped (reference plane could not be made)")
            cu_sel = eq_sel.condensing_unit if eq_sel is not None else None
            if cu_sel is None:
                cu_status = "Skipped (no condensing unit selected)"
            elif "COND_UNIT" in keep:
                cu_status = "{0} kept unchanged".format(cu_sel.model)
                cu_el = keep["COND_UNIT"][0]
                at_now = _spot(cu_el)
                if at_now is not None and roof_plane is not None:
                    spot, why = roof_spot(_local(at_now, frame), frame, at_now.Z, cu_sel, shape_plan, cooler_id)
                    if why:
                        to = frame.to_world(spot[0], spot[1], at_now.Z)
                        ElementTransformUtils.MoveElement(doc, cu_el.Id, XYZ(to.X - at_now.X, to.Y - at_now.Y, 0.0))
                        cu_status = "{0} {1}".format(cu_sel.model, why)
            elif roof_plane is not None:
                cu_sym = equipment_family.condensing_unit_type(doc, cu_sel, vm.SelectedVoltage.key,
                                                               getattr(vm.SelectedRefrigerant, "key", None))
                if cu_sym is None:
                    cu_status = "Skipped (condensing unit family not loaded)"
                else:
                    if not cu_sym.IsActive:
                        cu_sym.Activate()
                        doc.Regenerate()
                    rz = roof_plane.BubbleEnd.Z
                    if old_cu_point is not None:
                        c_pt = XYZ(old_cu_point.X, old_cu_point.Y, rz)
                    elif an_l:                  # over the corner: the lines of both wings reach it over the box
                        c_pt = frame.to_world(mid[0], mid[1], rz)
                    else:
                        targets = evaporator_targets(eq_plan, frame, rz) if eq_plan is not None else []
                        c_pt = targets[0][0] if targets else frame.to_world(0.5 * ext_w, 0.5 * ext_d, rz)
                        # pull it inside the box footprint by half the unit, so it sits over the box
                        half = 0.5 * max(cu_sel.w_in, cu_sel.d_in) / 12.0
                        rel = c_pt - frame.origin
                        cu_u = min(max(rel.DotProduct(frame.right_vec), half), ext_w - half)
                        cu_v = min(max(rel.DotProduct(frame.back_vec), half), ext_d - half)
                        c_pt = frame.to_world(cu_u, cu_v, rz)
                    spot, cu_why = roof_spot(_local(c_pt, frame), frame, rz, cu_sel, shape_plan, cooler_id)
                    if cu_why:
                        c_pt = frame.to_world(spot[0], spot[1], rz)
                    try:
                        cu_inst = doc.Create.NewFamilyInstance(roof_plane.GetReference(), c_pt, frame.right_vec, cu_sym)
                        _tag_element(cu_inst, cooler_id, "COND_UNIT", sigs["cu"])
                        placed_cu_ids.append(cu_inst.Id)
                        cu_status = "{0} ({1}) on a {2:g}\" curb at the roof reference{3}".format(
                            cu_sel.model, vm.SelectedVoltage.key, equipment_family.CURB_IN,
                            u"; " + cu_why if cu_why else u"")
                    except Exception as ex:
                        cu_status = "Skipped ({0})".format(ex)
            else:
                cu_status = "Skipped (no roof reference)"

        # 11. Electrical Power Circuits (preserve existing circuits in Update Mode; otherwise create new)
        option_name = _active_design_option_name()
        if option_name is not None:
            # Circuits live in the main model and Revit refuses any reference to elements
            # inside a design option, which would roll back the whole cooler. Skip them.
            leftover = List[ElementId]()
            for oid in list(old_ceil_light_ids) + list(old_door_light_ids) + [
                    i for _s, ids in old_equipment.values() for i in ids]:
                if doc.GetElement(oid) is not None:
                    leftover.Add(oid)
            if leftover.Count > 0:
                doc.Delete(leftover)
            for es_ in old_systems:
                _delete_if_spare(es_)
            circuit_status = door_circuit_status = (
                "Skipped (design option '{0}' is active; circuits can't reference option elements)".format(option_name)
            )
        else:
            if "CEIL_LIGHT" in keep:
                circuit_status = _kept_circuit_status(kept_ceil_light_ids, vm.AddLights and vm.CreateCircuit)
            else:
                circuit_status = _reconcile_circuit(
                    placed_light_ids, existing_ceil_sys, old_ceil_light_ids, vm.AddLights and vm.CreateCircuit
                )
            if "DOOR_LIGHT" in keep:
                door_circuit_status = _kept_door_circuits(
                    lights_of, kept_outlets, door_circuit_groups,
                    vm.AddDoorLights and vm.CreateDoorLightCircuit)
            else:
                door_circuit_ids = List[ElementId](list(placed_door_light_ids) + list(placed_outlet_ids))
                door_circuit_status = _reconcile_circuit(
                    door_circuit_ids, existing_door_sys, old_door_light_ids, vm.AddDoorLights and vm.CreateDoorLightCircuit,
                    groups=door_circuit_groups or None
                )
            if placed_evap_ids or "EVAP" in old_equipment:
                evap_circuit_status = _equipment_circuit(placed_evap_ids, old_equipment.get("EVAP"), "unit cooler",
                                                         _evap_breaker(eq_sel))
            elif "EVAP" in keep:
                evap_circuit_status = "existing circuit kept unchanged" if any(
                    _systems_of(e) for e in keep["EVAP"]) else "not circuited"
            if placed_cu_ids or "COND_UNIT" in old_equipment:
                cu_circuit_status = _equipment_circuit(
                    placed_cu_ids, old_equipment.get("COND_UNIT"), "condensing unit",
                    equipment_family.condensing_unit_values(eq_sel.condensing_unit, vm.SelectedVoltage.key)[6]
                    if (eq_sel is not None and eq_sel.condensing_unit is not None) else None)
            elif "COND_UNIT" in keep:
                cu_circuit_status = "existing circuit kept unchanged" if any(
                    _systems_of(e) for e in keep["COND_UNIT"]) else "not circuited"
            # A kept subsystem skips the reconcile, which is what normally deletes its old circuited
            # fixtures (e.g. the box-top outlets of kept door lights when the ceiling was rebuilt).
            leftover = List[ElementId]()
            for kept_role, old_ids in (("CEIL_LIGHT", old_ceil_light_ids), ("DOOR_LIGHT", old_door_light_ids)):
                if kept_role in keep:
                    for oid in old_ids:
                        if doc.GetElement(oid) is not None:
                            leftover.Add(oid)
            if leftover.Count > 0:
                try:
                    doc.Delete(leftover)
                except Exception:
                    pass
            for es_ in old_systems:
                _delete_if_spare(es_)

        # 11a. Remember where the layout put every movable part, then put back what the user had moved.
        doc.Regenerate()
        kept_vals = set(get_id_val(e.Id) for els in keep.values() for e in els)
        fresh = [doc.GetElement(i) for i in created_model_ids if get_id_val(i) not in kept_vals]
        fresh = [e for e in fresh if e is not None and _parse_cooler_tag(e)[1] in MOVABLE]
        for e in fresh:
            _stamp_spot(e, frame)
        moves = [m for m in moves if m["role"] not in keep]          # a kept part was not touched at all
        moved_back = restore_moves(moves, fresh, frame, shape_plan)
        built = role_counts(list(created_model_ids) + list(placed_cu_ids) + [e.Id for e in keep.get("COND_UNIT", [])])

        # 12. Group the Walk-In Cooler Assembly (if new or originally grouped)
        group = None
        if should_group:
            group = doc.Create.NewGroup(created_model_ids)
            group_name = 'Walkin Cooler - {0}x ({1:.0f}"x{2:.0f}")'.format(
                door_n, door_w * 12.0, door_h * 12.0
            ) if not an_l else 'Walkin Cooler L - {0}x ({1:.0f}"x{2:.0f}")'.format(
                "+".join(str(w.door_n) for w in wings), door_w * 12.0, door_h * 12.0)
            try:
                existing_names = set(
                    get_element_name(gt) for gt in FilteredElementCollector(doc).OfClass(GroupType)
                )
                final_name = group_name
                idx = 2
                while final_name in existing_names:
                    final_name = "{0} ({1})".format(group_name, idx)
                    idx += 1
                group.GroupType.Name = final_name
            except Exception:
                pass

        t.Commit()

    group_label = get_element_name(group.GroupType) if group else _unit_names[cooler_id]
    return {
        "group_name": group_label,
        "clear_dims": "{0} W x {1} D x {2} H".format(
            format_feet_inches(clear_w),
            format_feet_inches(clear_d),
            format_feet_inches(ceil_h),
        ) if not an_l else u"{0} x {1} H".format(shape_plan.size_text(format_feet_inches), format_feet_inches(ceil_h)),
        "ext_dims": "{0} W x {1} D x {2} H".format(
            format_feet_inches(ext_w),
            format_feet_inches(ext_d),
            format_feet_inches(ceil_h),
        ) if not an_l else u"{0} x {1} H".format(shape_plan.size_text(format_feet_inches, False), format_feet_inches(ceil_h)),
        "door_count": door_total,
        "access_status": access_status,
        "cave_status": cave_status,
        "built": built,
        "moved_note": "{0} of {1}".format(moved_back, len(moves)) if moves else "none were moved",
        "floor_status": floor_text,
        "door_label": vm.SelectedDoorSize.Label,
        "door_panel_status": "Door CW - Single - Cooler Door" if door_panel_loaded else "Default Curtain Panel (RFA not found)",
        "hinge_offsets": "{0} / {1}".format(format_feet_inches(left_jamb), format_feet_inches(right_jamb)),
        "side_door_status": side_door_status,
        "shelving_count": shelving_count,
        "door_shelf_status": door_shelf_status,
        "light_count": placed_light_ids.Count + len(kept_ceil_light_ids),
        "circuit_status": circuit_status,
        "door_light_count": placed_door_light_ids.Count + len(keep.get("DOOR_LIGHT", [])),
        "door_circuit_status": door_circuit_status,
        "outlet_status": outlet_status,
        "sensor_status": sensor_status,
        "switch_status": switch_status,
        "thermo_status": thermo_status,
        "safety_status": safety_status,
        "is_update": existing_ctx is not None,
        "group_id": group.Id if group else None,
        "kept": sorted(r for r in keep if r not in ("PLANE", "ROOF_PLANE")),
        "evap_status": evap_status + (" ({0})".format(evap_circuit_status) if evap_circuit_status else ""),
        "cu_status": cu_status + (" ({0})".format(cu_circuit_status) if cu_circuit_status else ""),
        "roof_status": roof_status,
        "door_light_note": door_light_status or "",
        "created_ids": list(created_model_ids),
    }


# =========================================================================
# WPF Window Wrapper
# =========================================================================

FIT_TOLERANCE_FT = 0.5 / 12.0  # touching a wall face is fine; overlapping it is not


def find_fit_clashes(vm, door_n, frame, level, exclude_ids=None):
    """Return ids of model walls/columns that the cooler footprint (door_n doors) would overlap."""
    mullions = estimate_door_frame_mullions(vm.SelectedDoorSize.width_ft, vm.SelectedDoorSize.height_ft)
    dims = compute_cooler_dims(vm, door_n, mullions)
    tol = FIT_TOLERANCE_FT
    z0 = level.Elevation + 0.1
    height = max(vm.SelectedCeilingHeight.height_ft - 0.2, 0.5)
    loop = frame.make_curveloop(SH.outline(wings_for(vm, door_n, dims), tol), z0)
    loops = List[CurveLoop]()
    loops.Add(loop)
    try:
        solid = GeometryCreationUtilities.CreateExtrusionGeometry(loops, XYZ.BasisZ, height)
    except Exception:
        return []

    excluded = List[ElementId]()
    for eid in exclude_ids or []:
        excluded.Add(eid)

    clashes = []
    for bic in (BuiltInCategory.OST_Walls, BuiltInCategory.OST_StructuralColumns, BuiltInCategory.OST_Columns):
        col = FilteredElementCollector(doc).OfCategory(bic).WhereElementIsNotElementType()
        if excluded.Count > 0:
            col = col.Excluding(excluded)
        col = col.WherePasses(ElementIntersectsSolidFilter(solid))
        for el in col:
            clashes.append(el.Id)
    return clashes


def resolve_door_count_fit(vm, frame_for, level, existing_ctx=None):
    """Check the requested door count fits; if not, propose the largest count that does.
    frame_for(n): CoolerFrame with n doors.

    Returns the door count to build, or None if the user cancels.
    """
    door_n = vm.get_parsed_door_count()
    exclude_ids = list(existing_ctx.get("delete_ids", [])) if existing_ctx else []
    clashes = find_fit_clashes(vm, door_n, frame_for(door_n), level, exclude_ids)
    if not clashes:
        return door_n

    if SH.is_l(vm):
        go = "Place anyway"
        choice = forms.alert("The L-shaped cooler overlaps {0} existing wall/column element(s).".format(len(clashes)),
                             title="Walk-In Cooler doesn't fit", options=[go, "Cancel"])
        return door_n if choice == go else None

    fit_n = None
    for n in range(door_n - 1, 0, -1):
        if not find_fit_clashes(vm, n, frame_for(n), level, exclude_ids):
            fit_n = n
            break

    mullions = estimate_door_frame_mullions(vm.SelectedDoorSize.width_ft, vm.SelectedDoorSize.height_ft)
    want_w = compute_cooler_dims(vm, door_n, mullions)["ext_w"]
    msg = (
        "{0} doors make the cooler {1} wide (exterior), which overlaps {2} existing wall/column element(s).".format(
            door_n, format_feet_inches(want_w), len(clashes)
        )
    )
    keep_opt = "Keep {0} doors (overlap)".format(door_n)
    options = []
    if fit_n is not None:
        fit_w = compute_cooler_dims(vm, fit_n, mullions)["ext_w"]
        msg += "\n\n{0} door(s) fit: {1} wide.".format(fit_n, format_feet_inches(fit_w))
        options.append("Use {0} doors".format(fit_n))
    else:
        msg += "\n\nEven 1 door overlaps; check the depth or where the line starts."
    options.append(keep_opt)

    try:
        uidoc.Selection.SetElementIds(List[ElementId](clashes))
    except Exception:
        pass
    choice = forms.alert(msg, title="Walk-In Cooler doesn't fit", options=options)
    if not choice:
        return None
    if choice == keep_opt:
        return door_n
    vm.DoorCount = str(fit_n)
    return fit_n


# ---------------------------------------------------------------------------------------------------------------------
# Entry points for the window (all in Revit's API context, after bind())
# ---------------------------------------------------------------------------------------------------------------------
def new_viewmodel(existing_ctx=None, options=None):
    """(vm, relocation_notes): a view model with the project's family options; prefilled from existing_ctx."""
    level_ok = get_active_level(doc.ActiveView) is not None
    kw = options or family_options()
    if existing_ctx is not None:
        mode_desc = "grouped" if existing_ctx["is_grouped"] else "ungrouped ({0} element(s))".format(
            len(existing_ctx["delete_ids"]))
        vm = CoolerAppViewModel(is_update_mode=True, initial_status=(
            "Editing the selected {0} Walk-In Cooler. Change settings and click Update.".format(mode_desc)), **kw)
    else:
        vm = CoolerAppViewModel(**kw)
    door_sz = vm.SelectedDoorSize
    vm.FrameExtraFt = frame_extra_ft(estimate_door_frame_mullions(door_sz.width_ft, door_sz.height_ft))
    notes = []
    if existing_ctx is not None:
        _prefill_vm_from_context(vm, existing_ctx)
        stored = read_design(existing_ctx)
        if stored:
            try:
                vm.apply_settings(json.loads(stored))
            except Exception:
                pass
        if stored and existing_ctx.get("l"):
            _shifts_from_design(vm, existing_ctx["l"])
        elif stored and existing_ctx.get("bank_left_jamb") is not None:
            _bank_shift_from_design(vm, existing_ctx)
        notes = describe_relocations(existing_ctx)
        if notes:
            vm.StatusText = "Moved doors detected: {0} You will be asked to keep or restore them.".format(" ".join(notes))
    if existing_ctx is None or not stored:
        _ambient_from_site(vm)
    if not level_ok:
        vm.StatusText = "No Level found in the project: add one before placing a cooler."
    return vm, notes


def _ambient_from_site(vm):
    """A new cooler's Outdoor design and Roof ambient from the nearest city to the project's site (still editable)."""
    try:
        from walkincooler import climate as CLM
        site = CLM.site_of(doc)
        got = CLM.for_site(site[0], site[1]) if site else None
    except Exception:
        got = None
    if got:
        vm.ExteriorDesignF = u"{0:.0f}".format(got[0])
        vm.RoofAmbientF = u"{0:.0f}".format(got[1])
        vm.ClimateText = got[2]
    else:
        vm.ClimateText = u"Typical values: the project has no site location to look up"


SUMMARY = (
    "Unit: {group_name} (not a group: Select unit selects all of it)\n"
    "Clear Interior Size: {clear_dims}\n"
    "Exterior Size: {ext_dims}\n"
    "Doors: {door_count} x {door_label}\n"
    "Door Panel: {door_panel_status}\n"
    "Hinge / Opposite Offsets: {hinge_offsets}\n"
    "Relocated Doors: {relocation_status}\n"
    "Side Walk-In Door: {side_door_status}\n"
    "Back Wall Shelving Units: {shelving_count}\n"
    "Camshelving Behind Doors: {door_shelf_status}{shelf_family_note}\n"
    "Floor: {floor_status}\n"
    "Ceiling Lights: {light_count} ({circuit_status})\n"
    "Door Mullion Lights: {door_light_count} ({door_circuit_status}){door_light_note}\n"
    "Box-Top Door Light Outlets: {outlet_status}\n"
    "Occupancy Sensor: {sensor_status}\n"
    "Door Switch: {switch_status}\n"
    "Thermometer: {thermo_status}\n"
    "Safety Devices: {safety_status}\n"
    "Unit Coolers: {evap_status}\n"
    "Condensing Unit: {cu_status}\n"
    "Roof Reference Plane: {roof_status}\n"
    "Kept Unchanged (circuits untouched): {kept_note}\n"
    "Parts kept where you moved them: {moved_note}\n"
    "Access without an entry door: {access_status}\n"
    "Beer cave: {cave_status}"
)

KEPT_LABELS = {"INSUL_CEILING": "ceiling", "CEIL_LIGHT": "ceiling lights", "OCC_SENSOR": "occupancy sensor",
               "DOOR_LIGHT": "door lights", "DOOR_OUTLET": "box-top outlets", "EVAP": "unit coolers",
               "COND_UNIT": "condensing unit"}

UNCHANGED_SUMMARY = (
    "Nothing changed: the cooler already matches these settings, so the model was not touched "
    "(lights, outlets and circuits kept as they are).")


def pick_line(vm):
    """placing.Base of the cooler's back wall, drawn by the user; None: cancelled. For an L the line starts where the two
    back walls meet, and the way it is drawn says on which side wing 2 is. ValueError: it cannot be picked here; the
    window says why in its status bar."""
    if getattr(uidoc.ActiveView, "GenLevel", None) is None:
        raise ValueError(u"Open a floor plan to place the cooler without a room.")
    l = SH.is_l(vm)
    try:
        return placing.pick_base(uidoc, u"walk-in cooler",
                                 u"back wall of wing 1, from its corner with wing 2" if l else u"back wall")
    except OperationCanceledException:
        return None
    except ValueError:
        raise
    except Exception:
        raise ValueError(u"The line could not be picked in this view: {0}".format(
            traceback.format_exc().strip().split("\n")[-1]))


def _wall_at(walls, o, k):
    """Thickness of the wall whose face toward k is at the point o, or None. walls: placing.straight_walls()."""
    for p, q, half in walls:
        e = XYZ(q.X - p.X, q.Y - p.Y, 0.0)
        ln = e.GetLength()
        e, r = e.Normalize(), XYZ(o.X - p.X, o.Y - p.Y, 0.0)
        if abs(e.DotProduct(k)) < 0.001 and abs(r.DotProduct(k) - half) < 0.005 and                 -half - 0.6 <= r.DotProduct(e) <= ln + half + 0.6:
            return 2.0 * half
    return None


def line_frame(vm, b, walls=()):
    """(right, back, origin_for) of a cooler whose back wall is on the placing.Base b; origin_for(n): its front-left
    exterior corner with n doors. Sets the side of wing 2. At a wall it keeps the gap it has in a room."""
    back = b.into.Negate()
    right = XYZ(back.Y, -back.X, 0.0)
    left = b.along.DotProduct(right) > 0.0
    l = SH.is_l(vm)
    if l:
        vm.select_key("Turn", "left" if left else "right")
    need = RO.need_for(vm)
    o = b.origin
    start = _wall_at(walls, o, b.along)
    if _wall_at(walls, o, b.into) is not None:
        o = o + b.into * need.back_gap
    if start is not None and l and not need.inside:                # round the corner: from that wall's other face
        o = o - b.along * (start + need.back_gap)
    elif start is not None:
        o = o + b.along * (need.back_gap if l else need.gap)

    def origin_for(n):
        cu, cv = SH.back_start(SH.wings(vm, n), left)
        return o - right * cu - back * cv
    return right, back, origin_for


def place(vm, existing_ctx=None, relocation_notes=None, at=None, redo=None, base=None):
    """Place a new cooler (the user draws the line of its back wall) or update existing_ctx in place.
    at: (front-left exterior corner, right, back, level) worked out from the room it stands in (roomread.py).
    redo: roles to make again as designed even when nothing of their design changed, where the user moved them
    included (one of CATEGORIES, or ALL_REDO); everything else is treated as on any Update.
    base: the placing.Base of the back wall when its line was picked before (Pick room or line...).

    Returns (result dict, summary text), or None when the user cancelled. ValueError: it cannot be placed, with the
    reason (the window says it in its status bar; nothing was changed)."""
    level = at[3] if at is not None else get_active_level(doc.ActiveView)
    if level is None:
        raise ValueError(u"No level found in the project: add one before placing a cooler.")

    if existing_ctx is not None:
        sync_sharing(vm, existing_ctx)

    relocation_status = "None detected"
    if relocation_notes:
        keep_opt = "Keep doors where they are"
        restore_opt = "Restore original layout"
        choice = forms.alert(
            "These doors were moved after the cooler was placed:" + NL + NL + "- "
            + (NL + "- ").join(relocation_notes) + NL + NL
            + "Keep them in their new position, or restore the generated layout?",
            title="Walk-In Cooler: doors relocated",
            options=[keep_opt, restore_opt],
        )
        if not choice:
            return None
        if choice == keep_opt and existing_ctx.get("l"):
            vm.keep_door_layout = kept_layout_l(existing_ctx["l"])
            relocation_status = "Kept in place ({0})".format(" ".join(relocation_notes))
        elif choice == keep_opt:
            bank_moved = abs(existing_ctx.get("bank_shift_ft") or 0.0) > RELOCATION_TOL_FT
            side_moved = abs(existing_ctx.get("side_shift_ft") or 0.0) > RELOCATION_TOL_FT
            vm.keep_door_layout = {
                "left": existing_ctx.get("bank_left_jamb") if bank_moved else None,
                "old_clear_w": existing_ctx.get("old_clear_w"),
                "side_door_v": existing_ctx.get("side_door_v") if side_moved else None,
            }
            relocation_status = "Kept in place ({0})".format(" ".join(relocation_notes))
        else:
            vm.keep_door_layout = None
            relocation_status = "Restored to generated layout"

    right_vec = back_vec = origin_for = None
    if at is not None:
        origin, right_vec, back_vec = at[:3]
        if existing_ctx is not None:
            existing_ctx["old_origin"] = existing_ctx.get("box_origin")
            existing_ctx["box_origin"], existing_ctx["l"] = origin, None
    elif existing_ctx is not None:
        right_vec = existing_ctx["right_vec"]
        back_vec = existing_ctx["back_vec"]
        origin = existing_ctx["door_start_pt"]
    else:
        b = base or pick_line(vm)
        if b is None:
            return None
        right_vec, back_vec, origin_for = line_frame(vm, b, placing.straight_walls(doc, level.Id))
        if vm.ValidationMessage:                                   # the other hand of an L can need one door more
            raise ValueError(u"{0}".format(vm.ValidationMessage))
        origin = origin_for(vm.get_parsed_door_count())

    def frame_for(n):
        if existing_ctx is not None and at is None:
            anchor_to_shared(vm, existing_ctx, n)
        return resolve_cooler_frame(vm, origin_for(n) if origin_for else origin, level, right_vec, back_vec, existing_ctx)
    door_n = vm.get_parsed_door_count() if at is not None else resolve_door_count_fit(vm, frame_for, level, existing_ctx)
    if door_n is None:
        return None
    if origin_for:
        origin = origin_for(door_n)
    frame = frame_for(door_n)

    if existing_ctx is not None and not relocation_notes:
        mull = estimate_door_frame_mullions(vm.SelectedDoorSize.width_ft, vm.SelectedDoorSize.height_ft)
        eq_sel, eq_plan = equipment_selection(vm) if getattr(vm, "AddEquipment", True) else (None, None)
        sigs = build_signatures(vm, frame, level, door_n, compute_cooler_dims(vm, door_n, mull), mull,
                                eq_sel, eq_plan)
        if stored_signature(existing_ctx) == sigs["all"] and not missing_items(existing_ctx) and not redo \
                and not lights_to_turn(existing_ctx, frame, vm):
            grp = existing_ctx.get("group")
            wall = existing_ctx.get("door_wall")
            return {
                "unchanged": True, "is_update": True,
                "group_id": grp.Id if grp is not None else None,
                "group_name": get_element_name(grp.GroupType) if grp is not None else
                unit_name(vm, existing_ctx["cooler_id"]),
                "created_ids": [wall.Id] if wall is not None else [],
                "built": built_counts(existing_ctx),
            }, UNCHANGED_SUMMARY

    # Families are loaded / generated before the build's own transaction.
    load_needed_families(vm)
    shelf_family_note = ""
    if getattr(vm, "AddEquipment", True):
        try:
            equipment_family.ensure_families(doc, HOST_APP.app, _RESOURCES_DIR)
        except Exception as ex:
            shelf_family_note += " (equipment families could not be built: {0})".format(ex)
    safety = [device_family.ALARM_FAMILY, device_family.EMERGENCY_FAMILY] + (
        [device_family.BUTTON_FAMILY, device_family.RELIEF_FAMILY] if vm.SelectedBoxType.key == "freezer" else [])
    for fam_name in [device_family.THERMOMETER_FAMILY] + safety + (
            [] if _find_device_symbol(("switch",)) is not None else [device_family.SWITCH_FAMILY]):
        try:
            device_family.ensure(doc, HOST_APP.app, _RESOURCES_DIR, fam_name)
        except Exception as ex:
            shelf_family_note += " ({0} could not be built: {1})".format(fam_name, ex)
    if vm.AddDoorLights and getattr(vm.SelectedDoorLightingFamily, "builtin", False):
        try:
            doorlight_family.ensure_family(doc, HOST_APP.app, _RESOURCES_DIR)
        except Exception as ex:
            shelf_family_note += " (door light family could not be built: {0})".format(ex)
    if vm.AddDoorShelving:
        try:
            _fam, how = camshelving_family.ensure_family(doc, HOST_APP.app, _RESOURCES_DIR)
            if how != "loaded":
                shelf_family_note = " (family {0})".format(how)
        except Exception as ex:
            shelf_family_note = " (family could not be built: {0})".format(ex)

    if existing_ctx is not None:
        existing_ctx["redo"] = tuple(redo or ())
    result = build_walkin_cooler(vm, origin, level, right_vec=right_vec, back_vec=back_vec,
                                 existing_ctx=existing_ctx, door_n=door_n)
    kept_note = ", ".join(KEPT_LABELS.get(r, r) for r in result.get("kept") or []) or "nothing (all rebuilt)"
    summary = SUMMARY.format(relocation_status=relocation_status, shelf_family_note=shelf_family_note,
                             kept_note=kept_note, **result)
    return result, summary


# ---------------------------------------------------------------------------------------------------------------------
# Design settings stored with a placed cooler (extensible storage): on the group type when grouped, else on the
# display-door curtain wall. JSON of CoolerAppViewModel.settings().
# ---------------------------------------------------------------------------------------------------------------------
DESIGN_SCHEMA_GUID = U.COOLER_DESIGN             # odishared.units reads it too (Remove Unit: the calculation view)


def _design_schema():
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import AccessLevel, Schema, SchemaBuilder
    guid = System.Guid(DESIGN_SCHEMA_GUID)
    sc = Schema.Lookup(guid)
    if sc is not None:
        return sc
    sb = SchemaBuilder(guid)
    sb.SetSchemaName("ODI_WalkInCoolerDesign")
    sb.SetReadAccessLevel(AccessLevel.Public)
    sb.SetWriteAccessLevel(AccessLevel.Public)
    sb.AddSimpleField("Data", System.String)
    return sb.Finish()


def _design_host(group_id=None, door_wall=None):
    if group_id is not None and group_id != ElementId.InvalidElementId:
        grp = doc.GetElement(group_id)
        if grp is not None:
            return grp.GroupType
    return door_wall


def store_design(text, group_id=None, door_wall=None):
    """Save the design-settings text with the cooler (opens its own transaction)."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Entity
    host = _design_host(group_id, door_wall)
    if host is None:
        return False
    with Transaction(doc, "Walk-In Cooler: store design settings") as t:
        t.Start()
        ent = Entity(_design_schema())
        ent.Set[System.String]("Data", text)
        host.SetEntity(ent)
        t.Commit()
    return True


def read_design(existing_ctx):
    """The stored design-settings text of an existing cooler context, or None."""
    import System
    from Autodesk.Revit.DB.ExtensibleStorage import Schema
    sc = Schema.Lookup(System.Guid(DESIGN_SCHEMA_GUID))
    if sc is None or existing_ctx is None:
        return None
    grp = existing_ctx.get("group")
    host = _design_host(grp.Id if grp is not None else None, existing_ctx.get("door_wall"))
    try:
        ent = host.GetEntity(sc)
        if ent is None or not ent.IsValid():
            return None
        return ent.Get[System.String]("Data")
    except Exception:
        return None


def _stored_roof_elevation(existing_ctx):
    """The 'Roof elevation' text the cooler was last built with ("" when none is stored)."""
    try:
        return (json.loads(read_design(existing_ctx) or "{}").get("RoofElevationFt") or "").strip()
    except Exception:
        return ""


def door_wall_of(ids):
    """The display-door curtain wall among element ids (tagged DOOR_CW, else any curtain wall)."""
    fallback = None
    for i in ids or []:
        el = doc.GetElement(i)
        if isinstance(el, Wall) and el.CurtainGrid is not None:
            _cid, role = _parse_cooler_tag(el)
            if role == "DOOR_CW" and not wing_of(el):
                return el
            fallback = fallback or el
    return fallback
