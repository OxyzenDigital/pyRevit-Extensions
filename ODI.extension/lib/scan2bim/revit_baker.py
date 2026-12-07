# -*- coding: utf-8 -*-
"""
Revit Element Baker & Preview/Isolation Manager for Scan-to-BIM.
Creates native Revit Levels, Walls, Floors, and Ceilings inside a robust Transaction
with silent failure preprocessor, and manages DirectShape previews and non-destructive
halftone view isolation per AGENTS.md directives.
"""

import math
import os
import sys

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("System.Collections")
    from System.Collections.Generic import List

    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        BuiltInCategory,
        BuiltInParameter,
        ElementId,
        XYZ,
        Line,
        CurveLoop,
        CurveArray,
        Plane,
        Level,
        Wall,
        Floor,
        Ceiling,
        DirectShape,
        GeometryObject,
        GeometryCreationUtilities,
        OverrideGraphicSettings,
        Color as RevitColor,
        FillPatternElement,
        PointCloudInstance,
        BoundingBoxXYZ,
        Transaction,
        TransactionStatus,
        IFailuresPreprocessor,
        FailureProcessingResult,
        FailureSeverity,
        WallLocationLine,
        View3D,
        ViewFamilyType,
        ViewFamily
    )
    from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
    from Autodesk.Revit.Exceptions import OperationCanceledException
    HAS_REVIT_API = True
except ImportError:
    HAS_REVIT_API = False

    class _NetList(list):
        def Add(self, item):
            self.append(item)

        @property
        def Count(self):
            return len(self)

    class _NetListFactory(object):
        def __getitem__(self, item):
            return _NetList

        def __call__(self, *args, **kwargs):
            return _NetList(*args, **kwargs)

    List = _NetListFactory()
    IFailuresPreprocessor = object
    CurveLoop = object
    GeometryObject = object
    ElementId = object
    FillPatternElement = object
    PointCloudInstance = object
    BoundingBoxXYZ = object
    RevitColor = None
    OverrideGraphicSettings = object
    View3D = object
    ViewFamilyType = object
    ViewFamily = object

    class ISelectionFilter(object):
        pass

    class ObjectType(object):
        Element = 1

    class OperationCanceledException(Exception):
        pass


def get_id_val(elem_id):
    """Safely retrieves integer or long value of an ElementId across Revit 2024+ and earlier versions."""
    if elem_id is None:
        return -1
    if hasattr(elem_id, "Value"):
        return elem_id.Value
    if hasattr(elem_id, "IntegerValue"):
        return elem_id.IntegerValue
    try:
        return int(elem_id)
    except Exception:
        return -1


def to_element_id(val):
    """Safely constructs an Autodesk.Revit.DB.ElementId across Revit 2024+ (Int64) and older versions (Int32)."""
    if val is None:
        return None
    if isinstance(val, ElementId):
        return val
    try:
        from System import Int64
        return ElementId(Int64(val))
    except Exception:
        try:
            return ElementId(int(val))
        except Exception:
            return None


def _make_curve_loops(loop):
    """Creates a .NET List[CurveLoop] containing a single CurveLoop."""
    loops = List[CurveLoop]()
    loops.Add(loop)
    return loops


def _make_geom_objects(solid):
    """Creates a .NET List[GeometryObject] containing a single GeometryObject."""
    objs = List[GeometryObject]()
    objs.Add(solid)
    return objs


class SilentErrorPreprocessor(IFailuresPreprocessor):
    """
    Suppresses minor triangulation, geometry overlap, or tolerance warnings
    so they never roll back the creation transaction.
    """
    def PreprocessFailures(self, failuresAccessor):
        failures = failuresAccessor.GetFailureMessages()
        for failure in failures:
            try:
                severity = failure.GetSeverity()
                if severity == FailureSeverity.Warning:
                    failuresAccessor.DeleteWarning(failure)
            except Exception:
                pass
        return FailureProcessingResult.Continue


def get_solid_fill_pattern_id(doc):
    """Finds the ElementId of the first solid FillPattern in the document, or None."""
    if not HAS_REVIT_API or doc is None:
        return None
    try:
        collector = FilteredElementCollector(doc).OfClass(FillPatternElement)
        for fpe in collector:
            try:
                pat = fpe.GetFillPattern()
                if pat and pat.IsSolidFill:
                    return fpe.Id
            except Exception:
                continue
    except Exception:
        pass
    return None


def _build_preview_ogs(solid_fill_id, r, g, b, transparency=15, line_weight=5):
    """
    Constructs an OverrideGraphicSettings object for high-visibility DirectShape previews
    across 3D views, Floor Plans, and Section cuts.
    """
    if not HAS_REVIT_API or RevitColor is None:
        return None
    try:
        col = RevitColor(r, g, b)
        ogs = OverrideGraphicSettings()
        ogs.SetProjectionLineColor(col)
        ogs.SetProjectionLineWeight(line_weight)
        ogs.SetCutLineColor(col)
        ogs.SetCutLineWeight(line_weight + 1)
        if solid_fill_id is not None:
            try:
                ogs.SetSurfaceForegroundPatternId(solid_fill_id)
                ogs.SetSurfaceForegroundPatternColor(col)
                ogs.SetSurfaceForegroundPatternVisible(True)
            except Exception:
                pass
            try:
                ogs.SetCutForegroundPatternId(solid_fill_id)
                ogs.SetCutForegroundPatternColor(col)
                ogs.SetCutForegroundPatternVisible(True)
            except Exception:
                pass
        ogs.SetSurfaceTransparency(transparency)
        return ogs
    except Exception:
        return None


def _delete_element_ids(doc, elem_ids):
    """Safely deletes a list of ElementIds in a single Transaction."""
    if not HAS_REVIT_API or doc is None or not elem_ids:
        return
    t = Transaction(doc, "Scan-to-BIM: Delete Elements")
    t_opts = t.GetFailureHandlingOptions()
    t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
    t.SetFailureHandlingOptions(t_opts)
    t.Start()
    try:
        del_list = List[ElementId]()
        for eid in elem_ids:
            if doc.GetElement(eid):
                del_list.Add(eid)
        if del_list.Count > 0:
            doc.Delete(del_list)
        t.Commit()
    except Exception:
        t.RollBack()


class PreviewAndIsolationManager(object):
    """
    Manages temporary DirectShape previews, point cloud audit crosshairs, and
    non-destructive 60% halftone background isolation in the active Revit view per AGENTS.md directives.
    """
    def __init__(self):
        self.preview_element_ids = []
        self.noise_preview_ids = []
        self.region_preview_ids = []
        self.preview_id_to_region_id = {}
        self.is_regions_active = False
        self.uid_to_preview_id = {}
        self.is_noise_active = False
        self.last_preview_errors = []
        self.element_color_map = {}
        self.is_isolated = False

    def clear_geometry_preview(self, doc):
        """Permanently deletes temporary geometry DirectShape previews and clears mapping."""
        if self.preview_element_ids:
            _delete_element_ids(doc, self.preview_element_ids)
            self.preview_element_ids = []
            self.uid_to_preview_id.clear()

    def clear_region_boundaries(self, doc):
        """Permanently deletes temporary region boundary DirectShape cages and clears mapping."""
        if self.region_preview_ids:
            _delete_element_ids(doc, self.region_preview_ids)
            self.region_preview_ids = []
            self.preview_id_to_region_id.clear()
            self.is_regions_active = False

    def toggle_region_boundaries_in_revit(self, doc, view, regions_list, enable=True):
        """
        Creates or clears pickable DirectShape bounding cages for cluster_regions in Revit.
        Color coding:
        - Include: Green (34, 197, 94), transparency 78, line weight 6
        - Exclude: Red (239, 68, 68), transparency 75, line weight 6
        - EquipmentBox: Purple (168, 85, 247), transparency 62, line weight 6
        """
        self.clear_region_boundaries(doc)
        if not enable or not regions_list or not HAS_REVIT_API or doc is None:
            return []

        active_view = view or (doc.ActiveView if doc else None)
        if active_view and hasattr(active_view, "GetCategoryHidden"):
            try:
                gen_cat_id = ElementId(BuiltInCategory.OST_GenericModel)
                if active_view.GetCategoryHidden(gen_cat_id):
                    active_view.SetCategoryHidden(gen_cat_id, False)
            except Exception:
                pass

        solid_fill_id = get_solid_fill_pattern_id(doc)
        ogs_inc = _build_preview_ogs(solid_fill_id, 34, 197, 94, transparency=78, line_weight=6)
        ogs_exc = _build_preview_ogs(solid_fill_id, 239, 68, 68, transparency=75, line_weight=6)
        ogs_eq = _build_preview_ogs(solid_fill_id, 168, 85, 247, transparency=62, line_weight=6)

        created_ids = []
        t = Transaction(doc, "Scan-to-BIM: Toggle Region Boundaries")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            for r in regions_list:
                bounds = r.get("bounds")
                if not bounds or len(bounds) < 6:
                    continue
                x0, x1, y0, y1, z0, z1 = float(bounds[0]), float(bounds[1]), float(bounds[2]), float(bounds[3]), float(bounds[4]), float(bounds[5])
                min_x, max_x = min(x0, x1), max(x0, x1)
                min_y, max_y = min(y0, y1), max(y0, y1)
                min_z, max_z = min(z0, z1), max(z0, z1)
                dx = max_x - min_x
                dy = max_y - min_y
                dz = max(0.3, max_z - min_z)
                if dx < 0.2 or dy < 0.2 or dz < 0.2:
                    continue

                c0 = XYZ(min_x, min_y, min_z)
                c1 = XYZ(max_x, min_y, min_z)
                c2 = XYZ(max_x, max_y, min_z)
                c3 = XYZ(min_x, max_y, min_z)

                loop = CurveLoop()
                loop.Append(Line.CreateBound(c0, c1))
                loop.Append(Line.CreateBound(c1, c2))
                loop.Append(Line.CreateBound(c2, c3))
                loop.Append(Line.CreateBound(c3, c0))

                try:
                    solid = GeometryCreationUtilities.CreateExtrusionGeometry(
                        _make_curve_loops(loop), XYZ.BasisZ, dz
                    )
                    ds = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))
                    ds.SetShape(_make_geom_objects(solid))
                    reg_id = str(r.get("region_id", ""))
                    ds.Name = "Scan2BIM_Region_" + reg_id

                    act = r.get("action") or r.get("action_mode", "Include")
                    ogs = ogs_eq if act == "EquipmentBox" else (ogs_exc if act == "Exclude" else ogs_inc)
                    if active_view and ogs:
                        active_view.SetElementOverrides(ds.Id, ogs)

                    eid_val = get_id_val(ds.Id)
                    self.preview_id_to_region_id[eid_val] = reg_id
                    self.region_preview_ids.append(ds.Id)
                    created_ids.append(ds.Id)
                except Exception:
                    continue

            t.Commit()
            self.is_regions_active = bool(self.region_preview_ids)
        except Exception:
            t.RollBack()
            self.is_regions_active = False

        return created_ids

    def pick_regions_interactively(self, uidoc, doc, view, regions_list):
        """
        Allows interactive picking of region DirectShape cages in the Revit model.
        Returns list of picked region_id strings.
        """
        if not HAS_REVIT_API or uidoc is None or doc is None:
            return []

        if not self.is_regions_active or not self.region_preview_ids:
            self.toggle_region_boundaries_in_revit(doc, view, regions_list, enable=True)

        if not self.region_preview_ids:
            return []

        allowed = set(self.preview_id_to_region_id.keys())

        class RegionCageFilter(ISelectionFilter):
            def __init__(self, allowed_ids):
                self.allowed_ids = allowed_ids

            def AllowElement(self, elem):
                if elem is None:
                    return False
                return get_id_val(elem.Id) in self.allowed_ids

            def AllowReference(self, reference, position):
                return False

        try:
            refs = uidoc.Selection.PickObjects(
                ObjectType.Element,
                RegionCageFilter(allowed),
                "Click region cages to toggle Include/Exclude, then press Finish"
            )
            picked_ids = []
            if refs:
                for ref in refs:
                    eid_val = get_id_val(ref.ElementId)
                    if eid_val in self.preview_id_to_region_id:
                        picked_ids.append(self.preview_id_to_region_id[eid_val])
            return picked_ids
        except OperationCanceledException:
            return []
        except Exception:
            return []

    def create_preview_directshapes(self, doc, candidate_dicts, view=None):
        """
        Generates temporary DirectShape (OST_GenericModel) geometries for checked candidates.
        Distinct category colors:
        - Walls: Blue (RGB: 0, 120, 215)
        - Floors: Green (RGB: 34, 197, 94)
        - Ceilings: Purple (RGB: 168, 85, 247)
        """
        if not HAS_REVIT_API or doc is None:
            return []

        # 1. Clear previous previews first
        self.clear_geometry_preview(doc)
        self.last_preview_errors = []

        active_view = view or (doc.ActiveView if doc else None)

        # 2. Ensure OST_GenericModel is unhidden in active_view
        if active_view and hasattr(active_view, "GetCategoryHidden"):
            try:
                gen_cat_id = ElementId(BuiltInCategory.OST_GenericModel)
                if active_view.GetCategoryHidden(gen_cat_id):
                    active_view.SetCategoryHidden(gen_cat_id, False)
            except Exception:
                pass

        solid_fill_id = get_solid_fill_pattern_id(doc)
        created_ids = []

        # Build high-visibility category graphic overrides
        ogs_wall_full = _build_preview_ogs(solid_fill_id, 0, 120, 215, transparency=15, line_weight=5)        # Blue
        ogs_wall_low = _build_preview_ogs(solid_fill_id, 6, 182, 212, transparency=15, line_weight=5)         # Cyan
        ogs_wall_soffit = _build_preview_ogs(solid_fill_id, 245, 158, 11, transparency=15, line_weight=5)     # Amber
        ogs_wall_equip = _build_preview_ogs(solid_fill_id, 156, 163, 175, transparency=15, line_weight=5)     # Slate Gray

        wall_ogs_map = {
            "Full Walls": ogs_wall_full,
            "Low / Parapet / Stepped Walls": ogs_wall_low,
            "Ceiling Soffits / Bulkheads": ogs_wall_soffit,
            "Equipment / Clutter Boxes": ogs_wall_equip
        }

        ogs_floor = _build_preview_ogs(solid_fill_id, 34, 197, 94, transparency=15, line_weight=5)
        ogs_ceiling = _build_preview_ogs(solid_fill_id, 168, 85, 247, transparency=15, line_weight=5)

        t = Transaction(doc, "Scan-to-BIM: Create Previews")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            # 1. Walls
            for w in candidate_dicts.get("walls", []):
                if not w.get("checked", True):
                    continue
                sp = w.get("start_point", [0, 0, 0])
                ep = w.get("end_point", [0, 0, 0])
                elev = float(w.get("elevation_ft", 0.0))
                sp_z = float(w.get("base_elevation_ft", sp[2] if len(sp) >= 3 else elev))
                t_ft = max(0.20, float(w.get("thickness_ft", 0.50)))
                h_ft = max(0.5, float(w.get("height_ft", 10.0)))

                dx = ep[0] - sp[0]
                dy = ep[1] - sp[1]
                length = math.hypot(dx, dy)
                if length < 0.20:
                    continue

                ux, uy = dx / length, dy / length
                nx, ny = -uy, ux
                half_t = t_ft / 2.0

                c0 = XYZ(sp[0] - half_t * nx, sp[1] - half_t * ny, sp_z)
                c1 = XYZ(ep[0] - half_t * nx, ep[1] - half_t * ny, sp_z)
                c2 = XYZ(ep[0] + half_t * nx, ep[1] + half_t * ny, sp_z)
                c3 = XYZ(sp[0] + half_t * nx, sp[1] + half_t * ny, sp_z)

                loop = CurveLoop()
                loop.Append(Line.CreateBound(c0, c1))
                loop.Append(Line.CreateBound(c1, c2))
                loop.Append(Line.CreateBound(c2, c3))
                loop.Append(Line.CreateBound(c3, c0))

                try:
                    solid = GeometryCreationUtilities.CreateExtrusionGeometry(
                        _make_curve_loops(loop), XYZ.BasisZ, h_ft
                    )
                    ds = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))
                    ds.SetShape(_make_geom_objects(solid))
                    uid = w.get("uid", "Wall")
                    ds.Name = "Scan2BIM_Preview_" + str(uid)
                    created_ids.append(ds.Id)
                    self.uid_to_preview_id[str(uid)] = get_id_val(ds.Id)

                    subcat = w.get("wall_subcategory", "Full Walls")
                    ogs_wall = wall_ogs_map.get(subcat, ogs_wall_full)
                    if active_view and ogs_wall:
                        active_view.SetElementOverrides(ds.Id, ogs_wall)
                except Exception as ex:
                    self.last_preview_errors.append("Wall preview error: {}".format(str(ex)))
                    continue

            # 2. Floors & Ceilings
            for cat_key, slab_list, thick, ogs_slab, extrude_dir in [
                ("Floors", candidate_dicts.get("floors", []), 0.50, ogs_floor, -XYZ.BasisZ),
                ("Ceilings", candidate_dicts.get("ceilings", []), 0.20, ogs_ceiling, -XYZ.BasisZ)
            ]:
                for s in slab_list:
                    if not s.get("checked", True):
                        continue
                    boundary = s.get("boundary", [])
                    if len(boundary) > 1 and math.hypot(boundary[0][0] - boundary[-1][0], boundary[0][1] - boundary[-1][1]) < 0.05:
                        distinct = boundary[:-1]
                    else:
                        distinct = boundary

                    n_pts = len(distinct)
                    if n_pts < 3:
                        continue

                    elev = float(s.get("elevation_ft", 0.0))
                    loop = CurveLoop()
                    valid_loop = True
                    for i in range(n_pts):
                        p1_z = distinct[i][2] if len(distinct[i]) >= 3 else elev
                        p2_z = distinct[(i + 1) % n_pts][2] if len(distinct[(i + 1) % n_pts]) >= 3 else elev
                        p1 = XYZ(distinct[i][0], distinct[i][1], p1_z)
                        p2 = XYZ(distinct[(i + 1) % n_pts][0], distinct[(i + 1) % n_pts][1], p2_z)
                        if p1.DistanceTo(p2) < 0.20:
                            valid_loop = False
                            break
                        loop.Append(Line.CreateBound(p1, p2))

                    if not valid_loop:
                        continue

                    try:
                        solid = GeometryCreationUtilities.CreateExtrusionGeometry(
                            _make_curve_loops(loop), extrude_dir, thick
                        )
                        ds = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))
                        ds.SetShape(_make_geom_objects(solid))
                        uid = s.get("uid", cat_key)
                        ds.Name = "Scan2BIM_Preview_" + str(uid)
                        created_ids.append(ds.Id)
                        self.uid_to_preview_id[str(uid)] = get_id_val(ds.Id)

                        if active_view and ogs_slab:
                            active_view.SetElementOverrides(ds.Id, ogs_slab)
                    except Exception as ex:
                        self.last_preview_errors.append("{} preview error: {}".format(cat_key, str(ex)))
                        continue

            t.Commit()
            self.preview_element_ids.extend(created_ids)
        except Exception as ex:
            t.RollBack()
            self.last_preview_errors.append("DirectShape transaction rollback: {}".format(str(ex)))

        return created_ids

    def toggle_halftone_isolation(self, doc, view, enable=True):
        """
        Applies non-destructive 60% halftone + 60% surface transparency to all
        unselected background elements in view per Directive #4.
        Skips PointCloudInstance, cameras, section boxes, and active preview elements.
        """
        if not HAS_REVIT_API or doc is None or view is None:
            return

        t = Transaction(doc, "Scan-to-BIM: Toggle Isolation")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            skip_id_set = set(get_id_val(eid) for eid in self.preview_element_ids)
            skip_id_set.update(get_id_val(eid) for eid in self.noise_preview_ids)
            skip_id_set.update(get_id_val(eid) for eid in self.region_preview_ids)
            view_id_val = get_id_val(view.Id)

            if enable:
                collector = (
                    FilteredElementCollector(doc, view.Id)
                    .WhereElementIsNotElementType()
                    .ToElementIds()
                )
                ogs = OverrideGraphicSettings()
                ogs.SetHalftone(True)
                ogs.SetSurfaceTransparency(60)

                for eid in collector:
                    val = get_id_val(eid)
                    if val in skip_id_set or val == view_id_val:
                        continue
                    try:
                        elem = doc.GetElement(eid)
                        if not elem:
                            continue

                        # Skip point clouds, cameras, section boxes
                        cat = getattr(elem, "Category", None)
                        cat_id_val = get_id_val(cat.Id) if cat else -1
                        if cat_id_val in (
                            int(BuiltInCategory.OST_PointClouds),
                            int(BuiltInCategory.OST_Cameras),
                            int(BuiltInCategory.OST_SectionBox)
                        ) or isinstance(elem, PointCloudInstance) or elem.GetType().Name == "PointCloudInstance":
                            continue

                        # Cache original setting if not already cached
                        if val not in self.element_color_map:
                            self.element_color_map[val] = view.GetElementOverrides(eid)
                        view.SetElementOverrides(eid, ogs)
                    except Exception:
                        continue

                self.is_isolated = True

            else:
                # Restore original overrides
                for val, orig_ogs in self.element_color_map.items():
                    eid = to_element_id(val)
                    if eid and doc.GetElement(eid):
                        try:
                            view.SetElementOverrides(eid, orig_ogs)
                        except Exception:
                            pass
                self.element_color_map.clear()
                self.is_isolated = False

            t.Commit()
        except Exception:
            t.RollBack()

    def toggle_noise_point_cloud_preview(self, doc, view, audit_data, marker_size=0.30, enable=True):
        """
        Toggles 3D DirectShape crosshair visualizations for audit inliers (Green) and noise (Red).
        Caps at 500 points per cloud for instant rendering without viewport latency.
        """
        if not HAS_REVIT_API or doc is None:
            return

        if not enable:
            if self.noise_preview_ids:
                _delete_element_ids(doc, self.noise_preview_ids)
                self.noise_preview_ids = []
            self.is_noise_active = False
            return

        if self.noise_preview_ids:
            _delete_element_ids(doc, self.noise_preview_ids)
            self.noise_preview_ids = []

        if not audit_data:
            self.is_noise_active = False
            return

        active_view = view or (doc.ActiveView if doc else None)
        solid_fill_id = get_solid_fill_pattern_id(doc)
        created_noise_ids = []

        def _build_crosshairs(pt_list, max_pts=500):
            lines = List[GeometryObject]()
            h = marker_size / 2.0
            for p in pt_list[:max_pts]:
                x, y, z = float(p[0]), float(p[1]), float(p[2])
                try:
                    lines.Add(Line.CreateBound(XYZ(x - h, y, z), XYZ(x + h, y, z)))
                    lines.Add(Line.CreateBound(XYZ(x, y - h, z), XYZ(x, y + h, z)))
                    lines.Add(Line.CreateBound(XYZ(x, y, z - h), XYZ(x, y, z + h)))
                except Exception:
                    continue
            return lines

        inlier_pts = audit_data.get("inlier_sample", [])
        noise_pts = audit_data.get("noise_sample", [])

        t = Transaction(doc, "Scan-to-BIM: Toggle Noise Cloud Preview")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            # 1. Inliers -> Emerald Green (34, 197, 94)
            if inlier_pts:
                in_lines = _build_crosshairs(inlier_pts, max_pts=500)
                if in_lines.Count > 0:
                    ds_in = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))
                    ds_in.SetShape(in_lines)
                    ds_in.Name = "Scan2BIM_Useful_Inliers"
                    created_noise_ids.append(ds_in.Id)
                    if active_view:
                        ogs_in = _build_preview_ogs(solid_fill_id, 34, 197, 94, transparency=0, line_weight=4)
                        if ogs_in:
                            active_view.SetElementOverrides(ds_in.Id, ogs_in)

            # 2. Rejected Noise -> Red (239, 68, 68)
            if noise_pts:
                no_lines = _build_crosshairs(noise_pts, max_pts=500)
                if no_lines.Count > 0:
                    ds_no = DirectShape.CreateElement(doc, ElementId(BuiltInCategory.OST_GenericModel))
                    ds_no.SetShape(no_lines)
                    ds_no.Name = "Scan2BIM_Rejected_Noise"
                    created_noise_ids.append(ds_no.Id)
                    if active_view:
                        ogs_no = _build_preview_ogs(solid_fill_id, 239, 68, 68, transparency=0, line_weight=4)
                        if ogs_no:
                            active_view.SetElementOverrides(ds_no.Id, ogs_no)

            t.Commit()
            self.noise_preview_ids.extend(created_noise_ids)
            self.is_noise_active = bool(self.noise_preview_ids)
        except Exception:
            t.RollBack()
            self.is_noise_active = False

    def clear_preview_and_restore(self, doc, view):
        """Removes view overrides and permanently deletes all temporary geometry & noise previews."""
        if not HAS_REVIT_API or doc is None:
            return

        # Restore view overrides first
        if self.is_isolated and view:
            self.toggle_halftone_isolation(doc, view, enable=False)

        self.clear_region_boundaries(doc)

        all_to_del = list(self.preview_element_ids) + list(self.noise_preview_ids)
        if all_to_del:
            _delete_element_ids(doc, all_to_del)

        self.preview_element_ids = []
        self.noise_preview_ids = []
        self.uid_to_preview_id.clear()
        self.is_noise_active = False

    def zoom_and_highlight_candidate(self, uidoc, doc, view, candidate_dict):
        """
        Computes world AABB of candidate_dict padded by 4.0 ft, calls ZoomAndCenterRectangle
        on the matching UIView, and selects the corresponding DirectShape preview in Revit selection.
        """
        if not HAS_REVIT_API or uidoc is None or candidate_dict is None:
            return

        coords = []
        if "start_point" in candidate_dict and "end_point" in candidate_dict:
            sp = candidate_dict["start_point"]
            ep = candidate_dict["end_point"]
            h = float(candidate_dict.get("height_ft", 10.0))
            coords.append((sp[0], sp[1], sp[2]))
            coords.append((ep[0], ep[1], ep[2]))
            coords.append((sp[0], sp[1], sp[2] + h))
            coords.append((ep[0], ep[1], ep[2] + h))
        elif "boundary" in candidate_dict:
            elev = float(candidate_dict.get("elevation_ft", 0.0))
            for pt in candidate_dict.get("boundary", []):
                pz = pt[2] if len(pt) >= 3 else elev
                coords.append((pt[0], pt[1], pz))

        if not coords:
            return

        pad = 4.0
        min_x = min(c[0] for c in coords) - pad
        max_x = max(c[0] for c in coords) + pad
        min_y = min(c[1] for c in coords) - pad
        max_y = max(c[1] for c in coords) + pad
        min_z = min(c[2] for c in coords) - 2.0
        max_z = max(c[2] for c in coords) + 2.0

        target_view = view or (doc.ActiveView if doc else None)
        target_uiview = None
        if target_view and hasattr(uidoc, "GetOpenUIViews"):
            try:
                for uv in uidoc.GetOpenUIViews():
                    if get_id_val(uv.ViewId) == get_id_val(target_view.Id):
                        target_uiview = uv
                        break
            except Exception:
                pass

        if target_uiview and hasattr(target_uiview, "ZoomAndCenterRectangle"):
            try:
                target_uiview.ZoomAndCenterRectangle(XYZ(min_x, min_y, min_z), XYZ(max_x, max_y, max_z))
            except Exception:
                pass

        uid = candidate_dict.get("uid")
        if uid and str(uid) in self.uid_to_preview_id:
            ds_val = self.uid_to_preview_id[str(uid)]
            ds_id = to_element_id(ds_val)
            if ds_id and hasattr(uidoc, "Selection"):
                try:
                    sel_list = List[ElementId]()
                    sel_list.Add(ds_id)
                    uidoc.Selection.SetElementIds(sel_list)
                except Exception:
                    pass


# =============================================================================
# NATIVE REVIT ELEMENT BAKER
# =============================================================================

def bake_checked_candidates(doc, candidate_dicts):
    """
    Creates native Revit Levels, Walls, Floors, and Ceilings inside a single Transaction.
    Returns:
    {
      "created_levels": int,
      "created_walls": int,
      "created_floors": int,
      "created_ceilings": int
    }
    """
    results = {
        "created_levels": 0,
        "created_walls": 0,
        "created_floors": 0,
        "created_ceilings": 0,
        "created_equipment": 0
    }
    if not HAS_REVIT_API or doc is None:
        return results

    t = Transaction(doc, "Scan-to-BIM: Bake Elements")
    t_opts = t.GetFailureHandlingOptions()
    t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
    t.SetFailureHandlingOptions(t_opts)

    t.Start()
    try:
        level_id_map = {}  # uid (e.g. 'LVL_1' or catalog int ID) -> ElementId

        # Seed catalog existing levels
        all_levels = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_Levels)
            .WhereElementIsNotElementType()
            .ToElements()
        )
        for lvl in all_levels:
            val = get_id_val(lvl.Id)
            level_id_map[val] = lvl.Id
            level_id_map[str(val)] = lvl.Id

        # Fallback level if needed
        fallback_level_id = all_levels[0].Id if all_levels else None

        # ---------------------------------------------------------------------
        # 1. Bake Levels
        # ---------------------------------------------------------------------
        for lvl_cand in candidate_dicts.get("levels", []):
            if not lvl_cand.get("checked", True) or lvl_cand.get("is_existing", False):
                continue
            elev = float(lvl_cand.get("elevation_ft", 0.0))
            name = str(lvl_cand.get("name", "Scan Level"))
            uid = lvl_cand.get("uid", "")
            temp_id = lvl_cand.get("temp_id")

            try:
                new_lvl = Level.Create(doc, elev)
                try:
                    new_lvl.Name = name
                except Exception:
                    pass
                if uid:
                    level_id_map[uid] = new_lvl.Id
                    level_id_map[str(uid)] = new_lvl.Id
                if temp_id is not None:
                    level_id_map[temp_id] = new_lvl.Id
                    level_id_map[str(temp_id)] = new_lvl.Id
                val = get_id_val(new_lvl.Id)
                level_id_map[val] = new_lvl.Id
                level_id_map[str(val)] = new_lvl.Id
                results["created_levels"] += 1
            except Exception:
                continue

        # ---------------------------------------------------------------------
        # 2. Bake Walls
        # ---------------------------------------------------------------------
        for w in candidate_dicts.get("walls", []):
            if not w.get("checked", True):
                continue

            sp = w.get("start_point", [0, 0, 0])
            ep = w.get("end_point", [0, 0, 0])
            elev = float(w.get("elevation_ft", 0.0))
            sp_z = float(w.get("base_elevation_ft", sp[2] if len(sp) >= 3 else elev))
            ep_z = float(w.get("base_elevation_ft", ep[2] if len(ep) >= 3 else elev))
            p1 = XYZ(sp[0], sp[1], sp_z)
            p2 = XYZ(ep[0], ep[1], ep_z)
            if p1.DistanceTo(p2) < 0.50:
                continue

            # Resolve base level ID
            base_key = w.get("matched_base_level_id")
            if base_key is None:
                base_key = w.get("base_level_id")
            base_lvl_id = level_id_map.get(base_key)
            if not base_lvl_id and base_key is not None:
                base_lvl_id = to_element_id(base_key)
            if not base_lvl_id or not doc.GetElement(base_lvl_id):
                base_lvl_id = fallback_level_id

            if not base_lvl_id:
                continue

            base_lvl_elem = doc.GetElement(base_lvl_id)
            base_lvl_elev = float(base_lvl_elem.Elevation) if (base_lvl_elem and hasattr(base_lvl_elem, "Elevation")) else 0.0
            base_offset = float(w.get("base_offset_ft", sp_z - base_lvl_elev))

            # Resolve wall type ID
            wt_key = w.get("matched_type_id")
            if wt_key is None:
                wt_key = w.get("wall_type_id")
            wt_id = to_element_id(wt_key) if wt_key is not None else None

            if (not wt_id or not doc.GetElement(wt_id)) and w.get("wall_type_name"):
                target_wt_name = str(w.get("wall_type_name"))
                for wt_elem in (
                    FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Walls)
                    .WhereElementIsElementType()
                    .ToElements()
                ):
                    try:
                        if wt_elem.Name == target_wt_name:
                            wt_id = wt_elem.Id
                            break
                    except Exception:
                        continue

            if not wt_id or not doc.GetElement(wt_id):
                # Pick any available WallType
                first_wt = (
                    FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Walls)
                    .WhereElementIsElementType()
                    .FirstElement()
                )
                if first_wt:
                    wt_id = first_wt.Id
                else:
                    continue

            height = max(0.5, float(w.get("height_ft", 10.0)))
            curve = Line.CreateBound(p1, p2)

            try:
                # Wall.Create(doc, curve, wallTypeId, levelId, height, offset, flip, structural)
                new_wall = Wall.Create(doc, curve, wt_id, base_lvl_id, height, base_offset, False, False)

                p_base_off = new_wall.get_Parameter(BuiltInParameter.WALL_BASE_OFFSET)
                if p_base_off and not p_base_off.IsReadOnly:
                    p_base_off.Set(base_offset)

                # Set location line
                loc_line_str = w.get("location_line", "WallCenterline")
                p_loc = new_wall.get_Parameter(BuiltInParameter.WALL_KEY_REF_PARAM)
                if p_loc and not p_loc.IsReadOnly:
                    if loc_line_str == "FinishFaceExterior":
                        p_loc.Set(int(WallLocationLine.FinishFaceExterior))
                    elif loc_line_str == "FinishFaceInterior":
                        p_loc.Set(int(WallLocationLine.FinishFaceInterior))
                    else:
                        p_loc.Set(int(WallLocationLine.WallCenterline))

                # Set top constraint: ONLY for Full Walls with matching level
                subcat = w.get("wall_subcategory", "Full Walls")
                top_key = w.get("matched_top_level_id")
                top_lvl_id = level_id_map.get(top_key)
                if not top_lvl_id and top_key is not None:
                    top_lvl_id = to_element_id(top_key)

                p_top = new_wall.get_Parameter(BuiltInParameter.WALL_HEIGHT_TYPE)
                p_user_h = new_wall.get_Parameter(BuiltInParameter.WALL_USER_HEIGHT_PARAM)

                top_elem = doc.GetElement(top_lvl_id) if top_lvl_id else None
                top_lvl_elev = float(top_elem.Elevation) if (top_elem and hasattr(top_elem, "Elevation")) else None

                if (subcat == "Full Walls" and top_lvl_id and top_elem and
                    get_id_val(top_lvl_id) != get_id_val(base_lvl_id) and
                    top_lvl_elev is not None and abs((sp_z + height) - top_lvl_elev) <= 0.65):
                    if p_top and not p_top.IsReadOnly:
                        p_top.Set(top_lvl_id)
                else:
                    if p_top and not p_top.IsReadOnly:
                        try:
                            p_top.Set(ElementId.InvalidElementId)
                        except Exception:
                            pass
                    if p_user_h and not p_user_h.IsReadOnly:
                        p_user_h.Set(height)

                results["created_walls"] += 1
            except Exception:
                continue

        # ---------------------------------------------------------------------
        # 3. Bake Floors
        # ---------------------------------------------------------------------
        for flr in candidate_dicts.get("floors", []):
            if not flr.get("checked", True):
                continue

            elev = float(flr.get("elevation_ft", 0.0))
            boundary = flr.get("boundary", [])
            if len(boundary) > 1 and math.hypot(boundary[0][0] - boundary[-1][0], boundary[0][1] - boundary[-1][1]) < 0.05:
                distinct = boundary[:-1]
            else:
                distinct = boundary

            n_pts = len(distinct)
            if n_pts < 3:
                continue

            loop = CurveLoop()
            valid_loop = True
            for i in range(n_pts):
                p1_z = distinct[i][2] if len(distinct[i]) >= 3 else elev
                p2_z = distinct[(i + 1) % n_pts][2] if len(distinct[(i + 1) % n_pts]) >= 3 else elev
                p1 = XYZ(distinct[i][0], distinct[i][1], p1_z)
                p2 = XYZ(distinct[(i + 1) % n_pts][0], distinct[(i + 1) % n_pts][1], p2_z)
                if p1.DistanceTo(p2) < 0.50:
                    valid_loop = False
                    break
                loop.Append(Line.CreateBound(p1, p2))

            if not valid_loop:
                continue

            # Resolve level
            lvl_key = flr.get("matched_level_id")
            lvl_id = level_id_map.get(lvl_key)
            if not lvl_id and lvl_key is not None:
                lvl_id = to_element_id(lvl_key)
            if not lvl_id or not doc.GetElement(lvl_id):
                lvl_id = fallback_level_id

            if not lvl_id:
                continue

            # Resolve floor type
            ft_key = flr.get("matched_type_id")
            ft_id = to_element_id(ft_key) if ft_key is not None else None

            if not ft_id or not doc.GetElement(ft_id):
                first_ft = (
                    FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Floors)
                    .WhereElementIsElementType()
                    .FirstElement()
                )
                if first_ft:
                    ft_id = first_ft.Id
                else:
                    continue

            try:
                # Modern Revit 2022+ Floor.Create
                new_flr = Floor.Create(doc, _make_curve_loops(loop), ft_id, lvl_id)
                # Offset if elevation deviates from level
                lvl_elem = doc.GetElement(lvl_id)
                if lvl_elem and hasattr(lvl_elem, "Elevation"):
                    elev_diff = elev - lvl_elem.Elevation
                    if abs(elev_diff) > 0.01:
                        p_off = new_flr.get_Parameter(BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM)
                        if p_off and not p_off.IsReadOnly:
                            p_off.Set(elev_diff)
                results["created_floors"] += 1
            except Exception:
                continue

        # ---------------------------------------------------------------------
        # 4. Bake Ceilings
        # ---------------------------------------------------------------------
        for clg in candidate_dicts.get("ceilings", []):
            if not clg.get("checked", True):
                continue

            elev = float(clg.get("elevation_ft", 10.0))
            boundary = clg.get("boundary", [])
            if len(boundary) > 1 and math.hypot(boundary[0][0] - boundary[-1][0], boundary[0][1] - boundary[-1][1]) < 0.05:
                distinct = boundary[:-1]
            else:
                distinct = boundary

            n_pts = len(distinct)
            if n_pts < 3:
                continue

            loop = CurveLoop()
            valid_loop = True
            for i in range(n_pts):
                p1_z = distinct[i][2] if len(distinct[i]) >= 3 else elev
                p2_z = distinct[(i + 1) % n_pts][2] if len(distinct[(i + 1) % n_pts]) >= 3 else elev
                p1 = XYZ(distinct[i][0], distinct[i][1], p1_z)
                p2 = XYZ(distinct[(i + 1) % n_pts][0], distinct[(i + 1) % n_pts][1], p2_z)
                if p1.DistanceTo(p2) < 0.50:
                    valid_loop = False
                    break
                loop.Append(Line.CreateBound(p1, p2))

            if not valid_loop:
                continue

            lvl_key = clg.get("matched_level_id")
            lvl_id = level_id_map.get(lvl_key)
            if not lvl_id and lvl_key is not None:
                lvl_id = to_element_id(lvl_key)
            if not lvl_id or not doc.GetElement(lvl_id):
                lvl_id = fallback_level_id

            if not lvl_id:
                continue

            ct_key = clg.get("matched_type_id")
            ct_id = to_element_id(ct_key) if ct_key is not None else None

            if not ct_id or not doc.GetElement(ct_id):
                first_ct = (
                    FilteredElementCollector(doc)
                    .OfCategory(BuiltInCategory.OST_Ceilings)
                    .WhereElementIsElementType()
                    .FirstElement()
                )
                if first_ct:
                    ct_id = first_ct.Id
                else:
                    continue

            try:
                # Modern Revit 2022+ Ceiling.Create
                new_clg = Ceiling.Create(doc, _make_curve_loops(loop), ct_id, lvl_id)
                lvl_elem = doc.GetElement(lvl_id)
                if lvl_elem and hasattr(lvl_elem, "Elevation"):
                    elev_diff = elev - lvl_elem.Elevation
                    p_off = new_clg.get_Parameter(BuiltInParameter.CEILING_HEIGHTABOVELEVEL_PARAM)
                    if p_off and not p_off.IsReadOnly:
                        p_off.Set(elev_diff)
                results["created_ceilings"] += 1
            except Exception:
                continue

        # ---------------------------------------------------------------------
        # 5. Bake Equipment Boxes (DirectShape)
        # ---------------------------------------------------------------------
        for eq in candidate_dicts.get("equipment_boxes", []):
            if not eq.get("checked", True):
                continue
            bounds = eq.get("bounds")
            if not bounds or len(bounds) < 6:
                continue
            x0, x1, y0, y1, z0, z1 = float(bounds[0]), float(bounds[1]), float(bounds[2]), float(bounds[3]), float(bounds[4]), float(bounds[5])
            min_x, max_x = min(x0, x1), max(x0, x1)
            min_y, max_y = min(y0, y1), max(y0, y1)
            min_z, max_z = min(z0, z1), max(z0, z1)
            dx = max_x - min_x
            dy = max_y - min_y
            dz = max(0.3, max_z - min_z)
            if dx < 0.2 or dy < 0.2 or dz < 0.2:
                continue

            c0 = XYZ(min_x, min_y, min_z)
            c1 = XYZ(max_x, min_y, min_z)
            c2 = XYZ(max_x, max_y, min_z)
            c3 = XYZ(min_x, max_y, min_z)

            loop = CurveLoop()
            loop.Append(Line.CreateBound(c0, c1))
            loop.Append(Line.CreateBound(c1, c2))
            loop.Append(Line.CreateBound(c2, c3))
            loop.Append(Line.CreateBound(c3, c0))

            try:
                solid = GeometryCreationUtilities.CreateExtrusionGeometry(
                    _make_curve_loops(loop), XYZ.BasisZ, dz
                )
                try:
                    cat_id = ElementId(BuiltInCategory.OST_MechanicalEquipment)
                except Exception:
                    cat_id = ElementId(BuiltInCategory.OST_GenericModel)

                ds = DirectShape.CreateElement(doc, cat_id)
                ds.SetShape(_make_geom_objects(solid))
                reg_id = str(eq.get("region_id", eq.get("uid", "")))
                ds.Name = "ODI_EquipmentBox_" + reg_id
                results["created_equipment"] += 1
            except Exception:
                continue

        t.Commit()
    except Exception:
        t.RollBack()

    return results


# =============================================================================
# REUSABLE WORKING VIEW & MACRO-ZONE MANAGERS
# =============================================================================

def focus_working_zone_view(uidoc, doc, zone_bounds, use_dedicated_3d=False):
    """
    Directs a 3D view to the spatial zone specified by zone_bounds:
    (min_x, max_x, min_y, max_y, min_z, max_z).
    Sets an active Section Box to crop the 3D volume, switches view if needed,
    and zooms the active viewport.
    Returns: {"view_name": str, "bounds": tuple, "summary": str} or None.
    """
    if not HAS_REVIT_API or doc is None or zone_bounds is None or len(zone_bounds) < 6:
        return None

    min_x, max_x, min_y, max_y, min_z, max_z = [float(b) for b in zone_bounds[:6]]

    # 1. Determine target 3D view
    target_view = None
    if not use_dedicated_3d and doc.ActiveView and isinstance(doc.ActiveView, View3D) and not doc.ActiveView.IsTemplate:
        target_view = doc.ActiveView
    else:
        # Look for existing view named ODI_Scan2BIM_Working3D
        collector = FilteredElementCollector(doc).OfClass(View3D)
        for v in collector:
            if not v.IsTemplate and v.Name == "ODI_Scan2BIM_Working3D":
                target_view = v
                break

        if target_view is None:
            # Create a new dedicated isometric 3D view
            vft_col = FilteredElementCollector(doc).OfClass(ViewFamilyType)
            three_d_vft = next(
                (vft for vft in vft_col if getattr(vft, "ViewFamily", None) == ViewFamily.ThreeDimensional),
                None
            )
            if not three_d_vft:
                return None

            t_create = Transaction(doc, "Scan-to-BIM: Create Working 3D View")
            t_opts = t_create.GetFailureHandlingOptions()
            t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
            t_create.SetFailureHandlingOptions(t_opts)
            t_create.Start()
            try:
                target_view = View3D.CreateIsometric(doc, three_d_vft.Id)
                target_view.Name = "ODI_Scan2BIM_Working3D"
                t_create.Commit()
            except Exception:
                t_create.RollBack()
                return None

    # 2. Set active section box inside a Transaction
    t_box = Transaction(doc, "Scan-to-BIM: Focus Working Zone")
    t_opts = t_box.GetFailureHandlingOptions()
    t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
    t_box.SetFailureHandlingOptions(t_opts)
    t_box.Start()
    bbox = None
    try:
        bbox = BoundingBoxXYZ()
        bbox.Min = XYZ(min_x, min_y, min_z)
        bbox.Max = XYZ(max_x, max_y, max_z)
        target_view.SetSectionBox(bbox)
        target_view.IsSectionBoxActive = True
        t_box.Commit()
    except Exception:
        t_box.RollBack()
        return None

    # 3. Switch active view if different (outside transaction per Revit API rules)
    if uidoc and doc.ActiveView and get_id_val(target_view.Id) != get_id_val(doc.ActiveView.Id):
        try:
            uidoc.ActiveView = target_view
        except Exception:
            pass

    # 4. Zoom viewport to zone bounds
    if uidoc and hasattr(uidoc, "GetOpenUIViews") and bbox is not None:
        try:
            for uv in uidoc.GetOpenUIViews():
                if get_id_val(uv.ViewId) == get_id_val(target_view.Id):
                    uv.ZoomAndCenterRectangle(bbox.Min, bbox.Max)
                    break
        except Exception:
            pass

    v_name = target_view.Name if hasattr(target_view, "Name") else "Working3D"
    return {
        "view_name": v_name,
        "bounds": (min_x, max_x, min_y, max_y, min_z, max_z),
        "summary": "Working 3D '{}' | Z: {:+.2f}' to {:+.2f}'".format(v_name, min_z, max_z)
    }


def save_macro_zone_views(doc, scan_zones, max_views=8):
    """
    Creates or updates up to max_views dedicated 3D views named 'ODI_Zone_<name>',
    each with Section Box cropped to the zone's bounding box.
    Returns list of saved view names.
    """
    if not HAS_REVIT_API or doc is None or not scan_zones:
        return []

    vft_col = FilteredElementCollector(doc).OfClass(ViewFamilyType)
    three_d_vft = next(
        (vft for vft in vft_col if getattr(vft, "ViewFamily", None) == ViewFamily.ThreeDimensional),
        None
    )
    if not three_d_vft:
        return []

    saved_names = []
    t = Transaction(doc, "Scan-to-BIM: Save Macro Zone Views")
    t_opts = t.GetFailureHandlingOptions()
    t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
    t.SetFailureHandlingOptions(t_opts)
    t.Start()
    try:
        existing_views = {}
        for v in FilteredElementCollector(doc).OfClass(View3D):
            if not v.IsTemplate and hasattr(v, "Name"):
                existing_views[v.Name] = v

        for z in scan_zones[:max_views]:
            bounds = z.get("bounds")
            if not bounds or len(bounds) < 6:
                continue
            zname = str(z.get("name", "Zone"))
            safe_suffix = "".join(c if (c.isalnum() or c in " _-") else "_" for c in zname).strip()
            view_name = "ODI_Zone_" + safe_suffix

            target_view = existing_views.get(view_name)
            if not target_view:
                target_view = View3D.CreateIsometric(doc, three_d_vft.Id)
                try:
                    target_view.Name = view_name
                except Exception:
                    pass
                existing_views[view_name] = target_view

            bbox = BoundingBoxXYZ()
            bbox.Min = XYZ(float(bounds[0]), float(bounds[2]), float(bounds[4]))
            bbox.Max = XYZ(float(bounds[1]), float(bounds[3]), float(bounds[5]))
            target_view.SetSectionBox(bbox)
            target_view.IsSectionBoxActive = True
            saved_names.append(view_name)

        t.Commit()
    except Exception:
        t.RollBack()

    return saved_names
