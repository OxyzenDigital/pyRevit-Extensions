# -*- coding: utf-8 -*-
"""
Point Cloud Extraction & Catalog Inspector for Revit / pyRevit.
Handles cross-version ElementId extraction, point cloud tiled sampling,
voxel deduplication, and external process dispatching.
"""

import math
import os
import sys
import json
import struct
import tempfile
import subprocess
import shutil

# Cross-runtime Revit API imports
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
        Plane,
        PointCloudInstance,
        BoundingBoxXYZ,
        View3D,
        ViewPlan,
        ViewSection,
        PlanViewPlane,
        WallType,
        FloorType,
        CeilingType,
        Level,
        Transaction,
        TransactionStatus,
        ViewDuplicateOption,
        ImageExportOptions,
        ExportRange,
        FitDirectionType,
        ZoomFitType,
        ImageResolution,
        ImageFileType
    )
    from Autodesk.Revit.DB.PointClouds import PointCloudFilterFactory
    from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType, PickBoxStyle
    from Autodesk.Revit.Exceptions import OperationCanceledException
    HAS_REVIT_API = True
except ImportError:
    HAS_REVIT_API = False
    List = list
    View3D = object
    ViewPlan = object
    ViewSection = object
    PlanViewPlane = object
    PointCloudInstance = object
    BoundingBoxXYZ = object

    class XYZ(object):
        def __init__(self, x=0.0, y=0.0, z=0.0):
            self.X = float(x)
            self.Y = float(y)
            self.Z = float(z)

        def Normalize(self):
            m = math.hypot(math.hypot(self.X, self.Y), self.Z)
            if m > 1e-9:
                return XYZ(self.X / m, self.Y / m, self.Z / m)
            return XYZ(1.0, 0.0, 0.0)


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


def get_element_name(elem):
    """Safely retrieves the human-readable name of an Element or ElementType."""
    if elem is None:
        return ""
    try:
        p = elem.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        if p and p.AsString():
            return p.AsString()
    except Exception:
        pass
    try:
        p = elem.get_Parameter(BuiltInParameter.ELEM_NAME_PARAM)
        if p and p.AsString():
            return p.AsString()
    except Exception:
        pass
    try:
        if hasattr(elem, "Name") and elem.Name:
            return str(elem.Name)
    except Exception:
        pass
    try:
        eid = get_id_val(elem.Id)
        return "Element {}".format(eid)
    except Exception:
        return "Unnamed Element"


if HAS_REVIT_API:
    class PointCloudSelectionFilter(ISelectionFilter):
        """Allows selection of PointCloudInstance elements only."""
        def AllowElement(self, elem):
            if elem is None:
                return False
            return isinstance(elem, PointCloudInstance) or elem.GetType().Name == "PointCloudInstance"

        def AllowReference(self, ref, position):
            return False
else:
    PointCloudSelectionFilter = None


def get_point_cloud(uidoc, doc):
    """
    Returns pre-selected or user-picked PointCloudInstance (.rcp or .rcs).
    Returns None if user cancels or no point cloud is selected.
    """
    if not HAS_REVIT_API or uidoc is None:
        return None

    try:
        sel_ids = uidoc.Selection.GetElementIds()
        for eid in sel_ids:
            el = doc.GetElement(eid)
            if el and (isinstance(el, PointCloudInstance) or el.GetType().Name == "PointCloudInstance"):
                return el
    except Exception:
        pass

    try:
        ref = uidoc.Selection.PickObject(
            ObjectType.Element,
            PointCloudSelectionFilter(),
            "Click on an attached Point Cloud (.rcp / .rcs) in the view"
        )
        if ref:
            el = doc.GetElement(ref.ElementId)
            if el:
                return el
    except OperationCanceledException:
        return None
    except Exception:
        return None
    return None


def extract_revit_catalog(doc):
    """
    Scans the Revit document and builds an element catalog:
    - levels (id, name, elevation)
    - wall_types (id, name, width)
    - floor_types (id, name, thickness)
    - ceiling_types (id, name, thickness)
    """
    catalog = {
        "levels": [],
        "wall_types": [],
        "floor_types": [],
        "ceiling_types": []
    }
    if not HAS_REVIT_API or doc is None:
        return catalog

    # 1. Levels
    try:
        lvl_collector = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_Levels)
            .WhereElementIsNotElementType()
            .ToElements()
        )
        for lvl in lvl_collector:
            try:
                elev = float(lvl.Elevation)
                catalog["levels"].append({
                    "id": get_id_val(lvl.Id),
                    "name": get_element_name(lvl),
                    "elevation": round(elev, 4)
                })
            except Exception:
                continue
        catalog["levels"].sort(key=lambda item: item["elevation"])
    except Exception:
        pass

    # 2. Wall Types
    try:
        wt_collector = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_Walls)
            .WhereElementIsElementType()
            .ToElements()
        )
        for wt in wt_collector:
            try:
                width = 0.0
                if hasattr(wt, "Width"):
                    width = float(wt.Width)
                if width <= 0.001 and hasattr(wt, "GetCompoundStructure"):
                    cs = wt.GetCompoundStructure()
                    if cs:
                        width = float(cs.GetWidth())
                if width > 0.01:
                    catalog["wall_types"].append({
                        "id": get_id_val(wt.Id),
                        "name": get_element_name(wt),
                        "width": round(width, 4)
                    })
            except Exception:
                continue
        catalog["wall_types"].sort(key=lambda item: (item["width"], item["name"]))
    except Exception:
        pass

    # 3. Floor Types
    try:
        ft_collector = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_Floors)
            .WhereElementIsElementType()
            .ToElements()
        )
        for ft in ft_collector:
            try:
                thickness = 0.0
                if hasattr(ft, "GetCompoundStructure"):
                    cs = ft.GetCompoundStructure()
                    if cs:
                        thickness = sum(float(cs.GetLayerWidth(i)) for i in range(cs.LayerCount))
                if thickness <= 0.001:
                    thickness = 0.50
                catalog["floor_types"].append({
                    "id": get_id_val(ft.Id),
                    "name": get_element_name(ft),
                    "thickness": round(thickness, 4)
                })
            except Exception:
                continue
        catalog["floor_types"].sort(key=lambda item: (item["thickness"], item["name"]))
    except Exception:
        pass

    # 4. Ceiling Types
    try:
        clg_collector = (
            FilteredElementCollector(doc)
            .OfCategory(BuiltInCategory.OST_Ceilings)
            .WhereElementIsElementType()
            .ToElements()
        )
        for clg in clg_collector:
            try:
                thickness = 0.0
                if hasattr(clg, "GetCompoundStructure"):
                    cs = clg.GetCompoundStructure()
                    if cs:
                        thickness = sum(float(cs.GetLayerWidth(i)) for i in range(cs.LayerCount))
                if thickness <= 0.001:
                    thickness = 0.20
                catalog["ceiling_types"].append({
                    "id": get_id_val(clg.Id),
                    "name": get_element_name(clg),
                    "thickness": round(thickness, 4)
                })
            except Exception:
                continue
        catalog["ceiling_types"].sort(key=lambda item: (item["thickness"], item["name"]))
    except Exception:
        pass

    return catalog


def get_pc_world_bounds(pc):
    """
    Returns world AABB bounds: (min_x, max_x, min_y, max_y, min_z, max_z) of a PointCloudInstance.
    In Revit, pc.get_BoundingBox(None) is already in world coordinates (with bbox.Transform usually Identity).
    Do NOT apply pc.GetTotalTransform() to pc.get_BoundingBox(None) — only apply bbox.Transform
    if bbox.Transform is not None and not Identity.
    """
    if pc is None:
        return None
    try:
        bbox = pc.get_BoundingBox(None)
    except Exception:
        bbox = None
    if not bbox:
        return None

    corners = [
        XYZ(bbox.Min.X, bbox.Min.Y, bbox.Min.Z),
        XYZ(bbox.Max.X, bbox.Min.Y, bbox.Min.Z),
        XYZ(bbox.Min.X, bbox.Max.Y, bbox.Min.Z),
        XYZ(bbox.Max.X, bbox.Max.Y, bbox.Min.Z),
        XYZ(bbox.Min.X, bbox.Min.Y, bbox.Max.Z),
        XYZ(bbox.Max.X, bbox.Min.Y, bbox.Max.Z),
        XYZ(bbox.Min.X, bbox.Max.Y, bbox.Max.Z),
        XYZ(bbox.Max.X, bbox.Max.Y, bbox.Max.Z),
    ]

    tr = bbox.Transform if (hasattr(bbox, "Transform") and bbox.Transform and not getattr(bbox.Transform, "IsIdentity", True)) else None
    if tr:
        corners = [tr.OfPoint(c) for c in corners]

    return (
        min(c.X for c in corners),
        max(c.X for c in corners),
        min(c.Y for c in corners),
        max(c.Y for c in corners),
        min(c.Z for c in corners),
        max(c.Z for c in corners),
    )


# Backward compatibility alias
_get_pc_world_bounds = get_pc_world_bounds


def _box_to_inward_planes(bbox_min, bbox_max, tr=None):
    """
    Constructs 6 inward-pointing world clipping planes: [(nx, ny, nz, ox, oy, oz), ...]
    for an axis-aligned box defined by bbox_min, bbox_max and optional transform tr.
    Each plane satisfies (p - origin) . normal >= 0 for points inside the box.
    """
    local_faces = [
        (XYZ(1.0, 0.0, 0.0), XYZ(bbox_min.X, (bbox_min.Y + bbox_max.Y) / 2.0, (bbox_min.Z + bbox_max.Z) / 2.0)),
        (XYZ(-1.0, 0.0, 0.0), XYZ(bbox_max.X, (bbox_min.Y + bbox_max.Y) / 2.0, (bbox_min.Z + bbox_max.Z) / 2.0)),
        (XYZ(0.0, 1.0, 0.0), XYZ((bbox_min.X + bbox_max.X) / 2.0, bbox_min.Y, (bbox_min.Z + bbox_max.Z) / 2.0)),
        (XYZ(0.0, -1.0, 0.0), XYZ((bbox_min.X + bbox_max.X) / 2.0, bbox_max.Y, (bbox_min.Z + bbox_max.Z) / 2.0)),
        (XYZ(0.0, 0.0, 1.0), XYZ((bbox_min.X + bbox_max.X) / 2.0, (bbox_min.Y + bbox_max.Y) / 2.0, bbox_min.Z)),
        (XYZ(0.0, 0.0, -1.0), XYZ((bbox_min.X + bbox_max.X) / 2.0, (bbox_min.Y + bbox_max.Y) / 2.0, bbox_max.Z)),
    ]
    planes = []
    has_tr = tr is not None and not getattr(tr, "IsIdentity", True)
    for n_loc, o_loc in local_faces:
        if has_tr:
            ow = tr.OfPoint(o_loc)
            nw = tr.OfVector(n_loc).Normalize()
        else:
            ow = o_loc
            nw = n_loc
        planes.append((nw.X, nw.Y, nw.Z, ow.X, ow.Y, ow.Z))
    return planes


def get_active_view_clip_info(doc, view, full_pc_bounds=None):
    """
    Analyzes the active view (ViewPlan, ViewSection, or View3D) and returns clipping metadata:
    {
      "view_name": str,
      "view_type": str,
      "bounds": (min_x, max_x, min_y, max_y, min_z, max_z),
      "planes_data": list_or_None,
      "summary": str,
      "cut_z": float_or_None,
      "level_elevation": float_or_None
    }
    """
    v_bounds = full_pc_bounds or (-100.0, 100.0, -100.0, 100.0, -10.0, 50.0)
    if view is None:
        return {
            "view_name": "",
            "view_type": "Unknown",
            "bounds": v_bounds,
            "planes_data": None,
            "summary": "Full Point Cloud | Z: {:+.2f}' to {:+.2f}'".format(v_bounds[4], v_bounds[5]),
            "cut_z": None,
            "level_elevation": None
        }

    vname = str(getattr(view, "Name", "Active View"))
    vtype_obj = getattr(view, "ViewType", None)
    vtype_str = str(vtype_obj) if vtype_obj is not None else type(view).__name__

    # 1. ViewPlan (FloorPlan, CeilingPlan, EngineeringPlan, AreaPlan)
    is_plan = False
    if HAS_REVIT_API and isinstance(view, ViewPlan):
        is_plan = True
    elif "Plan" in vtype_str or hasattr(view, "GetViewRange"):
        is_plan = True

    if is_plan:
        min_z = None
        max_z = None
        plane_elevs = {}
        try:
            vr = view.GetViewRange()
            if HAS_REVIT_API and hasattr(PlanViewPlane, "TopClipPlane"):
                plane_enums = [
                    (PlanViewPlane.BottomClipPlane, "bottom"),
                    (PlanViewPlane.ViewDepthPlane, "depth"),
                    (PlanViewPlane.CutPlane, "cut"),
                    (PlanViewPlane.TopClipPlane, "top")
                ]
                for p_enum, p_key in plane_enums:
                    try:
                        lvl_id = vr.GetLevelId(p_enum)
                        if lvl_id is not None and get_id_val(lvl_id) > 0:
                            lvl = doc.GetElement(lvl_id) if doc else None
                            if lvl and (isinstance(lvl, Level) or hasattr(lvl, "Elevation")):
                                off = float(vr.GetOffset(p_enum))
                                plane_elevs[p_key] = float(lvl.Elevation) + off
                    except Exception:
                        pass

            if "bottom" in plane_elevs and "depth" in plane_elevs:
                min_z = min(plane_elevs["bottom"], plane_elevs["depth"])
            elif "bottom" in plane_elevs:
                min_z = plane_elevs["bottom"]
            elif "depth" in plane_elevs:
                min_z = plane_elevs["depth"]
            elif plane_elevs:
                min_z = min(plane_elevs.values())

            if "top" in plane_elevs:
                max_z = plane_elevs["top"]
            elif plane_elevs:
                max_z = max(plane_elevs.values())
        except Exception:
            pass

        # Fallback for Z
        gen_lvl = getattr(view, "GenLevel", None)
        level_elevation = None
        if gen_lvl and (isinstance(gen_lvl, Level) or hasattr(gen_lvl, "Elevation")):
            try:
                level_elevation = float(gen_lvl.Elevation)
            except Exception:
                level_elevation = None

        if min_z is None or max_z is None:
            if level_elevation is not None:
                min_z = level_elevation
                max_z = min_z + 10.0
            else:
                min_z = v_bounds[4]
                max_z = v_bounds[5]

        # CropBox in XY
        min_x, max_x = v_bounds[0], v_bounds[1]
        min_y, max_y = v_bounds[2], v_bounds[3]
        if getattr(view, "CropBoxActive", False):
            try:
                cb = view.CropBox
                tr = cb.Transform if (hasattr(cb, "Transform") and cb.Transform and not getattr(cb.Transform, "IsIdentity", True)) else None
                corners = [
                    XYZ(cb.Min.X, cb.Min.Y, cb.Min.Z),
                    XYZ(cb.Max.X, cb.Min.Y, cb.Min.Z),
                    XYZ(cb.Min.X, cb.Max.Y, cb.Min.Z),
                    XYZ(cb.Max.X, cb.Max.Y, cb.Min.Z),
                ]
                if tr:
                    corners = [tr.OfPoint(c) for c in corners]
                min_x = min(c.X for c in corners)
                max_x = max(c.X for c in corners)
                min_y = min(c.Y for c in corners)
                max_y = max(c.Y for c in corners)
            except Exception:
                pass

        summary = "FloorPlan '{}' | Z: {:+.2f}' to {:+.2f}'".format(vname, min_z, max_z)
        return {
            "view_name": vname,
            "view_type": "ViewPlan",
            "bounds": (min_x, max_x, min_y, max_y, min_z, max_z),
            "planes_data": None,
            "summary": summary,
            "cut_z": plane_elevs.get("cut"),
            "level_elevation": level_elevation
        }

    # 2. ViewSection (Section, Elevation, Detail)
    is_section = False
    if HAS_REVIT_API and isinstance(view, ViewSection):
        is_section = True
    elif any(k in vtype_str for k in ("Section", "Elevation", "Detail")):
        is_section = True

    if is_section:
        try:
            cb = view.CropBox
            tr = cb.Transform
            corners = [
                tr.OfPoint(XYZ(cb.Min.X, cb.Min.Y, cb.Min.Z)),
                tr.OfPoint(XYZ(cb.Max.X, cb.Min.Y, cb.Min.Z)),
                tr.OfPoint(XYZ(cb.Min.X, cb.Max.Y, cb.Min.Z)),
                tr.OfPoint(XYZ(cb.Max.X, cb.Max.Y, cb.Min.Z)),
                tr.OfPoint(XYZ(cb.Min.X, cb.Min.Y, cb.Max.Z)),
                tr.OfPoint(XYZ(cb.Max.X, cb.Min.Y, cb.Max.Z)),
                tr.OfPoint(XYZ(cb.Min.X, cb.Max.Y, cb.Max.Z)),
                tr.OfPoint(XYZ(cb.Max.X, cb.Max.Y, cb.Max.Z)),
            ]
            bounds = (
                min(c.X for c in corners),
                max(c.X for c in corners),
                min(c.Y for c in corners),
                max(c.Y for c in corners),
                min(c.Z for c in corners),
                max(c.Z for c in corners),
            )
            planes_data = _box_to_inward_planes(cb.Min, cb.Max, tr)
            summary = "Section/Elevation '{}' | Z: {:+.2f}' to {:+.2f}'".format(vname, bounds[4], bounds[5])
            return {
                "view_name": vname,
                "view_type": "ViewSection",
                "bounds": bounds,
                "planes_data": planes_data,
                "summary": summary,
                "cut_z": None,
                "level_elevation": None
            }
        except Exception:
            pass

    # 3. View3D
    is_3d = False
    if HAS_REVIT_API and isinstance(view, View3D):
        is_3d = True
    elif "ThreeD" in vtype_str or hasattr(view, "IsSectionBoxActive"):
        is_3d = True

    if is_3d:
        if getattr(view, "IsSectionBoxActive", False):
            try:
                sbox = view.GetSectionBox()
                tr = sbox.Transform
                corners = [
                    tr.OfPoint(XYZ(sbox.Min.X, sbox.Min.Y, sbox.Min.Z)),
                    tr.OfPoint(XYZ(sbox.Max.X, sbox.Min.Y, sbox.Min.Z)),
                    tr.OfPoint(XYZ(sbox.Min.X, sbox.Max.Y, sbox.Min.Z)),
                    tr.OfPoint(XYZ(sbox.Max.X, sbox.Max.Y, sbox.Min.Z)),
                    tr.OfPoint(XYZ(sbox.Min.X, sbox.Min.Y, sbox.Max.Z)),
                    tr.OfPoint(XYZ(sbox.Max.X, sbox.Min.Y, sbox.Max.Z)),
                    tr.OfPoint(XYZ(sbox.Min.X, sbox.Max.Y, sbox.Max.Z)),
                    tr.OfPoint(XYZ(sbox.Max.X, sbox.Max.Y, sbox.Max.Z)),
                ]
                bounds = (
                    min(c.X for c in corners),
                    max(c.X for c in corners),
                    min(c.Y for c in corners),
                    max(c.Y for c in corners),
                    min(c.Z for c in corners),
                    max(c.Z for c in corners),
                )
                planes_data = _box_to_inward_planes(sbox.Min, sbox.Max, tr)
                summary = "3D View '{}' | Section Box Z: {:+.2f}' to {:+.2f}'".format(vname, bounds[4], bounds[5])
                return {
                    "view_name": vname,
                    "view_type": "View3D",
                    "bounds": bounds,
                    "planes_data": planes_data,
                    "summary": summary,
                    "cut_z": None,
                    "level_elevation": None
                }
            except Exception:
                pass
        # 3D without section box
        summary = "3D View '{}' | Full Point Cloud".format(vname)
        return {
            "view_name": vname,
            "view_type": "View3D",
            "bounds": v_bounds,
            "planes_data": None,
            "summary": summary,
            "cut_z": None,
            "level_elevation": None
        }

    # Fallback view
    summary = "View '{}' | Z: {:+.2f}' to {:+.2f}'".format(vname, v_bounds[4], v_bounds[5])
    return {
        "view_name": vname,
        "view_type": vtype_str,
        "bounds": v_bounds,
        "planes_data": None,
        "summary": summary,
        "cut_z": None,
        "level_elevation": None
    }


def resolve_crop_clip(uidoc, doc, pc, crop_mode_idx, pick_box=None, active_view=None):
    """
    Resolves clipping bounds and oriented planes based on crop_mode_idx:
      0 = Active View (Floor Plan View Range, Section/Elevation CropBox, or 3D Section Box)
      1 = Interactive Selection PickBox (with Z-band inherited from Active View)
      2 = Full Point Cloud Bounding Box
    Returns dict:
      {"view_name": str, "view_type": str, "bounds": tuple, "planes_data": list_or_None, "summary": str}
      or None if user cancels.
    """
    if not HAS_REVIT_API or pc is None:
        return None

    full_pc_bounds = get_pc_world_bounds(pc)
    if full_pc_bounds is None:
        return None

    target_view = active_view or (doc.ActiveView if doc else None)

    if crop_mode_idx == 0:
        return get_active_view_clip_info(doc, target_view, full_pc_bounds)

    elif crop_mode_idx == 1:
        # Inherit bounds and planes from active view clip info
        view_clip = get_active_view_clip_info(doc, target_view, full_pc_bounds)
        vx0, vx1, vy0, vy1, vz0, vz1 = view_clip["bounds"]

        if pick_box is not None:
            pbox = pick_box
        else:
            if uidoc is None:
                return {
                    "view_name": view_clip.get("view_name", ""),
                    "view_type": "PickBox",
                    "bounds": full_pc_bounds,
                    "planes_data": view_clip.get("planes_data"),
                    "summary": "Full Point Cloud | Z: {:+.2f}' to {:+.2f}'".format(vz0, vz1),
                    "cut_z": view_clip.get("cut_z"),
                    "level_elevation": view_clip.get("level_elevation")
                }
            try:
                pbox = uidoc.Selection.PickBox(
                    PickBoxStyle.Enclosing,
                    "Drag a bounding box around the area to scan..."
                )
            except OperationCanceledException:
                return None
            except Exception:
                return None

        if not pbox:
            return None

        dx = abs(pbox.Max.X - pbox.Min.X)
        dy = abs(pbox.Max.Y - pbox.Min.Y)
        dz = abs(pbox.Max.Z - pbox.Min.Z)

        # Require at least two axes with dimension >= 0.4 ft
        # (e.g. Plan view: dx >= 0.4 and dy >= 0.4; Section/Elevation: (dx >= 0.4 or dy >= 0.4) and dz >= 0.4)
        active_axes = sum(1 for d in (dx, dy, dz) if d >= 0.4)
        if active_axes < 2:
            return None

        bx0, bx1 = (min(pbox.Min.X, pbox.Max.X), max(pbox.Min.X, pbox.Max.X)) if dx >= 0.4 else (vx0, vx1)
        by0, by1 = (min(pbox.Min.Y, pbox.Max.Y), max(pbox.Min.Y, pbox.Max.Y)) if dy >= 0.4 else (vy0, vy1)
        bz0, bz1 = (min(pbox.Min.Z, pbox.Max.Z), max(pbox.Min.Z, pbox.Max.Z)) if dz >= 0.4 else (vz0, vz1)

        bounds = (bx0, bx1, by0, by1, bz0, bz1)
        summary = "PickBox | XY: [{:.1f}, {:.1f}]x[{:.1f}, {:.1f}] | Z: {:+.2f}' to {:+.2f}'".format(
            bx0, bx1, by0, by1, bz0, bz1
        )
        return {
            "view_name": view_clip.get("view_name", ""),
            "view_type": "PickBox",
            "bounds": bounds,
            "planes_data": view_clip.get("planes_data"),
            "summary": summary,
            "cut_z": view_clip.get("cut_z"),
            "level_elevation": view_clip.get("level_elevation")
        }

    else:
        # Full Point Cloud
        summary = "Full Point Cloud | Z: {:+.2f}' to {:+.2f}'".format(full_pc_bounds[4], full_pc_bounds[5])
        return {
            "view_name": "",
            "view_type": "FullPointCloud",
            "bounds": full_pc_bounds,
            "planes_data": None,
            "summary": summary,
            "cut_z": None,
            "level_elevation": None
        }


def resolve_crop_bounds(uidoc, doc, pc, crop_mode_idx, pick_box=None, active_view=None):
    """
    Resolves world AABB crop bounds: (min_x, max_x, min_y, max_y, min_z, max_z).
    Calls resolve_crop_clip and returns its bounds 6-tuple or None.
    """
    clip = resolve_crop_clip(uidoc, doc, pc, crop_mode_idx, pick_box=pick_box, active_view=active_view)
    if clip and "bounds" in clip:
        return clip["bounds"]
    return None


def sample_point_cloud_to_dict(
    pc,
    bounds,
    voxel_res=0.20,
    max_pts_per_tile=50000,
    progress_callback=None,
    clip_planes_data=None,
    max_points=120000
):
    """
    Performs tiled sampling on PointCloudInstance over world AABB bounds.
    De-duplicates points into 3D voxel bins of size voxel_res, averaging coordinates and RGB.
    When clip_planes_data is provided (list of (nx, ny, nz, ox, oy, oz)), rejects any point
    violating any inward plane ((p - o) . n < -0.05).
    Returns:
    {
      "points": [[x, y, z, r, g, b], ...],
      "bounds": list(bounds),
      "raw_count": int,
      "voxel_count": int,
      "voxel_resolution": float
    }
    """
    if not HAS_REVIT_API or pc is None or bounds is None:
        return {"points": [], "bounds": list(bounds or ()), "raw_count": 0, "voxel_count": 0, "voxel_resolution": voxel_res}

    max_points_cap = int(max_points) if (max_points is not None and int(max_points) > 0) else 120000
    min_x, max_x, min_y, max_y, min_z, max_z = bounds
    transform = pc.GetTotalTransform() if hasattr(pc, "GetTotalTransform") else None
    tile_size = max(80.0, min(250.0, voxel_res * 400.0))

    # Build tiles in world coordinates
    x_steps = []
    cx = min_x
    while cx < max_x:
        nx = min(cx + tile_size, max_x)
        x_steps.append((cx, nx))
        cx = nx

    y_steps = []
    cy = min_y
    while cy < max_y:
        ny = min(cy + tile_size, max_y)
        y_steps.append((cy, ny))
        cy = ny

    tiles = [(tx0, tx1, ty0, ty1) for tx0, tx1 in x_steps for ty0, ty1 in y_steps]
    avg_sample_dist = max(0.10, voxel_res * 0.85)
    overlap = max(0.5, voxel_res * 1.5)
    inv_voxel = 1.0 / max(1e-6, float(voxel_res or 0.20))

    # Pre-extract affine matrix floats
    is_identity = True
    if transform is not None:
        is_identity = getattr(transform, "IsIdentity", True)
        if not is_identity:
            bx = transform.BasisX
            by = transform.BasisY
            bz = transform.BasisZ
            bo = transform.Origin
            r00, r01, r02, ox = bx.X, by.X, bz.X, bo.X
            r10, r11, r12, oy = bx.Y, by.Y, bz.Y, bo.Y
            r20, r21, r22, oz = bx.Z, by.Z, bz.Z, bo.Z

    voxel_map = {}  # (ix, iy, iz) -> [sum_x, sum_y, sum_z, r, g, b, count]
    total_raw = 0

    total_tiles = len(tiles)
    for idx, (tx0, tx1, ty0, ty1) in enumerate(tiles):
        if len(voxel_map) >= max_points_cap:
            break

        if progress_callback:
            progress_callback(idx + 1, total_tiles)

        tile_planes = List[Plane]()
        tile_planes.Add(Plane.CreateByNormalAndOrigin(XYZ.BasisX, XYZ(tx0 - overlap, 0, 0)))
        tile_planes.Add(Plane.CreateByNormalAndOrigin(-XYZ.BasisX, XYZ(tx1 + overlap, 0, 0)))
        tile_planes.Add(Plane.CreateByNormalAndOrigin(XYZ.BasisY, XYZ(0, ty0 - overlap, 0)))
        tile_planes.Add(Plane.CreateByNormalAndOrigin(-XYZ.BasisY, XYZ(0, ty1 + overlap, 0)))
        tile_planes.Add(Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ(0, 0, min_z)))
        tile_planes.Add(Plane.CreateByNormalAndOrigin(-XYZ.BasisZ, XYZ(0, 0, max_z)))

        tile_filter = PointCloudFilterFactory.CreateMultiPlaneFilter(tile_planes)
        try:
            tile_pts = pc.GetPoints(tile_filter, avg_sample_dist, max_pts_per_tile)
        except Exception:
            continue

        if not tile_pts or tile_pts.Count == 0:
            continue

        total_raw += tile_pts.Count

        for pt in tile_pts:
            if len(voxel_map) >= max_points_cap:
                break

            px, py, pz = pt.X, pt.Y, pt.Z
            if is_identity:
                wx, wy, wz = px, py, pz
            else:
                wx = ox + r00 * px + r01 * py + r02 * pz
                wy = oy + r10 * px + r11 * py + r12 * pz
                wz = oz + r20 * px + r21 * py + r22 * pz

            if not (min_x <= wx <= max_x and min_y <= wy <= max_y and min_z <= wz <= max_z):
                continue

            if clip_planes_data:
                violates = False
                for c_nx, c_ny, c_nz, c_ox, c_oy, c_oz in clip_planes_data:
                    if (wx - c_ox) * c_nx + (wy - c_oy) * c_ny + (wz - c_oz) * c_nz < -0.05:
                        violates = True
                        break
                if violates:
                    continue

            ix = int((wx - min_x) * inv_voxel)
            iy = int((wy - min_y) * inv_voxel)
            iz = int((wz - min_z) * inv_voxel)
            key = (ix, iy, iz)

            if key in voxel_map:
                entry = voxel_map[key]
                if entry[6] >= 3:
                    continue
                entry[0] += wx
                entry[1] += wy
                entry[2] += wz
                entry[6] += 1
            else:
                try:
                    c = getattr(pt, "Color", 0) or 0
                    r = c & 0xFF
                    g = (c >> 8) & 0xFF
                    b = (c >> 16) & 0xFF
                except Exception:
                    r, g, b = 128, 128, 128
                voxel_map[key] = [wx, wy, wz, r, g, b, 1]

    # Average each voxel
    points_out = []
    for entry in voxel_map.values():
        cnt = float(entry[6])
        points_out.append([
            round(entry[0] / cnt, 4),
            round(entry[1] / cnt, 4),
            round(entry[2] / cnt, 4),
            int(entry[3]),
            int(entry[4]),
            int(entry[5])
        ])

    return {
        "points": points_out,
        "bounds": list(bounds),
        "raw_count": total_raw,
        "voxel_count": len(points_out),
        "voxel_resolution": float(voxel_res)
    }


def find_external_python(repo_root=None):
    """
    Searches for an external Python interpreter capable of running the worker engine.
    Checks:
    1. .venv/Scripts/python.exe in repo root or parent directories
    2. scan2bim venv
    3. python on PATH
    Returns absolute path or None.
    """
    search_dirs = []
    if repo_root and os.path.isdir(repo_root):
        search_dirs.append(os.path.abspath(repo_root))

    curr = os.path.abspath(os.path.dirname(__file__))
    for _ in range(5):
        search_dirs.append(curr)
        curr = os.path.dirname(curr)

    for base in search_dirs:
        candidate = os.path.join(base, ".venv", "Scripts", "python.exe")
        if os.path.isfile(candidate):
            return candidate
        candidate_posix = os.path.join(base, ".venv", "bin", "python")
        if os.path.isfile(candidate_posix):
            return candidate_posix

    # Check PATH
    if hasattr(shutil, "which"):
        p = shutil.which("python") or shutil.which("python3")
        if p:
            return p
    else:
        path_env = os.environ.get("PATH", "")
        for folder in path_env.split(os.pathsep):
            for binary in ("python.exe", "python", "python3.exe", "python3"):
                cand = os.path.join(folder, binary)
                if os.path.isfile(cand):
                    return cand
    return None


def run_external_or_inprocess_worker(scan_payload, revit_catalog, params, venv_python=None):
    """
    Dispatches detection payload to external worker_engine process via JSON IPC.
    Falls back to calling worker_engine.detect_bim_elements in-process if
    external invocation fails or no interpreter is available.
    """
    from . import worker_engine

    full_payload = {
        "points": scan_payload.get("points", []),
        "bounds": scan_payload.get("bounds", []),
        "revit_catalog": revit_catalog or {},
        "params": params or {}
    }
    for extra_key in (
        "mode", "gpu_milestones", "datum", "mask_rects",
        "reference_cut_ft", "tile_px", "overlap_px", "min_length_ft", "gap_tol_ft"
    ):
        if extra_key in scan_payload:
            full_payload[extra_key] = scan_payload[extra_key]

    # Attempt external execution
    worker_script = os.path.abspath(worker_engine.__file__)
    if venv_python and os.path.isfile(venv_python) and os.path.isfile(worker_script):
        in_file = None
        out_file = None
        try:
            in_fd, in_file = tempfile.mkstemp(suffix="_scan2bim_in.json")
            os.close(in_fd)
            out_fd, out_file = tempfile.mkstemp(suffix="_scan2bim_out.json")
            os.close(out_fd)

            with open(in_file, "w") as f:
                json.dump(full_payload, f, separators=(",", ":"))

            cmd = [venv_python, worker_script, "--input", in_file, "--output", out_file]
            if os.name == "nt":
                proc = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    creationflags=0x08000000
                )
            else:
                proc = subprocess.Popen(
                    cmd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE
                )
            proc.communicate()
            if proc.returncode == 0 and os.path.isfile(out_file):
                with open(out_file, "r") as f:
                    data = json.load(f)
                return data
        except Exception:
            pass
        finally:
            for tf in (in_file, out_file):
                if tf and os.path.isfile(tf):
                    try:
                        os.remove(tf)
                    except Exception:
                        pass

    # Fallback to in-process execution
    return worker_engine.detect_bim_elements(full_payload)


def _read_png_dimensions_fast(png_path):
    """Reads (width, height) from a PNG IHDR chunk using stdlib struct."""
    try:
        with open(png_path, "rb") as f:
            header = f.read(24)
        if len(header) >= 24 and header[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", header[16:24])
            return int(w), int(h)
    except Exception:
        pass
    return 0, 0


def _locate_exported_png(output_dir, prefix, base_path):
    """Locates the PNG file exported by Revit Document.ExportImage."""
    direct = base_path + ".png"
    if os.path.isfile(direct):
        return direct
    try:
        candidates = []
        for fn in os.listdir(output_dir):
            if fn.startswith(prefix) and fn.lower().endswith(".png"):
                full_p = os.path.join(output_dir, fn)
                if os.path.isfile(full_p):
                    candidates.append(full_p)
        if candidates:
            candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
            return candidates[0]
    except Exception:
        pass
    return None


def _select_source_view_plan(doc, active_view, z_floor):
    """Selects a non-template ViewPlan to duplicate, preferring active_view or closest GenLevel."""
    if active_view is not None and isinstance(active_view, ViewPlan):
        if not getattr(active_view, "IsTemplate", False):
            can_dup = True
            try:
                if hasattr(active_view, "CanViewBeDuplicated"):
                    can_dup = active_view.CanViewBeDuplicated(ViewDuplicateOption.Duplicate)
            except Exception:
                can_dup = True
            if can_dup:
                return active_view

    best_plan = None
    best_dist = 1e30
    fallback_plan = None
    try:
        collector = FilteredElementCollector(doc).OfClass(ViewPlan)
        for vp in collector:
            if getattr(vp, "IsTemplate", False):
                continue
            try:
                if hasattr(vp, "CanViewBeDuplicated") and not vp.CanViewBeDuplicated(ViewDuplicateOption.Duplicate):
                    continue
            except Exception:
                continue
            gen_lvl = getattr(vp, "GenLevel", None)
            if gen_lvl is None or not hasattr(gen_lvl, "Elevation"):
                if fallback_plan is None:
                    fallback_plan = vp
                continue
            dist = abs(float(gen_lvl.Elevation) - float(z_floor))
            if dist < best_dist:
                best_dist = dist
                best_plan = vp
    except Exception:
        pass

    return best_plan if best_plan is not None else fallback_plan


def export_revit_plan_milestone_pngs(doc, active_view, datum, bounds, output_dir,
                                     step_ft=2.0, pixel_size=2048,
                                     milestone_elevs_ft=None):
    """
    Exports Revit GPU-rendered orthographic ViewPlan milestone PNGs at user-defined
    milestone_elevs_ft (or step_ft intervals, default 2.0 ft) with only PointClouds
    visible and a 2-inch (+/- 0.0833 ft) ViewRange cut.

    Safely returns [] offline or when no ViewPlan exists. Always deletes the temporary
    duplicated ViewPlan inside a try/finally transaction block.
    """
    if doc is None or not HAS_REVIT_API:
        return []

    if not bounds or len(bounds) < 4:
        return []

    datum = datum or {}
    min_x = float(bounds[0])
    max_x = float(bounds[1])
    min_y = float(bounds[2])
    max_y = float(bounds[3])

    z_floor = float(datum.get("z_floor", bounds[4] if len(bounds) >= 6 else 0.0))
    if len(bounds) >= 6 and float(bounds[5]) > z_floor:
        z_max = float(bounds[5])
        if "z_deck" in datum:
            z_max = max(z_max, float(datum["z_deck"]))
    else:
        z_max = float(datum.get("z_deck", datum.get("z_ceiling", z_floor + 12.0)))

    step_val = float(step_ft) if step_ft and float(step_ft) > 0.0 else 2.0
    max_rel_z = z_max - z_floor

    target_elevs = []
    if milestone_elevs_ft:
        for mv in milestone_elevs_ft:
            try:
                fv = float(mv)
                if fv >= 0.0:
                    target_elevs.append(fv)
            except (ValueError, TypeError):
                continue
        if target_elevs:
            target_elevs = sorted(set(target_elevs))

    if not target_elevs:
        if max_rel_z < step_val:
            return []
        elev = step_val
        while elev <= max_rel_z + 1e-6:
            target_elevs.append(elev)
            elev += step_val

    src_plan = _select_source_view_plan(doc, active_view, z_floor)
    if src_plan is None:
        return []

    if output_dir:
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
    else:
        output_dir = tempfile.mkdtemp(prefix="scan2bim_revit_gpu_")

    crop_min_x = min_x - 1.0
    crop_max_x = max_x + 1.0
    crop_min_y = min_y - 1.0
    crop_max_y = max_y + 1.0
    span_x = max(0.1, crop_max_x - crop_min_x)

    results = []
    temp_view = None
    tx = Transaction(doc, "Scan-to-BIM: Export Revit Plan Milestones")
    tx_started = False

    try:
        tx.Start()
        tx_started = True

        dup_id = src_plan.Duplicate(ViewDuplicateOption.Duplicate)
        temp_view = doc.GetElement(dup_id)
        if temp_view is None:
            return []

        # Detach ViewTemplate if assigned so CropBox, Categories, and ViewRange can be modified
        try:
            if hasattr(temp_view, "ViewTemplateId") and temp_view.ViewTemplateId != ElementId.InvalidElementId:
                temp_view.ViewTemplateId = ElementId.InvalidElementId
        except Exception:
            pass

        # Set CropBox XY bounds
        temp_view.CropBoxActive = True
        temp_view.CropBoxVisible = False
        cb = temp_view.CropBox
        z_cb_min = cb.Min.Z if cb is not None else (z_floor - 10.0)
        z_cb_max = cb.Max.Z if cb is not None else (z_max + 10.0)
        new_cb = BoundingBoxXYZ()
        new_cb.Min = XYZ(crop_min_x, crop_min_y, z_cb_min)
        new_cb.Max = XYZ(crop_max_x, crop_max_y, z_cb_max)
        temp_view.CropBox = new_cb

        # Hide all categories except BuiltInCategory.OST_PointClouds
        pc_cat_val = get_id_val(ElementId(BuiltInCategory.OST_PointClouds))
        try:
            cats = doc.Settings.Categories
        except Exception:
            cats = []
        for cat in cats:
            try:
                if get_id_val(cat.Id) == pc_cat_val:
                    if hasattr(temp_view, "GetCategoryHidden") and temp_view.GetCategoryHidden(cat.Id):
                        temp_view.SetCategoryHidden(cat.Id, False)
                else:
                    if (not hasattr(temp_view, "CanCategoryBeHidden")) or temp_view.CanCategoryBeHidden(cat.Id):
                        temp_view.SetCategoryHidden(cat.Id, True)
            except Exception:
                pass

        gen_lvl = getattr(temp_view, "GenLevel", None)
        level_id = gen_lvl.Id if gen_lvl is not None else ElementId.InvalidElementId
        lvl_elev = float(gen_lvl.Elevation) if (gen_lvl is not None and hasattr(gen_lvl, "Elevation")) else z_floor

        for elev in target_elevs:
            target_z = z_floor + elev
            top_off = (target_z + 0.0833) - lvl_elev
            cut_off = target_z - lvl_elev
            bot_off = (target_z - 0.0833) - lvl_elev
            dep_off = (target_z - 0.0833) - lvl_elev

            vr = temp_view.GetViewRange()
            vr.SetLevelId(PlanViewPlane.TopClipPlane, level_id)
            vr.SetOffset(PlanViewPlane.TopClipPlane, top_off)
            vr.SetLevelId(PlanViewPlane.CutPlane, level_id)
            vr.SetOffset(PlanViewPlane.CutPlane, cut_off)
            vr.SetLevelId(PlanViewPlane.BottomClipPlane, level_id)
            vr.SetOffset(PlanViewPlane.BottomClipPlane, bot_off)
            vr.SetLevelId(PlanViewPlane.ViewDepthPlane, level_id)
            vr.SetOffset(PlanViewPlane.ViewDepthPlane, dep_off)
            temp_view.SetViewRange(vr)

            doc.Regenerate()

            prefix = "revit_plan_z_{0:04d}".format(int(round(elev * 10.0)))
            base_path = os.path.join(output_dir, prefix)

            opts = ImageExportOptions()
            view_ids = List[ElementId]()
            view_ids.Add(temp_view.Id)
            if hasattr(ExportRange, "SetOfViews"):
                opts.ExportRange = ExportRange.SetOfViews
                opts.SetViewsAndSheets(view_ids)
            else:
                opts.ExportRange = ExportRange.CurrentView
            opts.FitDirection = FitDirectionType.Horizontal
            opts.ZoomType = ZoomFitType.FitToPage
            opts.PixelSize = int(pixel_size)
            opts.ImageResolution = ImageResolution.DPI_300
            opts.HLRandWFViewsFileType = ImageFileType.PNG
            if hasattr(opts, "ShadowViewsFileType"):
                opts.ShadowViewsFileType = ImageFileType.PNG
            opts.FilePath = base_path

            doc.ExportImage(opts)

            png_path = _locate_exported_png(output_dir, prefix, base_path)
            if png_path and os.path.isfile(png_path):
                img_w, img_h = _read_png_dimensions_fast(png_path)
                if img_w > 0 and img_h > 0:
                    grid_meta = {
                        "origin_x": round(crop_min_x, 4),
                        "origin_y": round(crop_min_y, 4),
                        "width": int(img_w),
                        "height": int(img_h),
                        "px_per_ft": float(img_w) / span_x
                    }
                    results.append({
                        "elev_above_floor_ft": round(elev, 4),
                        "png_path": png_path,
                        "grid_meta": grid_meta,
                        "y_top_down": True,
                        "source": "revit_gpu"
                    })

        return results
    finally:
        if temp_view is not None:
            try:
                doc.Delete(temp_view.Id)
            except Exception:
                pass
        if tx_started:
            try:
                if hasattr(tx, "GetStatus") and tx.GetStatus() == TransactionStatus.Started:
                    tx.RollBack()
                elif hasattr(tx, "HasStarted") and tx.HasStarted():
                    tx.RollBack()
            except Exception:
                pass
