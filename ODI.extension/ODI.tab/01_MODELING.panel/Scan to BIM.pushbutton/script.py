# -*- coding: utf-8 -*-
"""
Scan-to-BIM Workbench Controller v2 (Modeless WPF).
Converts linked Point Clouds (.rcp/.rcs) into native Revit Walls, Floors, Ceilings, and Levels.
Adheres strictly to .agents/AGENTS.md directives and WPF MVVM architecture.
"""

__title__ = "Scan to BIM"
__doc__ = "Extracts planar surfaces and bounding geometry from linked Point Clouds and bakes native Revit elements."
__author__ = "Oxyzen Digital"
__context__ = "doc-project"
__persistentengine__ = True

import math
import os
import sys
import tempfile
import traceback
try:
    import clr
    clr.AddReference("System")
    clr.AddReference("System.IO")
    clr.AddReference("System.Collections")
    clr.AddReference("PresentationCore")
    clr.AddReference("PresentationFramework")
    clr.AddReference("WindowsBase")

    from System import Double, Uri, UriKind
    from System.IO import MemoryStream
    from System.Collections.Generic import List
    from System.Windows.Media import SolidColorBrush, Color as WpfColor, DoubleCollection, Stretch, ScaleTransform
    from System.Windows.Media.Imaging import BitmapImage, BitmapCacheOption
    from System.Windows import (
        SystemColors, Thickness, Point as WpfPoint, CornerRadius,
        FontWeights, Visibility, GridLength, GridUnitType, WindowState,
        HorizontalAlignment, VerticalAlignment, SystemParameters
    )
    from System.Windows.Interop import WindowInteropHelper
    from System.Windows.Shapes import Line as WpfLine, Rectangle as WpfRect, Ellipse as WpfEllipse
    from System.Windows.Controls import Canvas, Border, TextBlock, Image as WpfImage
    from System.Windows.Input import Cursors, MouseButton, Keyboard, ModifierKeys
except ImportError:
    class Double(object):
        PositiveInfinity = float("inf")
    class UriKind(object):
        Absolute = 1
        Relative = 2
    class Uri(object):
        def __init__(self, uri_str, kind=None):
            self.OriginalString = uri_str
    class SystemParameters(object):
        MaximizedPrimaryScreenHeight = 1080.0
        MaximizedPrimaryScreenWidth = 1920.0
    class MemoryStream(object):
        def __init__(self, *args, **kwargs): pass
    class List(list):
        def Add(self, item): self.append(item)
    class SolidColorBrush(object):
        def __init__(self, *args, **kwargs): pass
    class WpfColor(object): pass
    class DoubleCollection(list):
        def Add(self, item): self.append(item)
    class Stretch(object):
        None_ = 0
        Fill = 1
        Uniform = 2
    class ScaleTransform(object):
        def __init__(self, sx=1.0, sy=1.0):
            self.ScaleX = sx
            self.ScaleY = sy
    class BitmapImage(object):
        def __init__(self):
            self.CacheOption = None
            self.UriSource = None
        def BeginInit(self): pass
        def EndInit(self): pass
        def Freeze(self): pass
    class BitmapCacheOption(object): OnLoad = None
    class WpfImage(object):
        def __init__(self):
            self.Source = None
            self.Width = 0.0
            self.Height = 0.0
            self.Stretch = None
            self.Opacity = 1.0
            self.RenderTransform = None
            self.RenderTransformOrigin = None
    class SystemColors(object): pass
    class WindowInteropHelper(object):
        def __init__(self, win): self.Owner = None
    class Thickness(object):
        def __init__(self, *args): pass
    class WpfPoint(object):
        def __init__(self, x=0, y=0): self.X, self.Y = x, y
    class CornerRadius(object):
        def __init__(self, *args): pass
    class FontWeights(object):
        Bold = "Bold"
        Normal = "Normal"
        SemiBold = "SemiBold"
    class Visibility(object):
        Visible = 0
        Hidden = 1
        Collapsed = 2
    class GridLength(object):
        def __init__(self, val, unit_type=None): self.Value = val
    class GridUnitType(object):
        Auto = 0
        Pixel = 1
        Star = 2
    class WindowState(object):
        Normal = 0
        Minimized = 1
        Maximized = 2
    class HorizontalAlignment(object):
        Left = 0
        Center = 1
        Right = 2
        Stretch = 3
    class VerticalAlignment(object):
        Top = 0
        Center = 1
        Bottom = 2
        Stretch = 3
    class WpfLine(object):
        def __init__(self, *args, **kwargs):
            self.X1 = self.Y1 = self.X2 = self.Y2 = 0.0
            self.Stroke = None
            self.StrokeThickness = 1.0
    class WpfRect(object):
        def __init__(self, *args, **kwargs):
            self.Width = self.Height = 0.0
            self.Fill = self.Stroke = None
            self.StrokeThickness = 1.0
            self.StrokeDashArray = None
    class WpfEllipse(object):
        def __init__(self, *args, **kwargs):
            self.Width = self.Height = 0.0
            self.Fill = None
    class Canvas(object):
        @staticmethod
        def SetLeft(elem, val): setattr(elem, "_left", val)
        @staticmethod
        def SetTop(elem, val): setattr(elem, "_top", val)
    class _MockEvent(object):
        def __init__(self):
            self._handlers = []
        def __iadd__(self, handler):
            self._handlers.append(handler)
            return self
        def __isub__(self, handler):
            if handler in self._handlers:
                self._handlers.remove(handler)
            return self

    class Border(object):
        def __init__(self, *args, **kwargs):
            self.Background = self.BorderBrush = None
            self.BorderThickness = None
            self.CornerRadius = None
            self.Padding = None
            self.Cursor = None
            self.Tag = None
            self.Child = None
            self.MouseLeftButtonDown = _MockEvent()
    class TextBlock(object):
        def __init__(self, *args, **kwargs):
            self.Text = ""
            self.FontSize = 10.0
            self.FontWeight = None
            self.Foreground = None
    class Cursors(object):
        Hand = "Hand"
        Cross = "Cross"
    class MouseButton(object):
        Left = 0
        Right = 1
    class ModifierKeys(object):
        None_ = 0
        Alt = 1
        Control = 2
        Shift = 4
        Windows = 8
    class Keyboard(object):
        Modifiers = 0

# --- REVIT API ---
try:
    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        BuiltInCategory,
        BuiltInParameter,
        ElementId,
        XYZ,
        Plane,
        CurveLoop,
        Line,
        Level,
        Wall,
        WallType,
        WallKind,
        Floor,
        FloorType,
        Ceiling,
        CeilingType,
        DirectShape,
        DirectShapeType,
        Transaction,
        TransactionStatus,
        IFailuresPreprocessor,
        FailureProcessingResult,
        FailureSeverity,
        PointCloudInstance,
        BoundingBoxXYZ,
        OverrideGraphicSettings,
        Color as RevitColor,
        PlanViewPlane,
        GeometryCreationUtilities,
        GeometryObject
    )
    from Autodesk.Revit.DB.PointClouds import PointCloudFilterFactory, PointCloudFilter
    from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType, PickBoxStyle
    from Autodesk.Revit.Exceptions import OperationCanceledException
    HAS_REVIT_DB = True
except ImportError:
    HAS_REVIT_DB = False
    IFailuresPreprocessor = object
    ISelectionFilter = object
    OperationCanceledException = Exception
    class BuiltInCategory(object):
        OST_PointClouds = -2000260
        OST_GenericModel = -2000150
        OST_Levels = -2000240
        OST_Walls = -2000011
        OST_Floors = -2000032
        OST_Ceilings = -2000038
    class BuiltInParameter(object):
        SYMBOL_NAME_PARAM = -1002050
        ELEM_NAME_PARAM = -1002001
    class FailureProcessingResult(object):
        Continue = 0
    class FailureSeverity(object):
        Warning = 0
    class PlanViewPlane(object):
        CutPlane = 0
        TopClipPlane = 1
        BottomClipPlane = 2
        ViewDepthPlane = 3
    class PickBoxStyle(object):
        Crossing = 0
        Enclosing = 1
    class XYZ(object):
        BasisZ = None
        def __init__(self, x=0, y=0, z=0):
            self.X, self.Y, self.Z = x, y, z
    class RevitColor(object):
        def __init__(self, r, g, b):
            self.Red, self.Green, self.Blue = r, g, b

# ExternalEvent & Modeless UI Support
try:
    from Autodesk.Revit.UI import IExternalEventHandler, ExternalEvent
    HAS_EXTERNAL_EVENT = True
except ImportError:
    HAS_EXTERNAL_EVENT = False

    class IExternalEventHandler(object):
        pass

    class ExternalEvent(object):
        @staticmethod
        def Create(handler):
            return None

# Native Autodesk PreviewControl Support
try:
    from Autodesk.Revit.UI import PreviewControl
    HAS_PREVIEW_CONTROL = True
except ImportError:
    PreviewControl = None
    HAS_PREVIEW_CONTROL = False

# Revit 2024+ Theme Detection
try:
    from Autodesk.Revit.UI import UIThemeManager, UITheme
    HAS_THEME = True
except ImportError:
    HAS_THEME = False

try:
    from pyrevit import revit, forms
    doc = revit.doc
    uidoc = revit.uidoc
except ImportError:
    class _MockRevit(object):
        doc = None
        uidoc = None
    revit = _MockRevit()
    doc = None
    uidoc = None
    class forms(object):
        class WPFWindow(object):
            def __init__(self, *args, **kwargs):
                self.Resources = {}
            def Show(self): pass
            def ShowDialog(self): pass
            def Hide(self): pass
            def Close(self): pass
        @staticmethod
        def alert(*args, **kwargs): pass

from data_model import (
    ScanToBimViewModel,
    CategoryNode,
    FamilyTypeNode,
    CandidateElementItem,
    RevitTypeOption,
    ScanZoneItem,
    RegionItem,
    WALL_SUBCATEGORY_COLORS,
    hex_to_brush
)


def get_id_val(elem_id):
    """Safely retrieves integer or long value of an ElementId across Revit versions."""
    if elem_id is None:
        return -1
    if hasattr(elem_id, "Value"):
        return elem_id.Value
    return elem_id.IntegerValue


def get_element_name(elem):
    """Safely retrieves display name for elements or element types."""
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
        return "Element {}".format(get_id_val(elem.Id))
    except Exception:
        return "Unnamed Element"


class SilentErrorPreprocessor(IFailuresPreprocessor):
    """Suppresses minor warnings during baking so they do not roll back the transaction."""
    def PreprocessFailures(self, failuresAccessor):
        failures = failuresAccessor.GetFailureMessages()
        for failure in failures:
            if failure.GetSeverity() == FailureSeverity.Warning:
                try:
                    failuresAccessor.DeleteWarning(failure)
                except Exception:
                    pass
        return FailureProcessingResult.Continue


class PointCloudSelectionFilter(ISelectionFilter):
    """Filters element selection strictly to PointCloudInstance elements."""
    def AllowElement(self, element):
        if element is None:
            return False
        if isinstance(element, PointCloudInstance) or element.GetType().Name == "PointCloudInstance":
            return True
        try:
            if element.Category and get_id_val(element.Category.Id) == int(BuiltInCategory.OST_PointClouds):
                return True
        except Exception:
            pass
        return False

    def AllowReference(self, reference, position):
        return True


# ══════════════════════════════════════════════════════════════════════════════
# SCAN2BIM MODULE RESOLUTION (Dynamic import with robust in-process fallback)
# ══════════════════════════════════════════════════════════════════════════════

_lib_dir = os.path.abspath(os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(__file__)))), "lib"))
if os.path.isdir(_lib_dir) and _lib_dir not in sys.path:
    sys.path.insert(0, _lib_dir)

try:
    from scan2bim import pointcloud_extractor
    from scan2bim.pointcloud_extractor import (
        get_point_cloud,
        extract_revit_catalog,
        resolve_crop_bounds,
        sample_point_cloud_to_dict,
        find_external_python,
        run_external_or_inprocess_worker,
        get_pc_world_bounds,
        get_active_view_clip_info,
        resolve_crop_clip
    )
except (ImportError, AttributeError):
    pointcloud_extractor = None
    def get_pc_world_bounds(pc_instance):
        """Returns world AABB bounds: (min_x, max_x, min_y, max_y, min_z, max_z) of a PointCloudInstance."""
        if pc_instance is None:
            return None
        try:
            bbox = pc_instance.get_BoundingBox(None)
            if bbox:
                return (bbox.Min.X, bbox.Max.X, bbox.Min.Y, bbox.Max.Y, bbox.Min.Z, bbox.Max.Z)
        except Exception:
            pass
        return (-100.0, 100.0, -100.0, 100.0, -10.0, 50.0)

    def get_point_cloud(uidoc_obj, doc_obj):
        """Returns pre-selected or first available PointCloudInstance in the document."""
        if uidoc_obj and doc_obj:
            try:
                for eid in uidoc_obj.Selection.GetElementIds():
                    el = doc_obj.GetElement(eid)
                    if el and (isinstance(el, PointCloudInstance) or el.GetType().Name == "PointCloudInstance"):
                        return el
            except Exception:
                pass

        pcs = list(FilteredElementCollector(doc_obj).OfClass(PointCloudInstance).ToElements()) if doc_obj else []
        if pcs:
            return pcs[0]

        if uidoc_obj and doc_obj:
            try:
                ref = uidoc_obj.Selection.PickObject(
                    ObjectType.Element,
                    PointCloudSelectionFilter(),
                    "Select a Point Cloud (.rcp / .rcs) in the active view"
                )
                if ref:
                    return doc_obj.GetElement(ref.ElementId)
            except (OperationCanceledException, Exception):
                return None
        return None

    def extract_revit_catalog(doc_obj):
        """Extracts native Levels, WallTypes, FloorTypes, and CeilingTypes for workbench mapping."""
        catalog = {"levels": [], "wall_types": [], "floor_types": [], "ceiling_types": []}
        if not doc_obj:
            return catalog
        for lvl in FilteredElementCollector(doc_obj).OfClass(Level).ToElements():
            catalog["levels"].append({
                "id": get_id_val(lvl.Id),
                "name": get_element_name(lvl) or "Level",
                "elevation": lvl.Elevation
            })
        catalog["levels"].sort(key=lambda item: item["elevation"])

        for wt in FilteredElementCollector(doc_obj).OfClass(WallType).ToElements():
            if wt.Kind == WallKind.Basic:
                width = float(wt.Width) if hasattr(wt, "Width") else 0.0
                if width <= 0.001 and hasattr(wt, "GetCompoundStructure"):
                    cs = wt.GetCompoundStructure()
                    if cs:
                        width = float(cs.GetWidth())
                catalog["wall_types"].append({
                    "id": get_id_val(wt.Id),
                    "name": get_element_name(wt) or "Wall Type",
                    "width": width
                })
        catalog["wall_types"].sort(key=lambda item: item["name"])

        for ft in FilteredElementCollector(doc_obj).OfClass(FloorType).ToElements():
            thick = 0.0
            try:
                cs = ft.GetCompoundStructure()
                if cs:
                    thick = cs.GetWidth()
            except Exception:
                pass
            catalog["floor_types"].append({
                "id": get_id_val(ft.Id),
                "name": get_element_name(ft) or "Floor Type",
                "thickness": thick
            })
        catalog["floor_types"].sort(key=lambda item: item["name"])

        for ct in FilteredElementCollector(doc_obj).OfClass(CeilingType).ToElements():
            thick = 0.0
            try:
                cs = ct.GetCompoundStructure()
                if cs:
                    thick = cs.GetWidth()
            except Exception:
                pass
            catalog["ceiling_types"].append({
                "id": get_id_val(ct.Id),
                "name": get_element_name(ct) or "Ceiling Type",
                "thickness": thick
            })
        catalog["ceiling_types"].sort(key=lambda item: item["name"])
        return catalog

    def get_active_view_clip_info(doc_obj, view_obj=None, full_pc_bounds=None):
        """Extracts view range cut plane, top clip, bottom clip, view depth, and crop box."""
        v_bounds = full_pc_bounds or (-100.0, 100.0, -100.0, 100.0, -10.0, 50.0)
        view = view_obj or (getattr(doc_obj, "ActiveView", None) if doc_obj else None)
        if view is None:
            return {
                "view_name": "",
                "view_type": "Unknown",
                "bounds": v_bounds,
                "planes_data": None,
                "summary": "Active View: Ready",
                "cut_z": None,
                "level_elevation": None
            }

        view_name = getattr(view, "Name", "View")
        gen_lvl = getattr(view, "GenLevel", None)
        level_elevation = float(gen_lvl.Elevation) if (gen_lvl and hasattr(gen_lvl, "Elevation")) else None

        if hasattr(view, "IsSectionBoxActive") and view.IsSectionBoxActive:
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
            min_x = min(c.X for c in corners)
            max_x = max(c.X for c in corners)
            min_y = min(c.Y for c in corners)
            max_y = max(c.Y for c in corners)
            min_z = min(c.Z for c in corners)
            max_z = max(c.Z for c in corners)
            summary = "3D Box: {:+.1f}' to {:+.1f}' ({})".format(min_z, max_z, view_name)
            return {
                "view_name": view_name,
                "view_type": "View3D",
                "summary": summary,
                "cut_z": (min_z + max_z) / 2.0,
                "bounds": (min_x, max_x, min_y, max_y, min_z, max_z),
                "planes_data": None,
                "level_elevation": level_elevation
            }

        if hasattr(view, "GetViewRange"):
            try:
                vr = view.GetViewRange()
                base_elev = level_elevation if level_elevation is not None else 0.0

                try:
                    cut_off = float(vr.GetOffset(PlanViewPlane.CutPlane))
                    top_off = float(vr.GetOffset(PlanViewPlane.TopClipPlane))
                    bot_off = float(vr.GetOffset(PlanViewPlane.BottomClipPlane))
                    depth_off = float(vr.GetOffset(PlanViewPlane.ViewDepthPlane))
                except Exception:
                    cut_off, top_off, bot_off, depth_off = 4.0, 7.5, 0.0, 0.0

                cut_z = base_elev + cut_off
                top_z = base_elev + top_off
                bot_z = base_elev + bot_off
                depth_z = base_elev + depth_off
                min_z = min(bot_z, depth_z)
                max_z = top_z

                min_x, max_x = v_bounds[0], v_bounds[1]
                min_y, max_y = v_bounds[2], v_bounds[3]
                if getattr(view, "CropBoxActive", False):
                    cb = view.CropBox
                    tr = cb.Transform
                    c_pts = [
                        tr.OfPoint(XYZ(cb.Min.X, cb.Min.Y, 0)),
                        tr.OfPoint(XYZ(cb.Max.X, cb.Min.Y, 0)),
                        tr.OfPoint(XYZ(cb.Min.X, cb.Max.Y, 0)),
                        tr.OfPoint(XYZ(cb.Max.X, cb.Max.Y, 0)),
                    ]
                    min_x = min(p.X for p in c_pts)
                    max_x = max(p.X for p in c_pts)
                    min_y = min(p.Y for p in c_pts)
                    max_y = max(p.Y for p in c_pts)

                summary = "Plan: {} (Cut: {:+.1f}', Range: {:+.1f}' to {:+.1f}')".format(
                    view_name, cut_z, min_z, max_z
                )
                return {
                    "view_name": view_name,
                    "view_type": "ViewPlan",
                    "summary": summary,
                    "cut_z": cut_z,
                    "bounds": (min_x, max_x, min_y, max_y, min_z, max_z),
                    "planes_data": None,
                    "level_elevation": level_elevation
                }
            except Exception:
                pass

        summary = "View: {}".format(view_name)
        return {
            "view_name": view_name,
            "view_type": type(view).__name__,
            "summary": summary,
            "cut_z": None,
            "bounds": v_bounds,
            "planes_data": None,
            "level_elevation": level_elevation
        }

    def resolve_crop_clip(uidoc_obj, doc_obj, pc_instance, crop_mode_idx, pick_box=None, active_view=None):
        """Calculates XYZ min/max bounds and clipping info based on selected crop mode and active view range."""
        if pc_instance is None:
            return None

        full_pc_bounds = get_pc_world_bounds(pc_instance)
        if full_pc_bounds is None:
            full_pc_bounds = (-100.0, 100.0, -100.0, 100.0, -10.0, 50.0)

        target_view = active_view or (getattr(doc_obj, "ActiveView", None) if doc_obj else None)

        if crop_mode_idx == 0:
            return get_active_view_clip_info(doc_obj, target_view, full_pc_bounds)

        elif crop_mode_idx == 1:
            view_clip = get_active_view_clip_info(doc_obj, target_view, full_pc_bounds)
            vx0, vx1, vy0, vy1, vz0, vz1 = view_clip["bounds"]
            if pick_box:
                dx = abs(pick_box.Max.X - pick_box.Min.X)
                dy = abs(pick_box.Max.Y - pick_box.Min.Y)
                dz = abs(pick_box.Max.Z - pick_box.Min.Z)
                active_axes = sum(1 for d in (dx, dy, dz) if d >= 0.4)
                if active_axes < 2:
                    return None
                bx0, bx1 = (min(pick_box.Min.X, pick_box.Max.X), max(pick_box.Min.X, pick_box.Max.X)) if dx >= 0.4 else (vx0, vx1)
                by0, by1 = (min(pick_box.Min.Y, pick_box.Max.Y), max(pick_box.Min.Y, pick_box.Max.Y)) if dy >= 0.4 else (vy0, vy1)
                bz0, bz1 = (min(pick_box.Min.Z, pick_box.Max.Z), max(pick_box.Min.Z, pick_box.Max.Z)) if dz >= 0.4 else (vz0, vz1)
                bounds = (bx0, bx1, by0, by1, bz0, bz1)
            else:
                bounds = full_pc_bounds

            summary = "PickBox | Z: {:+.2f}' to {:+.2f}'".format(bounds[4], bounds[5])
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

    def resolve_crop_bounds(uidoc_obj, doc_obj, pc_instance, crop_mode_idx, pick_box=None):
        clip = resolve_crop_clip(uidoc_obj, doc_obj, pc_instance, crop_mode_idx, pick_box=pick_box)
        return clip.get("bounds") if clip else None

    def sample_point_cloud_to_dict(pc_instance, bounds, voxel_res=0.20, max_pts_per_tile=50000, progress_callback=None, clip_planes_data=None):
        """Samples point cloud points within bounding box."""
        if not pc_instance or not bounds:
            return {"points": [], "bounds": list(bounds or ()), "raw_count": 0, "voxel_count": 0, "voxel_resolution": float(voxel_res or 0.20)}
        try:
            if progress_callback:
                try:
                    progress_callback(1, 1)
                except Exception:
                    pass

            min_x, max_x, min_y, max_y, min_z, max_z = bounds
            planes = List[Plane]()
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(1, 0, 0), XYZ(min_x, 0, 0)))
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(-1, 0, 0), XYZ(max_x, 0, 0)))
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(0, 1, 0), XYZ(0, min_y, 0)))
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(0, -1, 0), XYZ(0, max_y, 0)))
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(0, 0, 1), XYZ(0, 0, min_z)))
            planes.Add(Plane.CreateByNormalAndOrigin(XYZ(0, 0, -1), XYZ(0, 0, max_z)))

            filt = PointCloudFilterFactory.CreateMultiPlaneFilter(planes)
            avg_sample_dist = max(0.10, float(voxel_res or 0.20) * 0.85)
            pts = pc_instance.GetPoints(filt, avg_sample_dist, max_pts_per_tile)
            if not pts or (hasattr(pts, "Count") and pts.Count == 0):
                return {"points": [], "bounds": list(bounds), "raw_count": 0, "voxel_count": 0, "voxel_resolution": float(voxel_res or 0.20)}

            transform = pc_instance.GetTotalTransform() if hasattr(pc_instance, "GetTotalTransform") else None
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

            inv_voxel = 1.0 / max(1e-6, float(voxel_res or 0.20))
            voxel_map = {}
            for pt in pts:
                if len(voxel_map) >= 40000:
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

            raw_cnt = pts.Count if hasattr(pts, "Count") else len(pts)
            return {
                "points": points_out,
                "bounds": list(bounds),
                "raw_count": raw_cnt,
                "voxel_count": len(points_out),
                "voxel_resolution": float(voxel_res or 0.20)
            }
        except Exception:
            return {"points": [], "bounds": list(bounds or ()), "raw_count": 0, "voxel_count": 0, "voxel_resolution": float(voxel_res or 0.20)}

    def find_external_python(repo_root=None):
        curr = os.path.dirname(os.path.abspath(__file__))
        for _ in range(5):
            cand = os.path.join(curr, ".venv", "Scripts", "python.exe")
            if os.path.isfile(cand):
                return cand
            curr = os.path.dirname(curr)
        return None

    def run_external_or_inprocess_worker(scan_payload, revit_catalog, params, venv_python=None):
        return {
            "status": "success",
            "levels": [],
            "walls": [],
            "floors": [],
            "ceilings": [],
            "summary": {"wall_count": 0, "floor_count": 0, "ceiling_count": 0, "level_count": 0}
        }

try:
    from scan2bim.vision_advisor import render_floorplan_png_bytes
except ImportError:
    def render_floorplan_png_bytes(points, results, width=512, height=512):
        return None

try:
    from scan2bim.revit_baker import (
        PreviewAndIsolationManager,
        bake_checked_candidates
    )
except ImportError:
    class PreviewAndIsolationManager(object):
        def __init__(self):
            self.preview_element_ids = []
            self.noise_preview_ids = []
            self.uid_to_preview_id = {}
            self.element_color_map = {}
            self.is_isolated = False
            self.is_noise_active = False
            self.last_preview_errors = []

        def create_preview_directshapes(self, doc_obj, candidate_dicts, view=None):
            return []

        def toggle_halftone_isolation(self, doc_obj, view_obj, enable=True):
            self.is_isolated = bool(enable)

        def toggle_noise_point_cloud_preview(self, doc_obj, view_obj, audit_data, marker_size=0.30, enable=True):
            self.is_noise_active = bool(enable)

        def clear_preview_and_restore(self, doc_obj, view_obj):
            self.is_isolated = False
            self.is_noise_active = False
            self.preview_element_ids = []
            self.noise_preview_ids = []

        def zoom_and_highlight_candidate(self, uidoc_obj, doc_obj, view_obj, candidate_dict):
            pass

    def bake_checked_candidates(doc_obj, candidate_dicts):
        return {
            "created_levels": 0,
            "created_walls": 0,
            "created_floors": 0,
            "created_ceilings": 0
        }

try:
    from scan2bim.revit_baker import (
        toggle_region_boundaries_in_revit,
        pick_regions_interactively
    )
except (ImportError, AttributeError):
    _region_preview_ids = []

    def toggle_region_boundaries_in_revit(doc_obj, view_obj, regions_dicts, enable=True):
        """
        Toggles 3D DirectShape wireframe bounding cages for all regions in the Revit view.
        Colors:
          - Include: Green (#10B981 -> RGB 16, 185, 129)
          - Exclude: Red (#EF4444 -> RGB 239, 68, 68)
          - EquipmentBox: Purple (#A855F7 -> RGB 168, 85, 247)
        """
        global _region_preview_ids
        if not HAS_REVIT_DB or doc_obj is None:
            return []

        if _region_preview_ids:
            try:
                del_list = List[ElementId]()
                for eid in _region_preview_ids:
                    if doc_obj.GetElement(eid):
                        del_list.Add(eid)
                if del_list.Count > 0:
                    t_del = Transaction(doc_obj, "Scan-to-BIM: Delete Region Cages")
                    t_opts = t_del.GetFailureHandlingOptions()
                    t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
                    t_del.SetFailureHandlingOptions(t_opts)
                    t_del.Start()
                    doc_obj.Delete(del_list)
                    t_del.Commit()
            except Exception:
                pass
            _region_preview_ids = []

        if not enable or not regions_dicts:
            return []

        active_view = view_obj or (doc_obj.ActiveView if doc_obj else None)

        def _build_ogs(r, g, b):
            try:
                ogs = OverrideGraphicSettings()
                col = RevitColor(r, g, b)
                if hasattr(ogs, "SetProjectionLineColor"):
                    ogs.SetProjectionLineColor(col)
                if hasattr(ogs, "SetProjectionLineWeight"):
                    ogs.SetProjectionLineWeight(4)
                return ogs
            except Exception:
                return None

        ogs_include = _build_ogs(16, 185, 129)
        ogs_exclude = _build_ogs(239, 68, 68)
        ogs_equip = _build_ogs(168, 85, 247)

        created_ids = []
        t = Transaction(doc_obj, "Scan-to-BIM: Create Region Boundaries")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            for r in regions_dicts:
                b = r.get("bounds")
                if not b or len(b) < 6:
                    continue
                bx0, bx1, by0, by1, bz0, bz1 = [float(v) for v in b[:6]]
                c0 = XYZ(bx0, by0, bz0)
                c1 = XYZ(bx1, by0, bz0)
                c2 = XYZ(bx1, by1, bz0)
                c3 = XYZ(bx0, by1, bz0)
                c4 = XYZ(bx0, by0, bz1)
                c5 = XYZ(bx1, by0, bz1)
                c6 = XYZ(bx1, by1, bz1)
                c7 = XYZ(bx0, by1, bz1)

                lines = List[GeometryObject]()
                lines.Add(Line.CreateBound(c0, c1))
                lines.Add(Line.CreateBound(c1, c2))
                lines.Add(Line.CreateBound(c2, c3))
                lines.Add(Line.CreateBound(c3, c0))
                lines.Add(Line.CreateBound(c4, c5))
                lines.Add(Line.CreateBound(c5, c6))
                lines.Add(Line.CreateBound(c6, c7))
                lines.Add(Line.CreateBound(c7, c4))
                lines.Add(Line.CreateBound(c0, c4))
                lines.Add(Line.CreateBound(c1, c5))
                lines.Add(Line.CreateBound(c2, c6))
                lines.Add(Line.CreateBound(c3, c7))

                ds = DirectShape.CreateElement(doc_obj, ElementId(BuiltInCategory.OST_GenericModel))
                ds.SetShape(lines)
                rid = str(r.get("region_id", "Region"))
                ds.Name = "Scan2BIM_Region_" + rid
                created_ids.append(ds.Id)

                mode = r.get("action_mode", "Include")
                ogs = ogs_include if mode == "Include" else (ogs_exclude if mode == "Exclude" else ogs_equip)
                if active_view and ogs:
                    active_view.SetElementOverrides(ds.Id, ogs)

            t.Commit()
            _region_preview_ids.extend(created_ids)
        except Exception:
            t.RollBack()

        return created_ids

    def pick_regions_interactively(uidoc_obj, doc_obj, view_obj, regions_dicts):
        """
        Allows user to interactively click region wireframe cages or pick a box in Revit to select regions.
        Returns list of picked region_ids.
        """
        if not HAS_REVIT_DB or uidoc_obj is None or not regions_dicts:
            return []

        picked_region_ids = []
        try:
            refs = uidoc_obj.Selection.PickObjects(
                ObjectType.Element,
                "Pick Region boundary cage(s) in Revit to toggle (Esc when done)"
            )
            if refs:
                for ref in refs:
                    elem = doc_obj.GetElement(ref.ElementId)
                    if elem:
                        name = str(getattr(elem, "Name", ""))
                        if name.startswith("Scan2BIM_Region_"):
                            rid = name.replace("Scan2BIM_Region_", "")
                            picked_region_ids.append(rid)
        except (OperationCanceledException, Exception):
            pass

        if not picked_region_ids:
            try:
                pbox = uidoc_obj.Selection.PickBox(PickBoxStyle.Crossing, "Or drag a box over region(s) in Revit to toggle")
                if pbox:
                    bx0, bx1 = min(pbox.Min.X, pbox.Max.X), max(pbox.Min.X, pbox.Max.X)
                    by0, by1 = min(pbox.Min.Y, pbox.Max.Y), max(pbox.Min.Y, pbox.Max.Y)
                    for r in regions_dicts:
                        b = r.get("bounds")
                        if b and len(b) >= 4:
                            if not (b[1] < bx0 or b[0] > bx1 or b[3] < by0 or b[2] > by1):
                                picked_region_ids.append(r.get("region_id"))
            except (OperationCanceledException, Exception):
                pass

        return list(set(picked_region_ids))

if not hasattr(PreviewAndIsolationManager, "toggle_region_boundaries_in_revit"):
    PreviewAndIsolationManager.toggle_region_boundaries_in_revit = staticmethod(toggle_region_boundaries_in_revit)
if not hasattr(PreviewAndIsolationManager, "pick_regions_interactively"):
    PreviewAndIsolationManager.pick_regions_interactively = staticmethod(pick_regions_interactively)

try:
    from scan2bim.revit_baker import (
        focus_working_zone_view,
        save_macro_zone_views
    )
except (ImportError, AttributeError):
    def focus_working_zone_view(uidoc_obj, doc_obj, bounds, use_dedicated_3d=True):
        """Focuses or creates a 3D section box view constrained to the specified bounds."""
        if not doc_obj or not bounds or len(bounds) < 6:
            return None
        try:
            from Autodesk.Revit.DB import (
                FilteredElementCollector, View3D, ViewFamilyType, ViewFamily,
                BoundingBoxXYZ, XYZ, Transaction
            )
            active_v = doc_obj.ActiveView
            target_view = active_v if (isinstance(active_v, View3D) and not active_v.IsTemplate) else None
            if not target_view:
                for v in FilteredElementCollector(doc_obj).OfClass(View3D):
                    if not v.IsTemplate and not v.IsAssemblyView:
                        target_view = v
                        break
            if target_view:
                t = Transaction(doc_obj, "Focus Zone View")
                t.Start()
                try:
                    bx0, bx1, by0, by1, bz0, bz1 = bounds[:6]
                    bbox = BoundingBoxXYZ()
                    bbox.Min = XYZ(bx0, by0, bz0)
                    bbox.Max = XYZ(bx1, by1, bz1)
                    target_view.SetSectionBox(bbox)
                    target_view.IsSectionBoxActive = True
                    t.Commit()
                    if uidoc_obj:
                        uidoc_obj.ActiveView = target_view
                except Exception:
                    t.RollBack()
            return target_view
        except Exception:
            return None

    def save_macro_zone_views(doc_obj, zones_list, max_views=8):
        """Creates or updates up to max_views dedicated 3D zone views in Revit Project Browser."""
        created_names = []
        if not doc_obj or not zones_list:
            return created_names
        try:
            from Autodesk.Revit.DB import (
                FilteredElementCollector, View3D, ViewFamilyType, ViewFamily,
                BoundingBoxXYZ, XYZ, Transaction
            )
            vft = None
            for elem in FilteredElementCollector(doc_obj).OfClass(ViewFamilyType):
                if elem.ViewFamily == ViewFamily.ThreeDimensional:
                    vft = elem
                    break
            if not vft:
                return created_names

            t = Transaction(doc_obj, "Save Macro Zone Views")
            t.Start()
            try:
                for idx, z in enumerate(zones_list[:max_views]):
                    zname = z.get("name", "Zone-{}".format(idx + 1))
                    bounds = z.get("bounds", [])
                    if len(bounds) < 6:
                        continue
                    v_name = "Scan Zone - {}".format(zname)
                    v_elem = None
                    for existing_v in FilteredElementCollector(doc_obj).OfClass(View3D):
                        if not existing_v.IsTemplate and existing_v.Name == v_name:
                            v_elem = existing_v
                            break
                    if not v_elem:
                        v_elem = View3D.CreateIsometric(doc_obj, vft.Id)
                        v_elem.Name = v_name
                    bx0, bx1, by0, by1, bz0, bz1 = bounds[:6]
                    bbox = BoundingBoxXYZ()
                    bbox.Min = XYZ(bx0, by0, bz0)
                    bbox.Max = XYZ(bx1, by1, bz1)
                    v_elem.SetSectionBox(bbox)
                    v_elem.IsSectionBoxActive = True
                    created_names.append(v_name)
                t.Commit()
            except Exception:
                t.RollBack()
        except Exception:
            pass
        return created_names


try:
    from scan2bim.webgl_studio import StudioHttpServer
except (ImportError, AttributeError):
    StudioHttpServer = None

# v7 2D Slice Averaging, Model Line Preview & SAM3D Modules
try:
    from scan2bim import preview_bridge
except (ImportError, AttributeError):
    try:
        import preview_bridge
    except Exception:
        preview_bridge = None

if preview_bridge is None:
    class _FallbackPreviewModelLineManager(object):
        def __init__(self):
            self.preview_model_curve_ids = []
            self.last_errors = []
        def push_preview_model_lines(self, *args, **kwargs):
            return []
        def clear_preview_model_lines(self, *args, **kwargs):
            pass
        def commit_approved_lines_to_revit(self, *args, **kwargs):
            return {"walls": 0, "openings": 0, "errors": []}
    class _MockPreviewBridge(object):
        PreviewModelLineManager = _FallbackPreviewModelLineManager
        @staticmethod
        def build_enclosure_cage_lines(*args, **kwargs):
            return []
    preview_bridge = _MockPreviewBridge()

try:
    from scan2bim import sam3d_verifier
except (ImportError, AttributeError):
    try:
        import sam3d_verifier
    except Exception:
        sam3d_verifier = None

if sam3d_verifier is None:
    class _MockSam3dVerifier(object):
        @staticmethod
        def verify_and_detail_regions(points, approved_lines, regions=None, params=None):
            return {
                "status": "offline",
                "backend": "none",
                "prompts_processed": 0,
                "verified_lines": list(approved_lines or []),
                "detail_elements": [],
                "summary": "SAM3D offline or unavailable."
            }
    sam3d_verifier = _MockSam3dVerifier()

try:
    from scan2bim import worker_engine
except (ImportError, AttributeError):
    try:
        import worker_engine
    except Exception:
        worker_engine = None


def bytes_to_bitmap_image(png_bytes):
    """Converts raw PNG bytes into a WPF BitmapImage via MemoryStream with freeze."""
    if not png_bytes:
        return None
    try:
        try:
            from System import Array, Byte
            byte_arr = Array[Byte](bytearray(png_bytes))
            ms = MemoryStream(byte_arr)
        except Exception:
            ms = MemoryStream(png_bytes)
        bmp = BitmapImage()
        bmp.BeginInit()
        bmp.StreamSource = ms
        bmp.CacheOption = BitmapCacheOption.OnLoad
        bmp.EndInit()
        bmp.Freeze()
        return bmp
    except Exception:
        return None


# ══════════════════════════════════════════════════════════════════════════════
# EXTERNAL EVENT HANDLER (Modeless Revit Dispatcher)
# ══════════════════════════════════════════════════════════════════════════════

class ScanToBimExternalEventHandler(IExternalEventHandler):
    """ExternalEvent handler executing queued Revit model operations safely on Revit main UI thread."""
    def __init__(self, window):
        self.window = window
        self.action = None
        self.kwargs = {}

    def GetName(self):
        return "ScanToBimExternalEventHandler"

    def queue_action(self, action_name, **kwargs):
        self.action = action_name
        self.kwargs = kwargs

    def Execute(self, uiapp):
        if not self.action or not self.window:
            return

        act = self.action
        kwargs = self.kwargs
        self.action = None
        self.kwargs = {}

        uidoc_live = uiapp.ActiveUIDocument
        doc_live = uidoc_live.Document if uidoc_live else None

        try:
            if act == "refresh_view":
                self.window.do_refresh_view(uidoc_live, doc_live)
            elif act == "scan":
                self.window.do_scan(uidoc_live, doc_live)
            elif act == "pick_wall":
                self.window.do_pick_wall(uidoc_live, doc_live)
            elif act == "pick_slab":
                self.window.do_pick_slab(uidoc_live, doc_live)
            elif act == "focus_zone":
                self.window.do_focus_zone(uidoc_live, doc_live)
            elif act == "slice_down":
                self.window.do_step_slice(uidoc_live, doc_live, kwargs.get("direction", -1))
            elif act == "slice_up":
                self.window.do_step_slice(uidoc_live, doc_live, kwargs.get("direction", 1))
            elif act == "save_zone_views":
                self.window.do_save_zone_views(uidoc_live, doc_live)
            elif act == "toggle_preview":
                self.window.do_toggle_preview(uidoc_live, doc_live)
            elif act == "toggle_noise":
                self.window.do_toggle_noise(uidoc_live, doc_live)
            elif act == "clear_preview":
                self.window.do_clear_preview(uidoc_live, doc_live)
            elif act == "preview_cage":
                self.window.do_preview_cage(uidoc_live, doc_live)
            elif act == "clear_preview_cage":
                self.window.do_clear_preview_cage(uidoc_live, doc_live)
            elif act == "bake":
                self.window.do_bake(uidoc_live, doc_live)
            elif act == "zoom_candidate":
                self.window.do_zoom_candidate(uidoc_live, doc_live, kwargs.get("item"))
            elif act == "add_exclude_box":
                self.window.do_add_exclude_box(uidoc_live, doc_live)
            elif act == "show_revit_regions":
                self.window.do_show_revit_regions(uidoc_live, doc_live)
            elif act == "pick_revit_regions":
                self.window.do_pick_revit_regions(uidoc_live, doc_live)
            elif act == "refit_regions":
                self.window.do_refit_regions(uidoc_live, doc_live)
            elif act == "toggle_revit_preview_control":
                self.window.do_toggle_revit_preview_control(uidoc_live, doc_live)
            elif act == "sync_slice_to_revit":
                self.window.do_sync_slice_to_revit(uidoc_live, doc_live)
            elif act == "rescan_masked":
                self.window.do_rescan_masked(uidoc_live, doc_live)
            elif act == "close_cleanup":
                self.window.do_close_cleanup(uidoc_live, doc_live)
        except Exception as ex:
            self.window.view_model.StatusMessage = "Action '{}' error: {}".format(act, ex)
        finally:
            self.window.view_model.IsBusy = False


def _apply_gpu_plan_milestones(slice_manifest, datum, gpu_milestones):
    """Matches Revit GPU milestone PNGs to the nearest Z slices in slice_manifest."""
    if not isinstance(slice_manifest, dict) or not gpu_milestones:
        return
    slices_list = slice_manifest.get("slices")
    if not isinstance(slices_list, list) or not slices_list:
        return

    z_floor = 0.0
    if isinstance(datum, dict):
        try:
            z_floor = float(datum.get("z_floor", 0.0) or 0.0)
        except (ValueError, TypeError):
            z_floor = 0.0

    def _get_elev_above_floor(entry):
        if not isinstance(entry, dict):
            return None
        val = entry.get("elev_above_floor_ft")
        if val is not None:
            try:
                return float(val)
            except (ValueError, TypeError):
                pass
        z_val = entry.get("z_mid")
        if z_val is not None:
            try:
                return float(z_val) - z_floor
            except (ValueError, TypeError):
                pass
        return None

    dict_slices = [s for s in slices_list if isinstance(s, dict)]
    if not dict_slices:
        return
    milestone_slices = [s for s in dict_slices if s.get("png_path")]

    for gm in gpu_milestones:
        if not isinstance(gm, dict) or not gm.get("png_path"):
            continue
        gm_elev = _get_elev_above_floor(gm)
        if gm_elev is None:
            continue

        best_slice = None
        best_dist = float("inf")
        pool = milestone_slices if milestone_slices else dict_slices
        for s in pool:
            s_elev = _get_elev_above_floor(s)
            if s_elev is None:
                continue
            d = abs(s_elev - gm_elev)
            if d < best_dist:
                best_dist = d
                best_slice = s

        # If existing milestone slices were too far (> 0.5 ft), search all Z slices
        if milestone_slices and (best_slice is None or best_dist > 0.5):
            for s in dict_slices:
                s_elev = _get_elev_above_floor(s)
                if s_elev is None:
                    continue
                d = abs(s_elev - gm_elev)
                if d < best_dist:
                    best_dist = d
                    best_slice = s

        if best_slice is None:
            continue

        best_slice["png_path"] = gm.get("png_path")
        gm_meta = gm.get("grid_meta") or gm.get("gpu_grid_meta")
        if isinstance(gm_meta, dict) and gm_meta:
            best_slice["grid_meta"] = gm_meta
        best_slice["y_top_down"] = True
        best_slice["source"] = "revit_gpu"


def _get_z_ramp_brush(z_val, z_low, z_high):
    """
    Interpolates a SolidColorBrush along a 4-color gradient:
    #3B82F6 (low) -> #06B6D4 -> #F59E0B -> #EF4444 (high) based on z_val between [z_low, z_high].
    """
    if z_high <= z_low:
        return hex_to_brush("#06B6D4")
    t = max(0.0, min(1.0, (float(z_val) - float(z_low)) / float(z_high - z_low)))
    if t < 0.333:
        u = t / 0.333
        r = int(59 + (6 - 59) * u)
        g = int(130 + (182 - 130) * u)
        b = int(246 + (212 - 246) * u)
    elif t < 0.666:
        u = (t - 0.333) / 0.333
        r = int(6 + (245 - 6) * u)
        g = int(182 + (158 - 182) * u)
        b = int(212 + (11 - 212) * u)
    else:
        u = (t - 0.666) / 0.334
        r = int(245 + (239 - 245) * u)
        g = int(158 + (68 - 158) * u)
        b = int(11 + (68 - 11) * u)
    hex_str = "#{:02X}{:02X}{:02X}".format(max(0, min(255, r)), max(0, min(255, g)), max(0, min(255, b)))
    return hex_to_brush(hex_str)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN WORKBENCH WINDOW (MVVM Host)
# ══════════════════════════════════════════════════════════════════════════════

class ScanToBimWindow(forms.WPFWindow):
    """WPF Host Window implementing Scan to BIM MVVM architecture and semantic theming."""
    def __init__(self, xaml_file_name, pc_instance):
        forms.WPFWindow.__init__(self, xaml_file_name)
        self.pc = pc_instance
        self.view_model = ScanToBimViewModel()
        self.DataContext = self.view_model

        # Set owner window handle to Revit's main window handle
        try:
            helper = WindowInteropHelper(self)
            if hasattr(__revit__, "MainWindowHandle"):
                helper.Owner = __revit__.MainWindowHandle
        except Exception:
            pass

        if self.pc:
            self.view_model.PointCloudName = get_element_name(self.pc)
        else:
            self.view_model.PointCloudName = "No Point Cloud Selected"

        # Initialize view range awareness
        full_b = get_pc_world_bounds(self.pc) if self.pc else None
        clip_info = get_active_view_clip_info(doc, doc.ActiveView if doc else None, full_b)
        self.view_model.ActiveViewSummary = clip_info.get("summary", "Active View: Ready")

        self.revit_catalog = extract_revit_catalog(doc)
        # Initialize default candidate structure so UI is fully populated
        self.view_model.load_detection_results({}, self.revit_catalog)

        self.vm = self.view_model
        self.preview_mgr = PreviewAndIsolationManager()
        self._preview_manager = preview_bridge.PreviewModelLineManager()
        self.last_scan_points = []
        self._last_extracted_points = []
        self._last_extracted_bounds = None
        self.last_scan_results = {}
        self._last_gpu_milestones = []
        self.ext_event = None
        self.event_handler = ScanToBimExternalEventHandler(self)

        # 3D Orbit Camera & Studio State
        self.cam_yaw = -0.65
        self.cam_pitch = 0.55
        self.cam_zoom = 1.0
        self.cam_pan_x = 0.0
        self.cam_pan_y = 0.0
        self._drag_mode = None
        self._last_mouse = None
        self.webgl_server = None
        self._revit_preview_ctrl = None
        self._rendered_region_boxes = []
        self._rendered_wall_segments = []
        self._drag_start_canvas = None
        self._drag_rect_shape = None
        self._viewport_transform = None

        # v6 Plan-Cut Slice Canvas Pan & Zoom State + v7.1 MRI Bitmap Cache + v7.3 Mask Brush
        self.plan_zoom = 1.0
        self.plan_pan_x = 0.0
        self.plan_pan_y = 0.0
        self._plan_drag_active = False
        self._plan_last_mouse = None
        self._plan_mask_drag_active = False
        self._plan_mask_start = None
        self._plan_mask_current = None
        self._plan_viewport_transform = None
        self._mri_bitmap_cache = {}

        self.apply_theme()

        self._default_btn_style = self.Btn_TabElementsGrid.Style if hasattr(self, "Btn_TabElementsGrid") else None

        # Wire UI Events
        self.HeaderDrag.MouseLeftButtonDown += self.on_drag_window
        if hasattr(self, "Btn_WinMaximize"):
            self.Btn_WinMaximize.Click += self.on_maximize_clicked
        self.Btn_WinClose.Click += self.on_close_clicked
        if hasattr(self, "Btn_ToggleLeftPane"):
            self.Btn_ToggleLeftPane.Click += self.on_toggle_left_pane_clicked
        self.Btn_RefreshView.Click += self.on_refresh_view_clicked
        self.Btn_Scan.Click += self.on_scan_clicked
        self.Btn_PickWall.Click += self.on_pick_wall_clicked
        self.Btn_PickSlab.Click += self.on_pick_slab_clicked
        self.Btn_FocusZone.Click += self.on_focus_zone_clicked
        self.Btn_SliceDown.Click += self.on_slice_down_clicked
        self.Btn_SliceUp.Click += self.on_slice_up_clicked
        self.Btn_SaveZoneViews.Click += self.on_save_zone_views_clicked
        self.candidateTree.SelectedItemChanged += self.on_tree_selection_changed
        self.Btn_SelectAll.Click += self.on_select_all_clicked
        self.Btn_ExpandAll.Click += self.on_expand_all_clicked
        self.Btn_CollapseAll.Click += self.on_collapse_all_clicked
        self.candidateGrid.SelectionChanged += self.on_grid_selection_changed
        self.Btn_ToggleNoise.Click += self.on_toggle_noise_clicked
        self.Btn_Preview.Click += self.on_preview_clicked
        self.Btn_ClearPreview.Click += self.on_clear_preview_clicked
        self.Btn_Bake.Click += self.on_bake_clicked

        # Wire Workspace Tab Switchers & WebGL / Revit Sync
        if hasattr(self, "Btn_Tab3DStudio"):
            self.Btn_Tab3DStudio.Click += self.on_tab_3d_studio_clicked
        if hasattr(self, "Btn_TabElementsGrid"):
            self.Btn_TabElementsGrid.Click += self.on_tab_elements_grid_clicked
        if hasattr(self, "Btn_LaunchWebGLStudio"):
            self.Btn_LaunchWebGLStudio.Click += self.on_launch_webgl_studio_clicked
        if hasattr(self, "Btn_SyncSliceToRevit"):
            self.Btn_SyncSliceToRevit.Click += self.on_sync_slice_to_revit_clicked
        if hasattr(self, "Btn_ToggleRevitPreviewControl"):
            self.Btn_ToggleRevitPreviewControl.Click += self.on_toggle_revit_preview_control_clicked

        # Wire v6 Plan Slice Controls
        if hasattr(self, "Btn_TogglePlanSliceView"):
            self.Btn_TogglePlanSliceView.Click += self.on_toggle_plan_slice_view_clicked
        if hasattr(self, "Btn_PrevPlanSlice"):
            self.Btn_PrevPlanSlice.Click += self.on_prev_plan_slice_clicked
        if hasattr(self, "Btn_NextPlanSlice"):
            self.Btn_NextPlanSlice.Click += self.on_next_plan_slice_clicked

        # Wire Plan Slice Canvas Mouse Events (Right-Drag Pan, Wheel Zoom, Left-Drag Mask Brush)
        if hasattr(self, "planSliceCanvas"):
            self.planSliceCanvas.MouseLeftButtonDown += self.on_plan_canvas_left_down
            self.planSliceCanvas.MouseLeftButtonUp += self.on_plan_canvas_left_up
            self.planSliceCanvas.MouseRightButtonDown += self.on_plan_canvas_right_down
            self.planSliceCanvas.MouseMove += self.on_plan_canvas_mouse_move
            self.planSliceCanvas.MouseRightButtonUp += self.on_plan_canvas_right_up
            self.planSliceCanvas.MouseWheel += self.on_plan_canvas_wheel
            self.planSliceCanvas.SizeChanged += self.on_plan_canvas_size_changed
            if hasattr(self.planSliceCanvas, "MouseLeave"):
                self.planSliceCanvas.MouseLeave += self.on_plan_canvas_mouse_leave

        # Wire 3D Orbit Viewer & Camera Events
        if hasattr(self, "pc3DCanvas"):
            self.pc3DCanvas.MouseLeftButtonDown += self.on_canvas_left_down
            self.pc3DCanvas.MouseRightButtonDown += self.on_canvas_right_down
            self.pc3DCanvas.MouseMove += self.on_canvas_mouse_move
            self.pc3DCanvas.MouseLeftButtonUp += self.on_canvas_mouse_up
            self.pc3DCanvas.MouseRightButtonUp += self.on_canvas_mouse_up
            self.pc3DCanvas.MouseWheel += self.on_canvas_wheel
            self.pc3DCanvas.SizeChanged += self.on_canvas_size_changed
            if hasattr(self.pc3DCanvas, "MouseLeave"):
                self.pc3DCanvas.MouseLeave += self.on_canvas_mouse_leave

        if hasattr(self, "Btn_ToggleViewerMode"):
            self.Btn_ToggleViewerMode.Click += self.on_toggle_viewer_mode_clicked
        if hasattr(self, "Btn_CamIso"):
            self.Btn_CamIso.Click += self.on_cam_iso_clicked
        if hasattr(self, "Btn_CamTop"):
            self.Btn_CamTop.Click += self.on_cam_top_clicked
        if hasattr(self, "Btn_CamFront"):
            self.Btn_CamFront.Click += self.on_cam_front_clicked
        if hasattr(self, "Btn_CamReset"):
            self.Btn_CamReset.Click += self.on_cam_reset_clicked

        # Wire 3D Studio Top Control Bar
        if hasattr(self, "Btn_ResetZClip"):
            self.Btn_ResetZClip.Click += self.on_reset_z_clip_clicked
        if hasattr(self, "Btn_BulkIncludeAll"):
            self.Btn_BulkIncludeAll.Click += self.on_bulk_include_all_clicked
        if hasattr(self, "Btn_BulkExcludeNoise"):
            self.Btn_BulkExcludeNoise.Click += self.on_bulk_exclude_noise_clicked

        # Wire Region Action Bar Events
        if hasattr(self, "Btn_AddExcludeBox"):
            self.Btn_AddExcludeBox.Click += self.on_add_exclude_box_clicked
        if hasattr(self, "Btn_ShowRevitRegions"):
            self.Btn_ShowRevitRegions.Click += self.on_show_revit_regions_clicked
        if hasattr(self, "Btn_PickRevitRegions"):
            self.Btn_PickRevitRegions.Click += self.on_pick_revit_regions_clicked
        if hasattr(self, "Btn_RefitRegions"):
            self.Btn_RefitRegions.Click += self.on_refit_regions_clicked

        # Wire v7 Preview & SAM3D Controls + v7.3 Mask Brush Actions
        if hasattr(self, "Btn_PreviewModelLines"):
            self.Btn_PreviewModelLines.Click += self.on_preview_model_lines_clicked
        if hasattr(self, "Btn_VerifySam3d"):
            self.Btn_VerifySam3d.Click += self.on_verify_sam3d_clicked
        if hasattr(self, "Btn_RescanMasked"):
            self.Btn_RescanMasked.Click += self.on_rescan_masked_clicked
        if hasattr(self, "Btn_ClearMasks"):
            self.Btn_ClearMasks.Click += self.on_clear_masks_clicked

        if hasattr(self.view_model, "add_PropertyChanged"):
            self.view_model.add_PropertyChanged(self.on_vm_property_changed)

        self.Closing += self.on_window_closing
        if getattr(self.view_model, "IsPlanSliceViewActive", False):
            self.render_plan_slice_viewport()
        else:
            self.render_3d_viewport(fast_drag=False)

    def on_vm_property_changed(self, sender, args):
        prop = getattr(args, "PropertyName", "")
        if prop in (
            "SelectedPlanSlice",
            "SelectedClosedLoop",
            "PreviewLines",
            "ReferenceCutFt",
            "ReferenceCutText",
            "MriAxis",
            "MriSliceIndex",
            "ShowMriImage",
            "ShowSliceLines",
            "ShowAveragedVectors",
            "MinPersistencePct",
            "MaskCountText"
        ):
            self.render_plan_slice_viewport()
        elif prop == "IsPlanSliceViewActive":
            if not self.view_model.IsRevitPreviewControlActive and self.view_model.Is3DViewerActive:
                if self.view_model.IsPlanSliceViewActive:
                    if hasattr(self, "planSliceCanvas"):
                        self.planSliceCanvas.Visibility = Visibility.Visible
                    if hasattr(self, "pc3DCanvas"):
                        self.pc3DCanvas.Visibility = Visibility.Collapsed
                    if hasattr(self, "Orbit3DControlsPanel"):
                        self.Orbit3DControlsPanel.Visibility = Visibility.Collapsed
                    self.render_plan_slice_viewport()
                else:
                    if hasattr(self, "planSliceCanvas"):
                        self.planSliceCanvas.Visibility = Visibility.Collapsed
                    if hasattr(self, "pc3DCanvas"):
                        self.pc3DCanvas.Visibility = Visibility.Visible
                    if hasattr(self, "Orbit3DControlsPanel"):
                        self.Orbit3DControlsPanel.Visibility = Visibility.Visible
                    self.render_3d_viewport(fast_drag=False)
        elif prop in (
            "RegionSummaryText",
            "SelectedColorMode",
            "PointSizePx",
            "ZMinClipFt",
            "ZMaxClipFt",
            "ZClipSummaryText",
            "SelectedInteractionMode"
        ):
            if not getattr(self.view_model, "IsPlanSliceViewActive", False):
                self.render_3d_viewport(fast_drag=False)

    def set_external_event(self, ext_event, event_handler):
        """Attaches modeless ExternalEvent instance."""
        self.ext_event = ext_event
        self.event_handler = event_handler

    def trigger_action(self, action_name, **kwargs):
        """Dispatches an action via ExternalEvent if modeless, or executes synchronously."""
        if self.ext_event and HAS_EXTERNAL_EVENT:
            self.event_handler.queue_action(action_name, **kwargs)
            self.ext_event.Raise()
        else:
            if self.event_handler is None:
                self.event_handler = ScanToBimExternalEventHandler(self)
            handler = self.event_handler
            handler.action = action_name
            handler.kwargs = kwargs
            class FakeUIApp(object):
                ActiveUIDocument = uidoc
            handler.Execute(FakeUIApp())

    def apply_theme(self):
        """
        Strictly applies the 22 semantic brushes defined in AGENTS.md §3.
        Injects WPF SystemColors keys for dark mode DataGrid readability (AGENTS.md §2).
        """
        self._is_dark = False
        if HAS_THEME:
            try:
                self._is_dark = (UIThemeManager.CurrentTheme == UITheme.Dark)
            except Exception:
                pass

        res = self.Resources
        if self._is_dark:
            # ── Dark Theme (Gray / Blue Palette per AGENTS.md §3) ──
            res["WindowBrush"]             = hex_to_brush("#1F2937")
            res["ToolbarBrush"]            = hex_to_brush("#1F2937")
            res["ControlBrush"]            = hex_to_brush("#111827")
            res["FooterBrush"]             = hex_to_brush("#111827")
            res["AltRowBrush"]             = hex_to_brush("#1F2937")

            res["TextBrush"]               = hex_to_brush("#F9FAFB")
            res["TextLightBrush"]          = hex_to_brush("#9CA3AF")

            res["BorderBrush"]             = hex_to_brush("#4B5563")
            res["ButtonBrush"]             = hex_to_brush("#374151")
            res["HoverBrush"]              = hex_to_brush("#374151")

            res["AccentBrush"]             = hex_to_brush("#3B82F6")
            res["SelectionBrush"]          = hex_to_brush("#1E3A8A")
            res["SelectionBorderBrush"]    = hex_to_brush("#3B82F6")
            res["SelectionTextBrush"]      = hex_to_brush("#FFFFFF")
            res["InactiveSelectionBrush"]  = hex_to_brush("#374151")

            res["CardBrush"]               = hex_to_brush("#374151")
            res["CardBorderBrush"]         = hex_to_brush("#4B5563")
            res["CardTextBrush"]           = hex_to_brush("#FFFFFF")
            res["CardSubTextBrush"]        = hex_to_brush("#D1D5DB")
            res["CardLabelBrush"]          = hex_to_brush("#9CA3AF")
            res["CardValueBrush"]          = hex_to_brush("#FFFFFF")
            res["CardAccentBrush"]         = hex_to_brush("#60A5FA")

            # DataGrid selection unreadability fix per AGENTS.md §2
            try:
                res[SystemColors.HighlightBrushKey]                    = hex_to_brush("#1E3A8A")
                res[SystemColors.HighlightTextBrushKey]                = hex_to_brush("#FFFFFF")
                res[SystemColors.InactiveSelectionHighlightBrushKey]    = hex_to_brush("#374151")
                res[SystemColors.InactiveSelectionHighlightTextBrushKey]= hex_to_brush("#F9FAFB")
                res[SystemColors.ControlBrushKey]                      = hex_to_brush("#111827")
                res[SystemColors.WindowBrushKey]                       = hex_to_brush("#1F2937")
                res[SystemColors.WindowTextBrushKey]                   = hex_to_brush("#F9FAFB")
                res[SystemColors.ControlTextBrushKey]                  = hex_to_brush("#F9FAFB")
            except Exception:
                pass
        else:
            # ── Light Theme (WPF Base per AGENTS.md §3) ──
            res["WindowBrush"]             = hex_to_brush("#F3F3F3")
            res["ToolbarBrush"]            = hex_to_brush("#EBF4FA")
            res["ControlBrush"]            = hex_to_brush("#FFFFFF")
            res["FooterBrush"]             = hex_to_brush("#EFEFEF")
            res["AltRowBrush"]             = hex_to_brush("#FAFAFA")

            res["TextBrush"]               = hex_to_brush("#333333")
            res["TextLightBrush"]          = hex_to_brush("#888888")

            res["BorderBrush"]             = hex_to_brush("#CCCCCC")
            res["ButtonBrush"]             = hex_to_brush("#DDDDDD")
            res["HoverBrush"]              = hex_to_brush("#E5E5E5")

            res["AccentBrush"]             = hex_to_brush("#0078D7")
            res["SelectionBrush"]          = hex_to_brush("#CCE8FF")
            res["SelectionBorderBrush"]    = hex_to_brush("#0078D7")
            res["SelectionTextBrush"]      = hex_to_brush("#000000")
            res["InactiveSelectionBrush"]  = hex_to_brush("#E0E0E0")

            res["CardBrush"]               = hex_to_brush("#FFFFFF")
            res["CardBorderBrush"]         = hex_to_brush("#DCDCDC")
            res["CardTextBrush"]           = hex_to_brush("#000000")
            res["CardSubTextBrush"]        = hex_to_brush("#666666")
            res["CardLabelBrush"]          = hex_to_brush("#888888")
            res["CardValueBrush"]          = hex_to_brush("#000000")
            res["CardAccentBrush"]         = hex_to_brush("#0078D7")

            try:
                res[SystemColors.HighlightBrushKey]                    = hex_to_brush("#CCE8FF")
                res[SystemColors.HighlightTextBrushKey]                = hex_to_brush("#000000")
                res[SystemColors.InactiveSelectionHighlightBrushKey]    = hex_to_brush("#E0E0E0")
                res[SystemColors.InactiveSelectionHighlightTextBrushKey]= hex_to_brush("#333333")
                res[SystemColors.ControlBrushKey]                      = hex_to_brush("#FFFFFF")
                res[SystemColors.WindowBrushKey]                       = hex_to_brush("#F3F3F3")
                res[SystemColors.WindowTextBrushKey]                   = hex_to_brush("#333333")
                res[SystemColors.ControlTextBrushKey]                  = hex_to_brush("#333333")
            except Exception:
                pass

    def on_drag_window(self, sender, args):
        if hasattr(args, "ClickCount") and args.ClickCount == 2:
            self.on_maximize_clicked(sender, args)
            return
        try:
            self.DragMove()
        except Exception:
            pass

    def on_maximize_clicked(self, sender=None, args=None):
        try:
            if self.WindowState == WindowState.Maximized:
                try:
                    self.MaxHeight = Double.PositiveInfinity
                    self.MaxWidth = Double.PositiveInfinity
                except Exception:
                    pass
                self.WindowState = WindowState.Normal
                if hasattr(self, "Btn_WinMaximize"):
                    self.Btn_WinMaximize.Content = "▢"
            else:
                try:
                    self.MaxHeight = SystemParameters.MaximizedPrimaryScreenHeight
                    self.MaxWidth = SystemParameters.MaximizedPrimaryScreenWidth
                except Exception:
                    pass
                self.WindowState = WindowState.Maximized
                if hasattr(self, "Btn_WinMaximize"):
                    self.Btn_WinMaximize.Content = "❐"
        except Exception:
            pass

    def on_toggle_left_pane_clicked(self, sender=None, args=None):
        self.view_model.IsLeftPaneCollapsed = not self.view_model.IsLeftPaneCollapsed
        col = getattr(self, "LeftPaneColumn", None)
        if col is None and hasattr(self, "FindName"):
            col = self.FindName("LeftPaneColumn")
        if col is not None:
            try:
                if self.view_model.IsLeftPaneCollapsed:
                    col.Width = GridLength(0.0)
                else:
                    col.Width = GridLength(310.0)
            except Exception:
                pass

    def on_tab_3d_studio_clicked(self, sender=None, args=None):
        self.view_model.ActiveWorkspaceTabIndex = 0
        if hasattr(self, "Studio3DPane"):
            self.Studio3DPane.Visibility = Visibility.Visible
        if hasattr(self, "ElementsGridPane"):
            self.ElementsGridPane.Visibility = Visibility.Collapsed
        try:
            accent_style = self.FindResource("AccentButtonStyle")
            default_style = getattr(self, "_default_btn_style", None)
            if hasattr(self, "Btn_Tab3DStudio") and accent_style:
                self.Btn_Tab3DStudio.Style = accent_style
            if hasattr(self, "Btn_TabElementsGrid"):
                self.Btn_TabElementsGrid.Style = default_style
        except Exception:
            pass
        if getattr(self.view_model, "IsPlanSliceViewActive", False):
            self.render_plan_slice_viewport()
        else:
            self.render_3d_viewport(fast_drag=False)

    def on_tab_elements_grid_clicked(self, sender=None, args=None):
        tab_3d_hidden = (
            not hasattr(self, "Btn_Tab3DStudio")
            or self.Btn_Tab3DStudio.Visibility == Visibility.Collapsed
        )
        if tab_3d_hidden and self.view_model.ActiveWorkspaceTabIndex == 1:
            self.on_tab_3d_studio_clicked(sender, args)
            return
        self.view_model.ActiveWorkspaceTabIndex = 1
        if hasattr(self, "Studio3DPane"):
            self.Studio3DPane.Visibility = Visibility.Collapsed
        if hasattr(self, "ElementsGridPane"):
            self.ElementsGridPane.Visibility = Visibility.Visible
        try:
            accent_style = self.FindResource("AccentButtonStyle")
            default_style = getattr(self, "_default_btn_style", None)
            if hasattr(self, "Btn_TabElementsGrid") and accent_style:
                self.Btn_TabElementsGrid.Style = accent_style
            if hasattr(self, "Btn_Tab3DStudio"):
                self.Btn_Tab3DStudio.Style = default_style
        except Exception:
            pass

    def on_launch_webgl_studio_clicked(self, sender=None, args=None):
        if StudioHttpServer is None:
            forms.alert("WebGL 3D Studio module is not available.", title="Module Missing")
            return
        if self.webgl_server is None:
            self.webgl_server = StudioHttpServer(
                state_provider_cb=self._provide_studio_state,
                command_handler_cb=self._handle_studio_command
            )
        url = self.webgl_server.get_url()
        if not url:
            url = self.webgl_server.start()
        self.webgl_server.open_in_browser()
        self.view_model.WebGLStatusText = "↗ WebGL Live"
        self.view_model.StatusMessage = "3D Studio running at {}".format(self.webgl_server.get_url())

    def _dispatch_ui_call(self, callback):
        """Executes callback safely on WPF UI thread if needed, returning its result."""
        if hasattr(self, "Dispatcher") and self.Dispatcher and hasattr(self.Dispatcher, "CheckAccess"):
            try:
                if not self.Dispatcher.CheckAccess():
                    res_box = [None]
                    err_box = [None]
                    def _invoke_wrapper():
                        try:
                            res_box[0] = callback()
                        except Exception as ex:
                            err_box[0] = ex
                    try:
                        from System import Action
                        self.Dispatcher.Invoke(Action(_invoke_wrapper))
                    except Exception:
                        self.Dispatcher.Invoke(_invoke_wrapper)
                    if err_box[0] is not None:
                        raise err_box[0]
                    return res_box[0]
            except Exception:
                pass
        return callback()

    def _pump_ui_messages(self):
        """Flushes pending WPF dispatcher frames so status updates render live during long operations."""
        if hasattr(self, "Dispatcher") and self.Dispatcher:
            try:
                from System.Windows.Threading import DispatcherPriority
                from System import Action
                self.Dispatcher.Invoke(DispatcherPriority.Background, Action(lambda: None))
            except Exception:
                pass

    def _provide_studio_state(self):
        def _get():
            return self.view_model.export_studio_state_dict(scan_points=self.last_scan_points)
        return self._dispatch_ui_call(_get)

    def _handle_studio_command(self, cmd_dict):
        def _execute():
            resp = self.view_model.apply_studio_command(cmd_dict)
            self.render_3d_viewport(fast_drag=False)
            revit_act = resp.get("revit_action")
            if revit_act in ("refit_regions", "toggle_preview", "bake", "show_revit_regions"):
                self.trigger_action(revit_act)
                resp["message"] = "Triggered {}".format(revit_act)
            return resp
        return self._dispatch_ui_call(_execute)

    def on_toggle_revit_preview_control_clicked(self, sender=None, args=None):
        self.trigger_action("toggle_revit_preview_control")

    def _dispose_revit_preview_control(self):
        """Safely disposes embedded Autodesk PreviewControl and collapses host container."""
        if hasattr(self, "revitPreviewHost"):
            try:
                self.revitPreviewHost.Child = None
            except Exception:
                pass
            try:
                self.revitPreviewHost.Visibility = Visibility.Collapsed
            except Exception:
                pass

        if self._revit_preview_ctrl is not None:
            try:
                self._revit_preview_ctrl.Dispose()
            except Exception:
                pass
            self._revit_preview_ctrl = None

        self.view_model.IsRevitPreviewControlActive = False

    def do_toggle_revit_preview_control(self, uidoc_live, doc_live):
        """Toggles native Revit 3D PreviewControl inside the workbench viewport."""
        if self.view_model.IsRevitPreviewControlActive or self._revit_preview_ctrl is not None:
            self._dispose_revit_preview_control()
            if self.view_model.Is3DViewerActive:
                if getattr(self.view_model, "IsPlanSliceViewActive", False):
                    if hasattr(self, "planSliceCanvas"):
                        self.planSliceCanvas.Visibility = Visibility.Visible
                    if hasattr(self, "pc3DCanvas"):
                        self.pc3DCanvas.Visibility = Visibility.Collapsed
                    if hasattr(self, "sliceImageControl"):
                        self.sliceImageControl.Visibility = Visibility.Collapsed
                    self.render_plan_slice_viewport()
                else:
                    if hasattr(self, "planSliceCanvas"):
                        self.planSliceCanvas.Visibility = Visibility.Collapsed
                    if hasattr(self, "pc3DCanvas"):
                        self.pc3DCanvas.Visibility = Visibility.Visible
                    if hasattr(self, "sliceImageControl"):
                        self.sliceImageControl.Visibility = Visibility.Collapsed
                    self.render_3d_viewport(fast_drag=False)
            else:
                if hasattr(self, "planSliceCanvas"):
                    self.planSliceCanvas.Visibility = Visibility.Collapsed
                if hasattr(self, "pc3DCanvas"):
                    self.pc3DCanvas.Visibility = Visibility.Collapsed
                if hasattr(self, "sliceImageControl"):
                    self.sliceImageControl.Visibility = Visibility.Visible
            self.view_model.StatusMessage = "Exited native Revit 3D PreviewControl."
            return

        if not HAS_PREVIEW_CONTROL or PreviewControl is None:
            self.view_model.StatusMessage = "PreviewControl API is not supported in this Revit environment."
            return

        if not doc_live:
            self.view_model.StatusMessage = "No active Revit document found."
            return

        target_view = None
        fallback_3d = None
        try:
            from Autodesk.Revit.DB import View3D
            for v in FilteredElementCollector(doc_live).OfClass(View3D):
                if not v.IsTemplate and not v.IsAssemblyView:
                    v_name = getattr(v, "Name", "")
                    if v_name == "ODI_Scan2BIM_Working3D":
                        target_view = v
                        break
                    if fallback_3d is None or v_name == "{3D}":
                        fallback_3d = v
        except Exception:
            pass

        if not target_view:
            zone_bounds = None
            if self.view_model.ScanZones:
                first_zone = self.view_model.SelectedScanZone or self.view_model.ScanZones[0]
                if first_zone and first_zone.Bounds:
                    zone_bounds = first_zone.Bounds
            if not zone_bounds:
                zone_bounds = getattr(self, "_last_extracted_bounds", None)
            if zone_bounds:
                try:
                    focus_working_zone_view(uidoc_live, doc_live, zone_bounds, use_dedicated_3d=True)
                    from Autodesk.Revit.DB import View3D
                    for v in FilteredElementCollector(doc_live).OfClass(View3D):
                        if not v.IsTemplate and not v.IsAssemblyView:
                            if getattr(v, "Name", "") == "ODI_Scan2BIM_Working3D":
                                target_view = v
                                break
                except Exception:
                    pass

        if not target_view and fallback_3d is not None:
            target_view = fallback_3d

        if not target_view or not hasattr(target_view, "Id"):
            active_v = getattr(doc_live, "ActiveView", None)
            if active_v and not getattr(active_v, "IsTemplate", False) and hasattr(active_v, "Id"):
                target_view = active_v

        if not target_view or not hasattr(target_view, "Id"):
            self.view_model.StatusMessage = "No suitable 3D view found for PreviewControl."
            return

        self._dispose_revit_preview_control()

        try:
            ctrl = PreviewControl(doc_live, target_view.Id)
            self._revit_preview_ctrl = ctrl
            if hasattr(self, "revitPreviewHost"):
                self.revitPreviewHost.Child = ctrl
                self.revitPreviewHost.Visibility = Visibility.Visible
            if hasattr(self, "planSliceCanvas"):
                self.planSliceCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "pc3DCanvas"):
                self.pc3DCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "sliceImageControl"):
                self.sliceImageControl.Visibility = Visibility.Collapsed

            self.view_model.IsRevitPreviewControlActive = True
            self.view_model.StatusMessage = "Active: Native Revit PreviewControl ({})".format(getattr(target_view, "Name", "3D"))
        except Exception as ex:
            self._dispose_revit_preview_control()
            self.view_model.StatusMessage = "Cannot initialize PreviewControl on view: {}".format(ex)

    def on_reset_z_clip_clicked(self, sender=None, args=None):
        self.view_model.reset_z_clip_to_scan_bounds()
        self.render_3d_viewport(fast_drag=False)

    def on_bulk_include_all_clicked(self, sender=None, args=None):
        for r in self.view_model.ClusterRegions:
            r.ActionMode = "Include"
        self.render_3d_viewport(fast_drag=False)

    def on_bulk_exclude_noise_clicked(self, sender=None, args=None):
        for r in self.view_model.ClusterRegions:
            cls_name = str(getattr(r, "Classification", "") or "")
            if "Equipment" in cls_name or "Clutter" in cls_name or r.ActionMode != "Include":
                r.ActionMode = "Exclude"
            else:
                r.ActionMode = "Include"
        self.render_3d_viewport(fast_drag=False)

    def on_close_clicked(self, sender, args):
        self.Close()

    def on_refresh_view_clicked(self, sender, args):
        self.trigger_action("refresh_view")

    def on_tree_selection_changed(self, sender, args):
        selected_node = args.NewValue
        self.view_model.SelectedNode = selected_node

    def on_select_all_clicked(self, sender, args):
        for cat in self.view_model.TreeCategories:
            cat.IsChecked = True
        self.view_model.update_summary_counts()

    def on_expand_all_clicked(self, sender, args):
        for cat in self.view_model.TreeCategories:
            cat.IsExpanded = True
            for ftype in cat.Children:
                ftype.IsExpanded = True

    def on_collapse_all_clicked(self, sender, args):
        for cat in self.view_model.TreeCategories:
            cat.IsExpanded = False
            for ftype in cat.Children:
                ftype.IsExpanded = False

    def on_grid_selection_changed(self, sender, args):
        if self.view_model.AutoZoomOnSelect and self.view_model.SelectedGridItem:
            self.trigger_action("zoom_candidate", item=self.view_model.SelectedGridItem)

    def on_scan_clicked(self, sender, args):
        self.view_model.IsBusy = True
        self.trigger_action("scan")

    def on_pick_wall_clicked(self, sender, args):
        self.view_model.IsBusy = True
        self.trigger_action("pick_wall")

    def on_pick_slab_clicked(self, sender, args):
        self.view_model.IsBusy = True
        self.trigger_action("pick_slab")

    def on_focus_zone_clicked(self, sender, args):
        self.trigger_action("focus_zone")

    def on_slice_down_clicked(self, sender, args):
        self.trigger_action("slice_down", direction=-1)

    def on_slice_up_clicked(self, sender, args):
        self.trigger_action("slice_up", direction=1)

    def on_save_zone_views_clicked(self, sender, args):
        self.trigger_action("save_zone_views")

    def on_toggle_noise_clicked(self, sender, args):
        self.trigger_action("toggle_noise")

    def on_preview_clicked(self, sender, args):
        self.trigger_action("toggle_preview")

    def on_clear_preview_clicked(self, sender, args):
        has_ds_preview = bool(
            getattr(self.preview_mgr, "preview_element_ids", None)
            or getattr(self.preview_mgr, "noise_preview_ids", None)
            or getattr(self.preview_mgr, "region_preview_ids", None)
            or getattr(self.preview_mgr, "is_isolated", False)
            or getattr(self.preview_mgr, "is_noise_active", False)
            or getattr(self.view_model, "IsRevitRegionsVisible", False)
        )
        if has_ds_preview:
            self.trigger_action("clear_preview")
        else:
            self.trigger_action("clear_preview_cage")

    def on_bake_clicked(self, sender, args):
        self.view_model.IsBusy = True
        self.trigger_action("bake")

    # ── 3D Orbit Viewer & Camera Callbacks ──
    def _is_marquee_active(self):
        try:
            if (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift:
                return True
        except Exception:
            pass
        mode = str(self.view_model.SelectedInteractionMode or "")
        return "Marquee" in mode

    def _is_drawbox_active(self):
        try:
            if (Keyboard.Modifiers & ModifierKeys.Alt) == ModifierKeys.Alt:
                return True
        except Exception:
            pass
        mode = str(self.view_model.SelectedInteractionMode or "")
        return "Draw Exclude Box" in mode or "Exclude Box" in mode

    def on_canvas_left_down(self, sender, e):
        pos = e.GetPosition(self.pc3DCanvas)
        self._last_mouse = (pos.X, pos.Y)
        self._drag_start_canvas = (pos.X, pos.Y)
        self._drag_rect_shape = None

        if self._is_drawbox_active():
            self._drag_mode = "draw_box"
        elif self._is_marquee_active():
            self._drag_mode = "marquee"
        else:
            self._drag_mode = "orbit"

        self.pc3DCanvas.CaptureMouse()

    def on_canvas_right_down(self, sender, e):
        self._drag_mode = "pan"
        pos = e.GetPosition(self.pc3DCanvas)
        self._last_mouse = (pos.X, pos.Y)
        self._drag_start_canvas = (pos.X, pos.Y)
        self.pc3DCanvas.CaptureMouse()

    def on_canvas_mouse_move(self, sender, e):
        pos = e.GetPosition(self.pc3DCanvas)
        if self._drag_mode in ("marquee", "draw_box") and self._drag_start_canvas:
            sx0, sy0 = self._drag_start_canvas
            sx1, sy1 = pos.X, pos.Y
            rx = min(sx0, sx1)
            ry = min(sy0, sy1)
            rw = abs(sx1 - sx0)
            rh = abs(sy1 - sy0)

            if self._drag_rect_shape is None:
                rect = WpfRect()
                if self._drag_mode == "marquee":
                    rect.Stroke = hex_to_brush("#06B6D4")
                    rect.Fill = hex_to_brush("#2006B6D4")
                else:
                    rect.Stroke = hex_to_brush("#EF4444")
                    rect.Fill = hex_to_brush("#20EF4444")
                rect.StrokeThickness = 1.5
                try:
                    dcol = DoubleCollection()
                    dcol.Add(4.0)
                    dcol.Add(2.0)
                    rect.StrokeDashArray = dcol
                except Exception:
                    pass
                self._drag_rect_shape = rect
                self.pc3DCanvas.Children.Add(rect)

            Canvas.SetLeft(self._drag_rect_shape, rx)
            Canvas.SetTop(self._drag_rect_shape, ry)
            self._drag_rect_shape.Width = max(1.0, rw)
            self._drag_rect_shape.Height = max(1.0, rh)
            return

        if self._drag_mode and self._last_mouse:
            dx = pos.X - self._last_mouse[0]
            dy = pos.Y - self._last_mouse[1]
            self._last_mouse = (pos.X, pos.Y)
            if self._drag_mode == "orbit":
                self.cam_yaw += dx * 0.01
                self.cam_pitch = max(-1.55, min(1.55, self.cam_pitch - dy * 0.01))
            elif self._drag_mode == "pan":
                self.cam_pan_x += dx
                self.cam_pan_y += dy
            self.render_3d_viewport(fast_drag=True)
            return

        if self._drag_mode is None:
            self._handle_canvas_hover(pos.X, pos.Y)

    def on_canvas_mouse_up(self, sender, e):
        if self._drag_rect_shape is not None:
            try:
                self.pc3DCanvas.Children.Remove(self._drag_rect_shape)
            except Exception:
                pass
            self._drag_rect_shape = None

        drag_mode = self._drag_mode
        start_pt = self._drag_start_canvas
        self._drag_mode = None
        self._last_mouse = None
        self._drag_start_canvas = None

        try:
            self.pc3DCanvas.ReleaseMouseCapture()
        except Exception:
            pass

        if not start_pt:
            self.render_3d_viewport(fast_drag=False)
            return

        pos = e.GetPosition(self.pc3DCanvas)
        dx = abs(pos.X - start_pt[0])
        dy = abs(pos.Y - start_pt[1])

        if drag_mode == "marquee" and (dx > 6 or dy > 6):
            mx0 = min(start_pt[0], pos.X)
            my0 = min(start_pt[1], pos.Y)
            mx1 = max(start_pt[0], pos.X)
            my1 = max(start_pt[1], pos.Y)
            self.view_model.apply_marquee_to_regions(self._rendered_region_boxes, (mx0, my0, mx1, my1), target_action="Toggle")
            self.render_3d_viewport(fast_drag=False)
        elif drag_mode == "draw_box" and (dx > 8 or dy > 8):
            sx0 = min(start_pt[0], pos.X)
            sy0 = min(start_pt[1], pos.Y)
            sx1 = max(start_pt[0], pos.X)
            sy1 = max(start_pt[1], pos.Y)

            z_min_clip = float(self.view_model.ZMinClipFt) if self.view_model.ZMinClipFt is not None else 0.0
            z_max_clip = float(self.view_model.ZMaxClipFt) if self.view_model.ZMaxClipFt is not None else 10.0
            if z_max_clip < z_min_clip:
                z_min_clip, z_max_clip = z_max_clip, z_min_clip
            z_mid = (z_min_clip + z_max_clip) / 2.0

            if self._viewport_transform:
                cx, cy, cz, scale, w, h, cos_y, sin_y, cos_p, sin_p = self._viewport_transform
            else:
                cx, cy, cz = 0.0, 0.0, 0.0
                scale = 10.0
                w, h = 400.0, 200.0
                cos_y = math.cos(self.cam_yaw)
                sin_y = math.sin(self.cam_yaw)
                cos_p = math.cos(self.cam_pitch)
                sin_p = math.sin(self.cam_pitch)

            def _unproject_to_z(sx, sy):
                x2 = (sx - (w / 2.0) - self.cam_pan_x) / max(0.001, scale)
                z2 = - (sy - (h / 2.0) - self.cam_pan_y) / max(0.001, scale)
                dz = z_mid - cz
                if abs(sin_p) > 0.15:
                    y1 = (z2 - dz * cos_p) / sin_p
                    x1_rot = x2
                    dx_w = x1_rot * cos_y + y1 * sin_y
                    dy_w = -x1_rot * sin_y + y1 * cos_y
                    return cx + dx_w, cy + dy_w
                else:
                    return cx + x2 * cos_y, cy + x2 * sin_y

            wx0, wy0 = _unproject_to_z(sx0, sy0)
            wx1, wy1 = _unproject_to_z(sx1, sy1)

            min_x = min(wx0, wx1)
            max_x = max(wx0, wx1)
            min_y = min(wy0, wy1)
            max_y = max(wy0, wy1)

            if max_x - min_x < 0.5:
                mid_x = (min_x + max_x) / 2.0
                min_x = mid_x - 0.25
                max_x = mid_x + 0.25
            if max_y - min_y < 0.5:
                mid_y = (min_y + max_y) / 2.0
                min_y = mid_y - 0.25
                max_y = mid_y + 0.25

            reg = self.view_model.add_custom_region([min_x, max_x, min_y, max_y, z_min_clip, z_max_clip], action="Exclude")
            self.view_model.StatusMessage = "Added exclusion region: {}.".format(reg.Name)
            self.render_3d_viewport(fast_drag=False)
        else:
            self.render_3d_viewport(fast_drag=False)

    def on_canvas_mouse_leave(self, sender, e):
        if not self._drag_mode:
            self._handle_canvas_hover(-9999, -9999)

    def _handle_canvas_hover(self, mx, my):
        """Hit-tests rendered wall lines and region bounding boxes to update HoverStatusText."""
        # 1. Test wall segments first (fine line threshold <= 6px)
        for entry in self._rendered_wall_segments:
            if not entry or len(entry) < 5:
                continue
            w_data, spx, spy, epx, epy = entry[0], entry[1], entry[2], entry[3], entry[4]
            dx = epx - spx
            dy = epy - spy
            l2 = dx * dx + dy * dy
            if l2 > 0:
                t = max(0.0, min(1.0, ((mx - spx) * dx + (my - spy) * dy) / l2))
                px = spx + t * dx
                py = spy + t * dy
                dist = math.hypot(mx - px, my - py)
                if dist <= 6.0:
                    w_name = w_data.get("name", "Wall")
                    w_thick = float(w_data.get("thickness_ft", 0.67))
                    w_len = float(w_data.get("length_ft", 0.0))
                    self.view_model.HoverStatusText = "Wall: {} | L: {:.1f}' | T: {:.2f}'".format(w_name, w_len, w_thick)
                    return

        # 2. Test region bounding boxes
        for entry in self._rendered_region_boxes:
            if not entry or len(entry) < 5:
                continue
            reg, rx0, ry0, rx1, ry1 = entry[0], entry[1], entry[2], entry[3], entry[4]
            if min(rx0, rx1) <= mx <= max(rx0, rx1) and min(ry0, ry1) <= my <= max(ry0, ry1):
                dim_str = str(getattr(reg, "DimensionsText", "") or "")
                self.view_model.HoverStatusText = "Region: {} [{}] | {} | Shift+Drag to Marquee".format(
                    reg.Name, reg.ActionMode, dim_str
                )
                return

        mode_str = str(self.view_model.SelectedInteractionMode or "")
        if "Marquee" in mode_str:
            self.view_model.HoverStatusText = "Marquee mode active: Shift+Drag across 3D view to select or toggle regions"
        elif "Exclude Box" in mode_str:
            self.view_model.HoverStatusText = "Exclude Box mode active: Alt+Drag across 3D view to create custom exclude box"
        else:
            self.view_model.HoverStatusText = "Hover region or wall to inspect | Shift+Drag: Marquee | Alt+Drag: Exclude Box"

    def on_canvas_wheel(self, sender, e):
        delta = e.Delta
        if delta > 0:
            self.cam_zoom = min(self.cam_zoom * 1.15, 20.0)
        else:
            self.cam_zoom = max(self.cam_zoom / 1.15, 0.05)
        self.render_3d_viewport(fast_drag=False)

    def on_canvas_size_changed(self, sender, e):
        self.render_3d_viewport(fast_drag=False)

    def on_toggle_viewer_mode_clicked(self, sender, args):
        if self.view_model.IsRevitPreviewControlActive:
            self._dispose_revit_preview_control()
        self.view_model.Is3DViewerActive = not self.view_model.Is3DViewerActive
        if self.view_model.Is3DViewerActive:
            if hasattr(self, "sliceImageControl"):
                self.sliceImageControl.Visibility = Visibility.Collapsed
            if self.view_model.IsPlanSliceViewActive:
                if hasattr(self, "planSliceCanvas"):
                    self.planSliceCanvas.Visibility = Visibility.Visible
                if hasattr(self, "pc3DCanvas"):
                    self.pc3DCanvas.Visibility = Visibility.Collapsed
                self.render_plan_slice_viewport()
            else:
                if hasattr(self, "planSliceCanvas"):
                    self.planSliceCanvas.Visibility = Visibility.Collapsed
                if hasattr(self, "pc3DCanvas"):
                    self.pc3DCanvas.Visibility = Visibility.Visible
                self.render_3d_viewport(fast_drag=False)
        else:
            if hasattr(self, "planSliceCanvas"):
                self.planSliceCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "pc3DCanvas"):
                self.pc3DCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "sliceImageControl"):
                self.sliceImageControl.Visibility = Visibility.Visible

    # ── v6 Plan-Cut Slice Inspector Handlers ──
    def on_toggle_plan_slice_view_clicked(self, sender=None, args=None):
        """Toggles between 2D Plan-Cut Slice Inspector and 3D Orbit View."""
        if self.view_model.IsRevitPreviewControlActive:
            self._dispose_revit_preview_control()
        self.view_model.IsPlanSliceViewActive = not self.view_model.IsPlanSliceViewActive
        if self.view_model.IsPlanSliceViewActive:
            if hasattr(self, "planSliceCanvas"):
                self.planSliceCanvas.Visibility = Visibility.Visible
            if hasattr(self, "pc3DCanvas"):
                self.pc3DCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "Orbit3DControlsPanel"):
                self.Orbit3DControlsPanel.Visibility = Visibility.Collapsed
            self.render_plan_slice_viewport()
        else:
            if hasattr(self, "planSliceCanvas"):
                self.planSliceCanvas.Visibility = Visibility.Collapsed
            if hasattr(self, "pc3DCanvas"):
                self.pc3DCanvas.Visibility = Visibility.Visible
            if hasattr(self, "Orbit3DControlsPanel"):
                self.Orbit3DControlsPanel.Visibility = Visibility.Visible
            self.render_3d_viewport(fast_drag=False)

    def on_prev_plan_slice_clicked(self, sender=None, args=None):
        """Steps to previous 1-inch MRI slice (or 2 ft horizontal plan slice fallback)."""
        if getattr(self.view_model, "MriSliceMaxIndex", 0) > 0:
            slices = self.view_model.get_active_mri_slices()
            curr_idx = int(self.view_model.MriSliceIndex)
            target = curr_idx - 1
            while target >= 0 and int((slices[target] or {}).get("point_count", 0) or 0) <= 0:
                target -= 1
            self.view_model.MriSliceIndex = target if target >= 0 else max(0, curr_idx - 1)
            return

        slices = list(self.view_model.PlanSlices or [])
        if not slices:
            return
        curr = self.view_model.SelectedPlanSlice
        curr_idx = slices.index(curr) if curr in slices else 0
        new_idx = max(0, curr_idx - 1)
        self.view_model.SelectedPlanSlice = slices[new_idx]

    def on_next_plan_slice_clicked(self, sender=None, args=None):
        """Steps to next 1-inch MRI slice (or 2 ft horizontal plan slice fallback)."""
        if getattr(self.view_model, "MriSliceMaxIndex", 0) > 0:
            slices = self.view_model.get_active_mri_slices()
            max_idx = len(slices) - 1
            curr_idx = int(self.view_model.MriSliceIndex)
            target = curr_idx + 1
            while target <= max_idx and int((slices[target] or {}).get("point_count", 0) or 0) <= 0:
                target += 1
            self.view_model.MriSliceIndex = target if target <= max_idx else min(max_idx, curr_idx + 1)
            return

        slices = list(self.view_model.PlanSlices or [])
        if not slices:
            return
        curr = self.view_model.SelectedPlanSlice
        curr_idx = slices.index(curr) if curr in slices else 0
        new_idx = min(len(slices) - 1, curr_idx + 1)
        self.view_model.SelectedPlanSlice = slices[new_idx]

    def on_sync_slice_to_revit_clicked(self, sender=None, args=None):
        """Triggers modeless sync of working 3D view section box to selected slice."""
        self.trigger_action("sync_slice_to_revit")

    def do_sync_slice_to_revit(self, uidoc_live, doc_live):
        """Crops Revit working 3D view section box to the selected 2 ft plan-cut slice."""
        sel_slice = self.view_model.SelectedPlanSlice
        if not sel_slice:
            self.view_model.StatusMessage = "No plan slice selected to sync to Revit view."
            return

        bounds_xy = None
        if self.view_model.ScanZones and len(self.view_model.ScanZones) > 0:
            zb = self.view_model.ScanZones[0].Bounds
            if zb and len(zb) >= 4:
                bounds_xy = (zb[0], zb[1], zb[2], zb[3])
        if not bounds_xy and self.last_scan_points:
            xs = [p[0] for p in self.last_scan_points]
            ys = [p[1] for p in self.last_scan_points]
            bounds_xy = (min(xs), max(xs), min(ys), max(ys))
        if not bounds_xy:
            bounds_xy = (-20.0, 20.0, -20.0, 20.0)

        z0 = float(sel_slice.ZMinFt)
        z1 = float(sel_slice.ZMaxFt)
        bounds = (bounds_xy[0], bounds_xy[1], bounds_xy[2], bounds_xy[3], z0, z1)

        focus_working_zone_view(uidoc_live, doc_live, bounds, use_dedicated_3d=True)
        self.view_model.ActiveViewSummary = "View Synced: {} (Z: {:+.1f}' to {:+.1f}')".format(sel_slice.Name, z0, z1)
        self.view_model.StatusMessage = "Synced working 3D view section box to {}.".format(sel_slice.Name)

    # ── Plan-Cut Canvas Pan, Zoom & Mask Brush Mouse Event Handlers ──
    def _plan_screen_to_world(self, sx, sy):
        vt = getattr(self, "_plan_viewport_transform", None)
        if not vt or vt.get("scale", 0.0) <= 1e-9:
            return float(sx), float(sy)
        w = vt["w"]
        h = vt["h"]
        cx = vt["cx"]
        cy = vt["cy"]
        scale = vt["scale"]
        wx = cx + (float(sx) - (w * 0.5) - self.plan_pan_x) / scale
        wy = cy - (float(sy) - (h * 0.5) - self.plan_pan_y) / scale
        return wx, wy

    def on_plan_canvas_left_down(self, sender, e):
        if not getattr(self.view_model, "IsMaskPaintMode", False):
            return
        self._plan_mask_drag_active = True
        try:
            if hasattr(self.planSliceCanvas, "CaptureMouse"):
                self.planSliceCanvas.CaptureMouse()
            pos = e.GetPosition(self.planSliceCanvas)
            self._plan_mask_start = pos
            self._plan_mask_current = pos
            self.render_plan_slice_viewport()
        except Exception:
            self._plan_mask_drag_active = False
            self._plan_mask_start = None
            self._plan_mask_current = None

    def on_plan_canvas_right_down(self, sender, e):
        self._plan_drag_active = True
        try:
            if hasattr(self.planSliceCanvas, "CaptureMouse"):
                self.planSliceCanvas.CaptureMouse()
            self._plan_last_mouse = e.GetPosition(self.planSliceCanvas)
        except Exception:
            self._plan_last_mouse = None

    def on_plan_canvas_mouse_move(self, sender, e):
        if self._plan_mask_drag_active and self._plan_mask_start:
            try:
                self._plan_mask_current = e.GetPosition(self.planSliceCanvas)
                self.render_plan_slice_viewport()
            except Exception:
                pass
            return
        if self._plan_drag_active and self._plan_last_mouse:
            try:
                pos = e.GetPosition(self.planSliceCanvas)
                dx = pos.X - self._plan_last_mouse.X
                dy = pos.Y - self._plan_last_mouse.Y
                self.plan_pan_x += dx
                self.plan_pan_y += dy
                self._plan_last_mouse = pos
                self.render_plan_slice_viewport()
            except Exception:
                pass

    def on_plan_canvas_left_up(self, sender, e):
        if not self._plan_mask_drag_active:
            return
        start_pos = self._plan_mask_start
        try:
            end_pos = e.GetPosition(self.planSliceCanvas)
        except Exception:
            end_pos = self._plan_mask_current
        self._plan_mask_drag_active = False
        self._plan_mask_start = None
        self._plan_mask_current = None
        try:
            if hasattr(self.planSliceCanvas, "ReleaseMouseCapture"):
                self.planSliceCanvas.ReleaseMouseCapture()
        except Exception:
            pass

        if start_pos and end_pos:
            sx0, sy0 = float(start_pos.X), float(start_pos.Y)
            sx1, sy1 = float(end_pos.X), float(end_pos.Y)
            if abs(sx1 - sx0) >= 2.0 or abs(sy1 - sy0) >= 2.0:
                wx0, wy0 = self._plan_screen_to_world(sx0, sy0)
                wx1, wy1 = self._plan_screen_to_world(sx1, sy1)
                if hasattr(self.view_model, "add_mask_rect"):
                    self.view_model.add_mask_rect(min(wx0, wx1), max(wx0, wx1), min(wy0, wy1), max(wy0, wy1))
                    self.view_model.StatusMessage = "Added clutter mask zone (%s)." % self.view_model.MaskCountText
        self.render_plan_slice_viewport()

    def on_plan_canvas_right_up(self, sender, e):
        self._plan_drag_active = False
        self._plan_last_mouse = None
        try:
            if hasattr(self.planSliceCanvas, "ReleaseMouseCapture"):
                self.planSliceCanvas.ReleaseMouseCapture()
        except Exception:
            pass

    def on_plan_canvas_wheel(self, sender, e):
        delta = e.Delta
        if delta > 0:
            self.plan_zoom = min(self.plan_zoom * 1.15, 20.0)
        else:
            self.plan_zoom = max(self.plan_zoom / 1.15, 0.05)
        self.render_plan_slice_viewport()

    def on_plan_canvas_size_changed(self, sender, e):
        self.render_plan_slice_viewport()

    def on_plan_canvas_mouse_leave(self, sender, e):
        if self._plan_drag_active or self._plan_mask_drag_active:
            self._plan_drag_active = False
            self._plan_last_mouse = None
            self._plan_mask_drag_active = False
            self._plan_mask_start = None
            self._plan_mask_current = None
            try:
                if hasattr(self.planSliceCanvas, "ReleaseMouseCapture"):
                    self.planSliceCanvas.ReleaseMouseCapture()
            except Exception:
                pass
            self.render_plan_slice_viewport()

    def render_plan_slice_viewport(self):
        """
        Renders 2D plan-cut / MRI 1-inch slice data on planSliceCanvas:
        - 10 ft reference grid lines
        - Layer 1 (ShowMriImage): Orthographic PNG MRI density image aligned to grid_meta
        - Legacy 2D slice points, wall lines, closed loops, equipment (when MriAxis == 'Z')
        - Layer 2 (ShowSliceLines): Per-slice continuous segments (#06B6D4) and paired faces (#F97316)
        - Layer 3 (ShowAveragedVectors & MriAxis == 'Z'): Stacked & averaged PreviewLines (#3B82F6/#F59E0B/#10B981/#8B5CF6)
        """
        if not hasattr(self, "planSliceCanvas") or not hasattr(self.planSliceCanvas, "Children"):
            return

        try:
            self.planSliceCanvas.Children.Clear()
        except Exception:
            return

        sel_slice = self.view_model.SelectedPlanSlice
        preview_lines = getattr(self.view_model, "PreviewLines", None) or []
        active_slice = None
        grid_meta = {}
        if hasattr(self.view_model, "get_active_mri_slice"):
            active_slice, grid_meta = self.view_model.get_active_mri_slice()
        if isinstance(active_slice, dict):
            slice_gm = active_slice.get("grid_meta") or active_slice.get("gpu_grid_meta")
            if isinstance(slice_gm, dict) and slice_gm:
                grid_meta = slice_gm
        if not (isinstance(grid_meta, dict) and grid_meta):
            sm = getattr(self.view_model, "_slice_manifest", None)
            if isinstance(sm, dict):
                grid_meta = sm.get("grid_meta") or {}

        mri_axis = str(getattr(self.view_model, "MriAxis", "Z") or "Z").upper()
        show_mri = bool(getattr(self.view_model, "ShowMriImage", True))
        show_slice_lines = bool(getattr(self.view_model, "ShowSliceLines", True))
        show_avg_vectors = bool(getattr(self.view_model, "ShowAveragedVectors", True))

        if not sel_slice and not preview_lines and not active_slice:
            tb = TextBlock()
            tb.Text = "Run 'Scan Active View' to inspect 1-inch MRI Z/X/Y slices & cut-plane preview."
            tb.Foreground = hex_to_brush("#9CA3AF")
            tb.FontSize = 12.0
            tb.FontWeight = FontWeights.SemiBold
            Canvas.SetLeft(tb, 24)
            Canvas.SetTop(tb, 24)
            self.planSliceCanvas.Children.Add(tb)
            return

        w = float(self.planSliceCanvas.ActualWidth) if hasattr(self.planSliceCanvas, "ActualWidth") and self.planSliceCanvas.ActualWidth > 10 else 400.0
        h = float(self.planSliceCanvas.ActualHeight) if hasattr(self.planSliceCanvas, "ActualHeight") and self.planSliceCanvas.ActualHeight > 10 else 300.0

        has_mri_slice = isinstance(active_slice, dict)
        slice_data = getattr(sel_slice, "SliceData", {}) or {}
        if not has_mri_slice and mri_axis == "Z":
            points_2d = slice_data.get("points_2d", [])
            wall_lines = slice_data.get("wall_lines", [])
            loops = slice_data.get("loops", [])
            equipment = slice_data.get("equipment", [])
        else:
            points_2d = []
            wall_lines = []
            loops = []
            equipment = []

        # Gather bounds across all visible geometry
        all_x, all_y = [], []

        gm_ox = gm_oy = gm_ppf = gm_w = gm_h = 0.0
        has_grid_bounds = False
        if isinstance(grid_meta, dict) and grid_meta:
            try:
                gm_ox = float(grid_meta.get("origin_x", grid_meta.get("origin_u", 0.0)) or 0.0)
                gm_oy = float(grid_meta.get("origin_y", grid_meta.get("origin_v", 0.0)) or 0.0)
                gm_ppf = float(grid_meta.get("px_per_ft", 0.0) or 0.0)
                gm_w = float(grid_meta.get("width", 0.0) or 0.0)
                gm_h = float(grid_meta.get("height", 0.0) or 0.0)
                if gm_ppf > 0.0 and gm_w > 0.0 and gm_h > 0.0:
                    has_grid_bounds = True
                    all_x.extend([gm_ox, gm_ox + gm_w / gm_ppf])
                    all_y.extend([gm_oy, gm_oy + gm_h / gm_ppf])
            except (ValueError, TypeError):
                has_grid_bounds = False

        active_overlays = (active_slice.get("overlays") or {}) if has_mri_slice else {}
        slice_segments = active_overlays.get("segments") or []
        slice_paired = active_overlays.get("paired") or []
        for seg in slice_segments:
            sp = seg.get("start")
            ep = seg.get("end")
            if sp and len(sp) >= 2 and ep and len(ep) >= 2:
                all_x.extend([float(sp[0]), float(ep[0])])
                all_y.extend([float(sp[1]), float(ep[1])])
        for p_seg in slice_paired:
            sp = p_seg.get("start")
            ep = p_seg.get("end")
            if sp and len(sp) >= 2 and ep and len(ep) >= 2:
                all_x.extend([float(sp[0]), float(ep[0])])
                all_y.extend([float(sp[1]), float(ep[1])])

        if mri_axis == "Z":
            if not has_mri_slice:
                for pt in points_2d:
                    all_x.append(float(pt[0]))
                    all_y.append(float(pt[1]))
                for wl in wall_lines:
                    sp = wl.get("start", [0, 0])
                    ep = wl.get("end", [0, 0])
                    all_x.extend([float(sp[0]), float(ep[0])])
                    all_y.extend([float(sp[1]), float(ep[1])])
                for lp in loops:
                    for vx in lp.get("vertices", []):
                        all_x.append(float(vx[0]))
                        all_y.append(float(vx[1]))
                for eq in equipment:
                    b = eq.get("bounds", [])
                    if len(b) >= 4:
                        all_x.extend([float(b[0]), float(b[1])])
                        all_y.extend([float(b[2]), float(b[3])])
            for p in preview_lines:
                raw = p.RawDict if hasattr(p, "RawDict") else getattr(p, "_raw", {})
                sp = raw.get("start_point") or raw.get("start")
                ep = raw.get("end_point") or raw.get("end")
                if sp and len(sp) >= 2 and ep and len(ep) >= 2:
                    all_x.extend([float(sp[0]), float(ep[0])])
                    all_y.extend([float(sp[1]), float(ep[1])])

        if all_x and all_y:
            min_x, max_x = min(all_x), max(all_x)
            min_y, max_y = min(all_y), max(all_y)
        else:
            min_x, max_x = -20.0, 20.0
            min_y, max_y = -20.0, 20.0

        span_x = max(max_x - min_x, 2.0)
        span_y = max(max_y - min_y, 2.0)
        cx = (min_x + max_x) * 0.5
        cy = (min_y + max_y) * 0.5
        max_span = max(span_x, span_y, 5.0)
        scale = (min(w, h) * 0.80 * self.plan_zoom) / max_span
        self._plan_viewport_transform = {
            "w": w,
            "h": h,
            "cx": cx,
            "cy": cy,
            "scale": scale
        }

        def _to_screen(wx, wy):
            sx = (w * 0.5) + self.plan_pan_x + (float(wx) - cx) * scale
            sy = (h * 0.5) + self.plan_pan_y - (float(wy) - cy) * scale
            return sx, sy

        # 1. Subtle 10 ft reference grid lines
        grid_step = 10.0
        g_min_x = math.floor((min_x - 10.0) / grid_step) * grid_step
        g_max_x = math.ceil((max_x + 10.0) / grid_step) * grid_step
        g_min_y = math.floor((min_y - 10.0) / grid_step) * grid_step
        g_max_y = math.ceil((max_y + 10.0) / grid_step) * grid_step

        grid_brush = hex_to_brush("#374151")
        grid_lbl_brush = hex_to_brush("#6B7280")

        # Vertical grid lines (constant X/U)
        gx = g_min_x
        while gx <= g_max_x + 0.1:
            sx0, sy0 = _to_screen(gx, g_min_y)
            sx1, sy1 = _to_screen(gx, g_max_y)
            g_line = WpfLine()
            g_line.X1, g_line.Y1 = sx0, sy0
            g_line.X2, g_line.Y2 = sx1, sy1
            g_line.Stroke = grid_brush
            g_line.StrokeThickness = 0.8
            self.planSliceCanvas.Children.Add(g_line)

            tb_g = TextBlock()
            tb_g.Text = "{:.0f}'".format(gx)
            tb_g.Foreground = grid_lbl_brush
            tb_g.FontSize = 8.0
            Canvas.SetLeft(tb_g, sx0 + 2)
            Canvas.SetTop(tb_g, max(2.0, min(h - 16.0, sy0 - 12.0)))
            self.planSliceCanvas.Children.Add(tb_g)
            gx += grid_step

        # Horizontal grid lines (constant Y/Z)
        gy = g_min_y
        while gy <= g_max_y + 0.1:
            sx0, sy0 = _to_screen(g_min_x, gy)
            sx1, sy1 = _to_screen(g_max_x, gy)
            g_line = WpfLine()
            g_line.X1, g_line.Y1 = sx0, sy0
            g_line.X2, g_line.Y2 = sx1, sy1
            g_line.Stroke = grid_brush
            g_line.StrokeThickness = 0.8
            self.planSliceCanvas.Children.Add(g_line)

            tb_g = TextBlock()
            tb_g.Text = "{:.0f}'".format(gy)
            tb_g.Foreground = grid_lbl_brush
            tb_g.FontSize = 8.0
            Canvas.SetLeft(tb_g, max(2.0, min(w - 24.0, sx0 + 2)))
            Canvas.SetTop(tb_g, sy0 + 2)
            self.planSliceCanvas.Children.Add(tb_g)
            gy += grid_step

        # Layer 1 (ShowMriImage): Orthographic 1-inch MRI PNG aligned to grid_meta (cached for zero-lag scrubbing)
        # PNG row 0 corresponds to min_y (origin_y/origin_v) in slicer_2d, whereas WPF Canvas Y increases downward,
        # so flip vertically with ScaleTransform(1, -1) around center to match pixel_to_world_2d exactly.
        if show_mri and has_mri_slice and has_grid_bounds:
            png_path = active_slice.get("png_path")
            if png_path:
                try:
                    cache = getattr(self, "_mri_bitmap_cache", None)
                    if cache is None:
                        cache = {}
                        self._mri_bitmap_cache = cache
                    bmp = cache.get(png_path)
                    if bmp is None and os.path.exists(png_path):
                        bmp = BitmapImage()
                        bmp.BeginInit()
                        bmp.CacheOption = BitmapCacheOption.OnLoad
                        bmp.UriSource = Uri(os.path.abspath(png_path), UriKind.Absolute)
                        bmp.EndInit()
                        if hasattr(bmp, "Freeze"):
                            bmp.Freeze()
                        cache[png_path] = bmp

                    if bmp is not None:
                        x_min_w = gm_ox
                        x_max_w = gm_ox + (gm_w / gm_ppf)
                        y_min_w = gm_oy
                        y_max_w = gm_oy + (gm_h / gm_ppf)
                        sx_left, sy_top = _to_screen(x_min_w, y_max_w)
                        sx_right, sy_bottom = _to_screen(x_max_w, y_min_w)

                        img = WpfImage()
                        img.Source = bmp
                        img.Stretch = Stretch.Fill
                        img.Opacity = 0.85
                        img.Width = max(1.0, sx_right - sx_left)
                        img.Height = max(1.0, sy_bottom - sy_top)
                        is_top_down = bool(active_slice.get("y_top_down", False))
                        if not is_top_down:
                            img.RenderTransformOrigin = WpfPoint(0.5, 0.5)
                            img.RenderTransform = ScaleTransform(1.0, -1.0)
                        Canvas.SetLeft(img, sx_left)
                        Canvas.SetTop(img, sy_top)
                        self.planSliceCanvas.Children.Add(img)
                except Exception:
                    pass

        # 2. Draw legacy v6 2D slice points, loops, wall lines, equipment ONLY when no v7 MRI slice exists
        if not has_mri_slice and mri_axis == "Z":
            planar_brush = hex_to_brush("#10B981")
            clutter_brush = hex_to_brush("#EF4444")
            for pt in points_2d[:900]:
                px, py = float(pt[0]), float(pt[1])
                is_planar = bool(pt[2]) if len(pt) >= 3 else True
                sx, sy = _to_screen(px, py)
                if -10 <= sx <= w + 10 and -10 <= sy <= h + 10:
                    rect = WpfRect()
                    rect.Width = 2.5
                    rect.Height = 2.5
                    rect.Fill = planar_brush if is_planar else clutter_brush
                    Canvas.SetLeft(rect, sx - 1.25)
                    Canvas.SetTop(rect, sy - 1.25)
                    self.planSliceCanvas.Children.Add(rect)

            # 3. Draw Closed Loops
            sel_loop = self.view_model.SelectedClosedLoop
            sel_loop_id = str(getattr(sel_loop, "LoopId", "") or getattr(sel_loop, "Name", "") or "")

            for lp in loops:
                lp_id = str(lp.get("loop_id", "") or lp.get("name", "") or "")
                is_sel = bool(sel_loop_id and lp_id and (lp_id == sel_loop_id or lp.get("name") == sel_loop_id))
                loop_brush = hex_to_brush("#F59E0B") if is_sel else hex_to_brush("#06B6D4")
                thick = 3.0 if is_sel else 2.0

                verts = lp.get("vertices", [])
                n_v = len(verts)
                if n_v >= 3:
                    proj_v = [_to_screen(v[0], v[1]) for v in verts]
                    for i in range(n_v):
                        p1, p2 = proj_v[i], proj_v[(i + 1) % n_v]
                        edge = WpfLine()
                        edge.X1, edge.Y1 = p1[0], p1[1]
                        edge.X2, edge.Y2 = p2[0], p2[1]
                        edge.Stroke = loop_brush
                        edge.StrokeThickness = thick
                        self.planSliceCanvas.Children.Add(edge)

                # Centroid '+' marker and text label
                lp_center = lp.get("center")
                if not lp_center and verts:
                    lp_center = [sum(v[0] for v in verts) / float(n_v), sum(v[1] for v in verts) / float(n_v)]
                if lp_center:
                    scx, scy = _to_screen(lp_center[0], lp_center[1])
                    plus_h = WpfLine()
                    plus_h.X1, plus_h.Y1 = scx - 5, scy
                    plus_h.X2, plus_h.Y2 = scx + 5, scy
                    plus_h.Stroke = loop_brush
                    plus_h.StrokeThickness = 2.0
                    self.planSliceCanvas.Children.Add(plus_h)

                    plus_v = WpfLine()
                    plus_v.X1, plus_v.Y1 = scx, scy - 5
                    plus_v.X2, plus_v.Y2 = scx, scy + 5
                    plus_v.Stroke = loop_brush
                    plus_v.StrokeThickness = 2.0
                    self.planSliceCanvas.Children.Add(plus_v)

                    lp_area = float(lp.get("area_sq_ft", 0.0))
                    lp_name = lp.get("name", "Loop")
                    tb_lp = TextBlock()
                    tb_lp.Text = "{} ({:.0f} sq ft) @ ({:.1f}', {:.1f}')".format(
                        lp_name, lp_area, lp_center[0], lp_center[1]
                    )
                    tb_lp.Foreground = loop_brush
                    tb_lp.FontSize = 9.5
                    tb_lp.FontWeight = FontWeights.Bold if is_sel else FontWeights.Normal
                    Canvas.SetLeft(tb_lp, scx + 7)
                    Canvas.SetTop(tb_lp, scy - 7)
                    self.planSliceCanvas.Children.Add(tb_lp)

            # 4. Draw Wall Lines
            paired_brush = hex_to_brush("#F97316")
            single_brush = hex_to_brush("#3B82F6")
            for wl in wall_lines:
                sp = wl.get("start", [0, 0])
                ep = wl.get("end", [0, 0])
                is_paired = bool(wl.get("is_paired", False))
                w_brush = paired_brush if is_paired else single_brush
                sx0, sy0 = _to_screen(sp[0], sp[1])
                sx1, sy1 = _to_screen(ep[0], ep[1])

                line = WpfLine()
                line.X1, line.Y1 = sx0, sy0
                line.X2, line.Y2 = sx1, sy1
                line.Stroke = w_brush
                line.StrokeThickness = 2.5
                self.planSliceCanvas.Children.Add(line)

                # Midpoint length tag
                l_val = float(wl.get("length_ft", wl.get("length", 0.0)))
                if l_val > 0.5:
                    mx = (sx0 + sx1) * 0.5
                    my = (sy0 + sy1) * 0.5
                    tb_w = TextBlock()
                    tb_w.Text = "{:.1f}'".format(l_val)
                    tb_w.Foreground = w_brush
                    tb_w.FontSize = 8.5
                    tb_w.FontWeight = FontWeights.SemiBold
                    Canvas.SetLeft(tb_w, mx + 3)
                    Canvas.SetTop(tb_w, my - 6)
                    self.planSliceCanvas.Children.Add(tb_w)

            # 5. Draw Equipment Footprints
            equip_brush = hex_to_brush("#A855F7")
            for eq in equipment:
                b = eq.get("bounds", [])
                cx, cy = 0.0, 0.0
                if len(b) >= 4:
                    bx0, bx1, by0, by1 = b[0], b[1], b[2], b[3]
                    cx = (bx0 + bx1) * 0.5
                    cy = (by0 + by1) * 0.5
                    sx0, sy0 = _to_screen(bx0, by1)
                    sx1, sy1 = _to_screen(bx1, by0)
                    box_w = abs(sx1 - sx0)
                    box_h = abs(sy1 - sy0)
                    if box_w >= 2 and box_h >= 2:
                        rect = WpfRect()
                        rect.Width = box_w
                        rect.Height = box_h
                        rect.Stroke = equip_brush
                        rect.StrokeThickness = 1.5
                        Canvas.SetLeft(rect, min(sx0, sx1))
                        Canvas.SetTop(rect, min(sy0, sy1))
                        self.planSliceCanvas.Children.Add(rect)
                elif eq.get("center"):
                    cx, cy = eq["center"][0], eq["center"][1]
                    scx, scy = _to_screen(cx, cy)
                    rect = WpfRect()
                    rect.Width = 10.0
                    rect.Height = 10.0
                    rect.Stroke = equip_brush
                    rect.StrokeThickness = 1.5
                    Canvas.SetLeft(rect, scx - 5.0)
                    Canvas.SetTop(rect, scy - 5.0)
                    self.planSliceCanvas.Children.Add(rect)

                eq_name = eq.get("name", "Equip")
                scx, scy = _to_screen(cx, cy)
                tb_eq = TextBlock()
                tb_eq.Text = "{} ({:.1f}, {:.1f})".format(eq_name, cx, cy)
                tb_eq.Foreground = equip_brush
                tb_eq.FontSize = 8.5
                Canvas.SetLeft(tb_eq, scx + 3)
                Canvas.SetTop(tb_eq, scy + 3)
                self.planSliceCanvas.Children.Add(tb_eq)

        # Layer 2 (ShowSliceLines): Continuous 1-inch slice wall faces & paired overlays
        if show_slice_lines and isinstance(active_slice, dict):
            seg_brush = hex_to_brush("#06B6D4")
            for seg in slice_segments:
                sp = seg.get("start")
                ep = seg.get("end")
                if not sp or not ep or len(sp) < 2 or len(ep) < 2:
                    continue
                sx0, sy0 = _to_screen(sp[0], sp[1])
                sx1, sy1 = _to_screen(ep[0], ep[1])
                line = WpfLine()
                line.X1, line.Y1 = sx0, sy0
                line.X2, line.Y2 = sx1, sy1
                line.Stroke = seg_brush
                line.StrokeThickness = 1.5
                self.planSliceCanvas.Children.Add(line)

            paired_overlay_brush = hex_to_brush("#F97316")
            for p_seg in slice_paired:
                sp = p_seg.get("start")
                ep = p_seg.get("end")
                if not sp or not ep or len(sp) < 2 or len(ep) < 2:
                    continue
                sx0, sy0 = _to_screen(sp[0], sp[1])
                sx1, sy1 = _to_screen(ep[0], ep[1])
                line = WpfLine()
                line.X1, line.Y1 = sx0, sy0
                line.X2, line.Y2 = sx1, sy1
                line.Stroke = paired_overlay_brush
                line.StrokeThickness = 2.0
                self.planSliceCanvas.Children.Add(line)

        # Layer 3 (ShowAveragedVectors and MriAxis == "Z"): Bold stacked & averaged PreviewLines
        if show_avg_vectors and mri_axis == "Z":
            layer_color_hex = {
                "Preview_Walls": "#3B82F6",          # blue
                "Preview_Openings": "#F59E0B",       # amber dashed
                "Preview_Ducts": "#10B981",          # emerald
                "Preview_Ceiling_Bounds": "#8B5CF6"  # purple
            }
            for p in preview_lines:
                raw = p.RawDict if hasattr(p, "RawDict") else getattr(p, "_raw", {})
                sp = raw.get("start_point") or raw.get("start")
                ep = raw.get("end_point") or raw.get("end")
                if not sp or not ep or len(sp) < 2 or len(ep) < 2:
                    continue

                layer = getattr(p, "LayerCategory", "Preview_Walls")
                hex_col = layer_color_hex.get(layer, "#3B82F6")
                is_approved = getattr(p, "IsApproved", True)
                persistence = float(getattr(p, "PersistencePct", 100.0) or 0.0)

                sx0, sy0 = _to_screen(sp[0], sp[1])
                sx1, sy1 = _to_screen(ep[0], ep[1])

                line = WpfLine()
                line.X1, line.Y1 = sx0, sy0
                line.X2, line.Y2 = sx1, sy1
                line.Stroke = hex_to_brush(hex_col)
                line.StrokeThickness = 2.8

                if not is_approved:
                    line.Opacity = 0.25
                else:
                    line.Opacity = 1.0

                # Dashed stroke for openings or low confidence (< 65%)
                if layer == "Preview_Openings" or persistence < 65.0:
                    try:
                        d_coll = DoubleCollection()
                        if persistence < 65.0:
                            d_coll.Add(2.0)
                            d_coll.Add(2.0)
                        else:
                            d_coll.Add(4.0)
                            d_coll.Add(2.0)
                        line.StrokeDashArray = d_coll
                    except Exception:
                        pass

                self.planSliceCanvas.Children.Add(line)

        # Layer 4 (v7.3 Interactive Mask Brush): Paint committed & live drag mask rectangles
        mask_rects = getattr(self.view_model, "_mask_rects", None) or []
        if mask_rects:
            mask_fill = hex_to_brush("#44EF4444")
            mask_stroke = hex_to_brush("#EF4444")
            for mr in mask_rects:
                if not mr or len(mr) < 4:
                    continue
                sx0, sy0 = _to_screen(mr[0], mr[3])
                sx1, sy1 = _to_screen(mr[1], mr[2])
                m_rect = WpfRect()
                m_rect.Width = max(2.0, abs(sx1 - sx0))
                m_rect.Height = max(2.0, abs(sy1 - sy0))
                m_rect.Fill = mask_fill
                m_rect.Stroke = mask_stroke
                m_rect.StrokeThickness = 1.5
                Canvas.SetLeft(m_rect, min(sx0, sx1))
                Canvas.SetTop(m_rect, min(sy0, sy1))
                self.planSliceCanvas.Children.Add(m_rect)

        if getattr(self, "_plan_mask_drag_active", False) and self._plan_mask_start and self._plan_mask_current:
            rx0 = min(float(self._plan_mask_start.X), float(self._plan_mask_current.X))
            rx1 = max(float(self._plan_mask_start.X), float(self._plan_mask_current.X))
            ry0 = min(float(self._plan_mask_start.Y), float(self._plan_mask_current.Y))
            ry1 = max(float(self._plan_mask_start.Y), float(self._plan_mask_current.Y))
            live_rect = WpfRect()
            live_rect.Width = max(2.0, rx1 - rx0)
            live_rect.Height = max(2.0, ry1 - ry0)
            live_rect.Fill = hex_to_brush("#44EF4444")
            live_rect.Stroke = hex_to_brush("#EF4444")
            live_rect.StrokeThickness = 1.5
            Canvas.SetLeft(live_rect, rx0)
            Canvas.SetTop(live_rect, ry0)
            self.planSliceCanvas.Children.Add(live_rect)

    # ── v7.3 Interactive Mask Brush Re-Solve & Clear Handlers ──
    def on_clear_masks_clicked(self, sender=None, args=None):
        """Clears all painted clutter mask zones and refreshes the 2D MRI viewport."""
        if hasattr(self.view_model, "clear_mask_rects"):
            self.view_model.clear_mask_rects()
        self.view_model.StatusMessage = "Cleared all clutter mask zones."
        self.render_plan_slice_viewport()

    def on_rescan_masked_clicked(self, sender=None, args=None):
        """Triggers 2D slice averaging re-solve excluding painted mask zones."""
        self.view_model.IsBusy = True
        self.trigger_action("rescan_masked")

    def _refine_with_gpu_milestone_lines(self, slice_manifest, datum, gpu_milestones, mask_rects, reference_cut_ft, results=None):
        """
        Refines slice overlays and averaged 4'-0" wall/preview lines directly from
        Revit GPU milestone PNGs via external worker_engine (mode='gpu_milestone_lines').
        """
        if not isinstance(slice_manifest, dict) or not gpu_milestones:
            return None

        valid_gms = [
            gm for gm in gpu_milestones
            if isinstance(gm, dict) and gm.get("png_path") and os.path.isfile(gm["png_path"])
        ]
        if not valid_gms:
            return None

        if pointcloud_extractor is not None and hasattr(pointcloud_extractor, "run_external_or_inprocess_worker"):
            worker_fn = pointcloud_extractor.run_external_or_inprocess_worker
        else:
            worker_fn = run_external_or_inprocess_worker

        ref_cut = float(reference_cut_ft or 4.0)
        masks_list = list(mask_rects or [])
        gpu_params = {
            "mode": "gpu_milestone_lines",
            "gpu_milestones": valid_gms,
            "datum": datum or {},
            "mask_rects": masks_list,
            "reference_cut_ft": ref_cut
        }
        gpu_payload = {
            "mode": "gpu_milestone_lines",
            "gpu_milestones": valid_gms,
            "datum": datum or {},
            "mask_rects": masks_list,
            "reference_cut_ft": ref_cut,
            "points": [],
            "bounds": []
        }

        gpu_res = worker_fn(
            gpu_payload,
            getattr(self, "revit_catalog", None) or {},
            gpu_params,
            venv_python=find_external_python()
        )
        if not isinstance(gpu_res, dict):
            return None

        per_overlays = gpu_res.get("per_milestone_overlays") or {}
        parsed_overlays = []
        for k, ov in per_overlays.items():
            try:
                parsed_overlays.append((float(k), ov))
            except (ValueError, TypeError):
                continue

        z_floor = 0.0
        if isinstance(datum, dict):
            try:
                z_floor = float(datum.get("z_floor", 0.0) or 0.0)
            except (ValueError, TypeError):
                z_floor = 0.0

        if parsed_overlays:
            for s in (slice_manifest.get("slices") or []):
                if not isinstance(s, dict):
                    continue
                if s.get("source") != "revit_gpu" and not s.get("png_path"):
                    continue
                s_elev = s.get("elev_above_floor_ft")
                if s_elev is None and s.get("z_mid") is not None:
                    try:
                        s_elev = float(s["z_mid"]) - z_floor
                    except (ValueError, TypeError):
                        s_elev = None
                if s_elev is None:
                    continue
                s_elev_f = float(s_elev)
                best_ov = None
                best_d = float("inf")
                for ov_elev, ov_val in parsed_overlays:
                    d = abs(ov_elev - s_elev_f)
                    if d < best_d:
                        best_d = d
                        best_ov = ov_val
                if best_ov is not None and best_d <= 0.6:
                    s["overlays"] = {
                        "segments": list(best_ov.get("segments") or []),
                        "paired": list(best_ov.get("paired") or [])
                    }

        if isinstance(results, dict) and (gpu_res.get("averaged_lines") or parsed_overlays):
            results["averaged_lines"] = gpu_res.get("averaged_lines", [])
            results["openings"] = gpu_res.get("openings", [])
            results["preview_lines"] = gpu_res.get("preview_lines", [])
            if isinstance(results.get("stats"), dict):
                results["stats"]["averaged_line_count"] = len(results["averaged_lines"])
                results["stats"]["opening_count"] = len(results["openings"])
                results["stats"]["preview_line_count"] = len(results["preview_lines"])

        return gpu_res

    def do_rescan_masked(self, uidoc_live=None, doc_live=None):
        """Re-runs external/in-process worker excluding self.view_model._mask_rects while preserving model elements & GPU PNGs."""
        pts = getattr(self, "_last_extracted_points", None) or getattr(self, "last_scan_points", None) or []
        if not pts:
            self.view_model.StatusMessage = "Run 'Scan Active View' first before re-solving masked zones."
            return

        saved_masks = list(getattr(self.view_model, "_mask_rects", []) or [])
        bounds = getattr(self, "_last_extracted_bounds", None)
        if not bounds and self.view_model.ScanZones and len(self.view_model.ScanZones) > 0:
            bounds = list(self.view_model.ScanZones[0].Bounds)

        milestone_elevs_ft = self.view_model.get_slice_elevations_list()

        try:
            self.view_model.StatusMessage = "Re-solving 2D MRI slices excluding %d masked zone(s)..." % len(saved_masks)
            v_mode_idx = getattr(self.view_model, "SelectedVisionModeIndex", 0)
            v_mode_map = {0: "off", 1: "ollama", 2: "claude"}
            v_mode_str = v_mode_map.get(v_mode_idx, "off")

            scan_payload = {
                "points": pts,
                "bounds": list(bounds) if bounds else []
            }
            scan_params = {
                "voxel_resolution": float(getattr(self.view_model, "VoxelResolution", 0.20) or 0.20),
                "min_wall_length": float(getattr(self.view_model, "MinWallLength", 2.0) or 2.0),
                "max_wall_thickness": float(getattr(self.view_model, "MaxWallThickness", 2.0) or 2.0),
                "min_confidence": float(getattr(self.view_model, "MinConfidence", 60.0) or 60.0),
                "vision_mode": v_mode_str,
                "vision_model": getattr(self.view_model, "VisionModelName", "llama3.2-vision"),
                "slice_height_ft": float(getattr(self.view_model, "SliceHeightFt", 2.0) or 2.0),
                "use_slice_intent": bool(getattr(self.view_model, "UseSliceIntentMode", True)),
                "mask_rects": saved_masks,
                "reference_cut_ft": float(getattr(self.view_model, "ReferenceCutFt", 4.0) or 4.0),
                "milestone_elevs_ft": milestone_elevs_ft
            }

            if pointcloud_extractor is not None and hasattr(pointcloud_extractor, "run_external_or_inprocess_worker"):
                pipe_res = pointcloud_extractor.run_external_or_inprocess_worker(
                    scan_payload, self.revit_catalog, scan_params, venv_python=find_external_python()
                )
            else:
                pipe_res = run_external_or_inprocess_worker(
                    scan_payload, self.revit_catalog, scan_params, venv_python=find_external_python()
                )

            if not isinstance(pipe_res, dict):
                pipe_res = {}

            base_res = dict(getattr(self, "last_scan_results", None) or {})
            if base_res:
                merged_res = dict(base_res)
                for key in ("datum", "slice_manifest", "averaged_lines", "openings", "preview_lines", "stats"):
                    if key in pipe_res:
                        merged_res[key] = pipe_res[key]
            else:
                merged_res = dict(pipe_res)

            last_gpu_milestones = list(getattr(self, "_last_gpu_milestones", None) or [])
            if last_gpu_milestones and isinstance(merged_res.get("slice_manifest"), dict):
                _apply_gpu_plan_milestones(
                    merged_res.get("slice_manifest"),
                    merged_res.get("datum") or {},
                    last_gpu_milestones
                )
                self._refine_with_gpu_milestone_lines(
                    merged_res.get("slice_manifest"),
                    merged_res.get("datum") or {},
                    last_gpu_milestones,
                    saved_masks,
                    float(getattr(self.view_model, "ReferenceCutFt", 4.0) or 4.0),
                    results=merged_res
                )

            self.last_scan_results = merged_res
            if hasattr(self, "_mri_bitmap_cache") and self._mri_bitmap_cache is not None:
                self._mri_bitmap_cache.clear()
            self.view_model.load_detection_results(merged_res, self.revit_catalog)
            self.view_model._mask_rects = saved_masks
            self.view_model.OnPropertyChanged("MaskCountText")
            self.render_plan_slice_viewport()
            self.view_model.StatusMessage = "Re-solved 2D MRI slices excluding %d masked zone(s)." % len(saved_masks)
        except Exception as ex:
            self.view_model.StatusMessage = "Masked re-solve error: %s" % str(ex)

    # ── v7 Preview Model Lines (3D Enclosure Cage) & SAM3D Handlers ──
    def on_preview_model_lines_clicked(self, sender=None, args=None):
        """Triggers 3D Enclosure Cage ModelLine preview safely via ExternalEvent."""
        self.trigger_action("preview_cage")

    def do_preview_cage(self, uidoc_live, doc_live):
        """Builds 3D Enclosure Cage ModelLines for approved walls and pushes them into Revit."""
        vm = self.view_model
        avg_lines = list(getattr(vm, "_averaged_lines", []) or [])
        preview_items = list(getattr(vm, "PreviewLines", []) or [])

        all_preview_uids = set()
        approved_uids = set()
        for p in preview_items:
            p_uid = str(getattr(p, "Uid", "") or "")
            if p_uid:
                all_preview_uids.add(p_uid)
                if getattr(p, "IsApproved", True):
                    approved_uids.add(p_uid)

        if all_preview_uids:
            filtered_avg = []
            for idx, ln in enumerate(avg_lines):
                ln_uid = str(ln.get("uid") or ln.get("id") or "")
                legacy_uid = "preview_preview_walls_%d" % (idx + 1)
                if ln_uid and ln_uid in all_preview_uids:
                    if ln_uid in approved_uids:
                        filtered_avg.append(ln)
                elif legacy_uid in all_preview_uids:
                    if legacy_uid in approved_uids:
                        filtered_avg.append(ln)
                else:
                    filtered_avg.append(ln)
        else:
            filtered_avg = avg_lines

        sm = getattr(vm, "_slice_manifest", None) or {}
        x_slices = sm.get("x_slices") if isinstance(sm, dict) else None
        y_slices = sm.get("y_slices") if isinstance(sm, dict) else None
        cage_lines = preview_bridge.build_enclosure_cage_lines(
            filtered_avg,
            datum=getattr(vm, "_datum", None) or {},
            cut_elev_above_floor_ft=float(getattr(vm, "ReferenceCutFt", 4.0) or 4.0),
            x_slices=x_slices,
            y_slices=y_slices
        )
        created = self._preview_manager.push_preview_model_lines(doc_live, cage_lines)
        cnt = len(created) if created else 0
        msg = "Previewed 3D Enclosure Cage (%d model line(s) from %d approved wall(s))." % (
            cnt, len(filtered_avg)
        )
        vm.StatusMessage = msg
        if hasattr(vm, "StatusText"):
            vm.StatusText = msg

    def do_clear_preview_cage(self, uidoc_live, doc_live):
        """Clears temporary 3D Enclosure Cage ModelLines safely inside Revit API context."""
        if hasattr(self, "_preview_manager") and self._preview_manager:
            self._preview_manager.clear_preview_model_lines(doc_live)
        msg = "Enclosure cage preview model lines cleared."
        self.view_model.StatusMessage = msg
        if hasattr(self.view_model, "StatusText"):
            self.view_model.StatusText = msg

    def on_verify_sam3d_clicked(self, sender=None, args=None):
        """Runs deferred Stage 2 SAM3D / 3D PCA verification and detailing."""
        try:
            points = self.last_scan_points or []
            approved_lines = [p.RawDict for p in self.vm.PreviewLines if getattr(p, "IsApproved", True)]
            regions = []
            for r in self.vm.ClusterRegions:
                if hasattr(r, "to_dict"):
                    regions.append(r.to_dict())
                else:
                    regions.append({
                        "uid": getattr(r, "RegionId", "R"),
                        "name": getattr(r, "Name", "Region"),
                        "bounds": getattr(r, "Bounds", []),
                        "action": getattr(r, "ActionMode", "Include"),
                        "action_mode": getattr(r, "ActionMode", "Include")
                    })
            params = {"low_conf_threshold": 65.0}
            sam_res = sam3d_verifier.verify_and_detail_regions(points, approved_lines, regions, params)
            self.vm.apply_sam3d_verification_results(sam_res)
            self.render_plan_slice_viewport()
            if hasattr(self, "pc3DCanvas") and getattr(self.pc3DCanvas, "Visibility", None) == Visibility.Visible:
                self.render_3d_viewport(fast_drag=False)
            status = str(self.vm.Sam3dStatusText or "SAM3D verification complete.")
            self.vm.StatusMessage = status
            if hasattr(self.vm, "StatusText"):
                self.vm.StatusText = status
        except Exception as ex:
            err_msg = "Error running SAM3D verification: %s" % str(ex)
            self.vm.StatusMessage = err_msg
            if hasattr(self.vm, "StatusText"):
                self.vm.StatusText = err_msg

    def on_cam_iso_clicked(self, sender, args):
        self.cam_yaw = -0.65
        self.cam_pitch = 0.55
        self.render_3d_viewport(fast_drag=False)

    def on_cam_top_clicked(self, sender, args):
        self.cam_yaw = 0.0
        self.cam_pitch = 1.57
        self.render_3d_viewport(fast_drag=False)

    def on_cam_front_clicked(self, sender, args):
        self.cam_yaw = 0.0
        self.cam_pitch = 0.0
        self.render_3d_viewport(fast_drag=False)

    def on_cam_reset_clicked(self, sender, args):
        self.cam_zoom = 1.0
        self.cam_pan_x = 0.0
        self.cam_pan_y = 0.0
        self.render_3d_viewport(fast_drag=False)

    # ── Region Action Bar Callbacks ──
    def on_add_exclude_box_clicked(self, sender, args):
        self.trigger_action("add_exclude_box")

    def on_show_revit_regions_clicked(self, sender, args):
        self.trigger_action("show_revit_regions")

    def on_pick_revit_regions_clicked(self, sender, args):
        self.trigger_action("pick_revit_regions")

    def on_refit_regions_clicked(self, sender, args):
        self.trigger_action("refit_regions")

    def refresh_revit_region_cages(self, doc_live):
        """Refreshes DirectShape region wireframe cages in the active view."""
        if not doc_live:
            return
        active_v = doc_live.ActiveView
        regions_dicts = [
            {"region_id": r.RegionId, "name": r.Name, "bounds": r.Bounds, "action": r.ActionMode, "action_mode": r.ActionMode}
            for r in self.view_model.ClusterRegions
        ]
        self.preview_mgr.toggle_region_boundaries_in_revit(doc_live, active_v, regions_dicts, enable=True)

    def render_3d_viewport(self, fast_drag=False):
        """
        Renders point cloud samples, candidate element wireframes, and region cages
        projected in 3D orbit on pc3DCanvas with live Z-clipping, multi-scheme coloring,
        and hit-test caching.
        """
        if not hasattr(self, "pc3DCanvas") or not hasattr(self.pc3DCanvas, "Children"):
            return

        try:
            self.pc3DCanvas.Children.Clear()
        except Exception:
            return

        self._rendered_region_boxes = []
        self._rendered_wall_segments = []

        w = float(self.pc3DCanvas.ActualWidth) if hasattr(self.pc3DCanvas, "ActualWidth") and self.pc3DCanvas.ActualWidth > 10 else 400.0
        h = float(self.pc3DCanvas.ActualHeight) if hasattr(self.pc3DCanvas, "ActualHeight") and self.pc3DCanvas.ActualHeight > 10 else 200.0

        # Z-clip range
        z_min_clip = float(self.view_model.ZMinClipFt) if self.view_model.ZMinClipFt is not None else -1000.0
        z_max_clip = float(self.view_model.ZMaxClipFt) if self.view_model.ZMaxClipFt is not None else 1000.0
        if z_max_clip < z_min_clip:
            z_min_clip, z_max_clip = z_max_clip, z_min_clip

        # 1. Determine centroid and bounding scale
        all_x, all_y, all_z = [], [], []

        # From audit
        audit = self.view_model.PointCloudAudit or {}
        inliers = audit.get("inlier_sample", [])
        noise = audit.get("noise_sample", [])
        for pt in inliers[:150]:
            all_x.append(float(pt[0]))
            all_y.append(float(pt[1]))
            all_z.append(float(pt[2]))

        # From regions
        for reg in self.view_model.ClusterRegions:
            b = reg.Bounds
            if b and len(b) >= 6:
                all_x.extend([b[0], b[1]])
                all_y.extend([b[2], b[3]])
                all_z.extend([b[4], b[5]])

        # From candidate walls / slabs
        cand_dicts = self.view_model.build_candidate_dicts(checked_only=True)
        for w_data in cand_dicts.get("walls", []):
            sp = w_data.get("start_point")
            ep = w_data.get("end_point")
            if sp and ep:
                all_x.extend([sp[0], ep[0]])
                all_y.extend([sp[1], ep[1]])
                all_z.extend([sp[2], ep[2]])

        if all_x and all_y and all_z:
            min_x, max_x = min(all_x), max(all_x)
            min_y, max_y = min(all_y), max(all_y)
            min_z, max_z = min(all_z), max(all_z)
        else:
            min_x, max_x = -20.0, 20.0
            min_y, max_y = -20.0, 20.0
            min_z, max_z = 0.0, 10.0

        cx = (min_x + max_x) / 2.0
        cy = (min_y + max_y) / 2.0
        cz = (min_z + max_z) / 2.0
        max_span = max(max_x - min_x, max_y - min_y, max_z - min_z, 5.0)
        scale = (min(w, h) * 0.42 * self.cam_zoom) / max_span

        cos_y = math.cos(self.cam_yaw)
        sin_y = math.sin(self.cam_yaw)
        cos_p = math.cos(self.cam_pitch)
        sin_p = math.sin(self.cam_pitch)

        self._viewport_transform = (cx, cy, cz, scale, w, h, cos_y, sin_y, cos_p, sin_p)

        def _project(x, y, z):
            dx = float(x) - cx
            dy = float(y) - cy
            dz = float(z) - cz
            x1 = dx * cos_y - dy * sin_y
            y1 = dx * sin_y + dy * cos_y
            z1 = dz
            x2 = x1
            y2 = y1 * cos_p - z1 * sin_p
            z2 = y1 * sin_p + z1 * cos_p
            sx = (w / 2.0) + self.cam_pan_x + (x2 * scale)
            sy = (h / 2.0) + self.cam_pan_y - (z2 * scale)
            return sx, sy

        # Excluded bounds lookup
        excluded_bounds = [r.Bounds for r in self.view_model.ClusterRegions if r.ActionMode == "Exclude"]

        def _is_excluded(x, y, z):
            for eb in excluded_bounds:
                if eb and len(eb) >= 6:
                    if eb[0] <= x <= eb[1] and eb[2] <= y <= eb[3] and eb[4] <= z <= eb[5]:
                        return True
            return False

        # Brushes
        inlier_brush = hex_to_brush("#10B981")
        noise_brush = hex_to_brush("#EF4444")
        dimmed_brush = hex_to_brush("#6B7280")
        equip_brush = hex_to_brush("#A855F7")

        color_mode = str(self.view_model.SelectedColorMode or "By Category / Inlier")
        scan_z_min = float(self.view_model.ScanZMinFt if self.view_model.ScanZMinFt is not None else z_min_clip)
        scan_z_max = float(self.view_model.ScanZMaxFt if self.view_model.ScanZMaxFt is not None else z_max_clip)
        active_regions = [r for r in self.view_model.ClusterRegions if r.Bounds and len(r.Bounds) >= 6]

        # 1. Point Cloud Samples
        max_pts = 600 if fast_drag else 2500
        pt_sz = float(self.view_model.PointSizePx or 2.5)
        sample_pts = []

        if inliers or noise:
            filtered_inliers = [p for p in inliers if z_min_clip <= float(p[2]) <= z_max_clip]
            filtered_noise = [p for p in noise if z_min_clip <= float(p[2]) <= z_max_clip]
            in_count = min(len(filtered_inliers), max_pts * 2 // 3)
            no_count = min(len(filtered_noise), max_pts - in_count)
            step_in = max(1, len(filtered_inliers) // max(1, in_count))
            step_no = max(1, len(filtered_noise) // max(1, no_count))
            for i in range(0, len(filtered_inliers), step_in):
                if len(sample_pts) >= in_count:
                    break
                sample_pts.append((filtered_inliers[i], "inlier"))
            for i in range(0, len(filtered_noise), step_no):
                if len(sample_pts) >= in_count + no_count:
                    break
                sample_pts.append((filtered_noise[i], "noise"))
        elif self.last_scan_points:
            filtered_scan = [p for p in self.last_scan_points if z_min_clip <= float(p[2]) <= z_max_clip]
            step_scan = max(1, len(filtered_scan) // max(1, max_pts))
            for i in range(0, len(filtered_scan), step_scan):
                if len(sample_pts) >= max_pts:
                    break
                sample_pts.append((filtered_scan[i], "inlier"))

        half_sz = pt_sz / 2.0
        for pt, ptype in sample_pts:
            px, py, pz = float(pt[0]), float(pt[1]), float(pt[2])
            sx, sy = _project(px, py, pz)
            if -10 <= sx <= w + 10 and -10 <= sy <= h + 10:
                if color_mode == "By Elevation (Z-Ramp)":
                    b = _get_z_ramp_brush(pz, scan_z_min, scan_z_max)
                elif color_mode == "By Region Action":
                    enc_act = None
                    for reg_item in active_regions:
                        rb = reg_item.Bounds
                        if rb[0] <= px <= rb[1] and rb[2] <= py <= rb[3] and rb[4] <= pz <= rb[5]:
                            enc_act = reg_item.ActionMode
                            break
                    if enc_act == "Include":
                        b = inlier_brush
                    elif enc_act == "Exclude":
                        b = noise_brush
                    elif enc_act == "EquipmentBox":
                        b = equip_brush
                    else:
                        b = dimmed_brush
                else:
                    if _is_excluded(px, py, pz):
                        b = dimmed_brush
                    elif ptype == "noise":
                        b = noise_brush
                    else:
                        b = inlier_brush

                rect = WpfRect()
                rect.Width = pt_sz
                rect.Height = pt_sz
                rect.Fill = b
                Canvas.SetLeft(rect, sx - half_sz)
                Canvas.SetTop(rect, sy - half_sz)
                self.pc3DCanvas.Children.Add(rect)

        # 2. Wireframe candidate elements
        # Walls
        for w_data in cand_dicts.get("walls", []):
            sp = w_data.get("start_point")
            ep = w_data.get("end_point")
            if not sp or not ep or len(sp) < 2 or len(ep) < 2:
                continue
            h_ft = max(0.5, float(w_data.get("height_ft", 10.0)))
            t_ft = max(0.2, float(w_data.get("thickness_ft", 0.67)))
            elev = float(w_data.get("elevation_ft", sp[2] if len(sp) >= 3 else 0.0))

            if (elev + h_ft) < z_min_clip or elev > z_max_clip:
                continue

            dx = ep[0] - sp[0]
            dy = ep[1] - sp[1]
            l_len = math.hypot(dx, dy)
            if l_len < 0.1:
                continue
            ux, uy = dx / l_len, dy / l_len
            nx, ny = -uy, ux
            ht = t_ft / 2.0

            subcat = w_data.get("wall_subcategory", "Full Walls")
            c_hex = WALL_SUBCATEGORY_COLORS.get(subcat, "#0078D7")
            w_brush = hex_to_brush(c_hex)

            b_corners = [
                (sp[0] - ht * nx, sp[1] - ht * ny, elev),
                (ep[0] - ht * nx, ep[1] - ht * ny, elev),
                (ep[0] + ht * nx, ep[1] + ht * ny, elev),
                (sp[0] + ht * nx, sp[1] + ht * ny, elev)
            ]
            t_corners = [(c[0], c[1], elev + h_ft) for c in b_corners]

            all_c = b_corners + t_corners
            proj_c = [_project(c[0], c[1], c[2]) for c in all_c]

            sp_proj = _project(sp[0], sp[1], elev)
            ep_proj = _project(ep[0], ep[1], elev)
            self._rendered_wall_segments.append((w_data, sp_proj[0], sp_proj[1], ep_proj[0], ep_proj[1]))

            edges = [
                (0, 1), (1, 2), (2, 3), (3, 0),
                (4, 5), (5, 6), (6, 7), (7, 4),
                (0, 4), (1, 5), (2, 6), (3, 7)
            ]
            for i1, i2 in edges:
                p1, p2 = proj_c[i1], proj_c[i2]
                line = WpfLine()
                line.X1, line.Y1 = p1[0], p1[1]
                line.X2, line.Y2 = p2[0], p2[1]
                line.Stroke = w_brush
                line.StrokeThickness = 1.2
                self.pc3DCanvas.Children.Add(line)

        # Slabs (Floors & Ceilings)
        for cat_key, slab_list, s_color in [
            ("floors", cand_dicts.get("floors", []), "#0D9488"),
            ("ceilings", cand_dicts.get("ceilings", []), "#8B5CF6")
        ]:
            s_brush = hex_to_brush(s_color)
            for s_data in slab_list:
                boundary = s_data.get("boundary", [])
                if len(boundary) < 3:
                    continue
                elev = float(s_data.get("elevation_ft", 0.0))
                if elev < z_min_clip - 0.5 or elev > z_max_clip + 0.5:
                    continue
                pts_proj = [_project(p[0], p[1], p[2] if len(p) >= 3 else elev) for p in boundary]
                n_b = len(pts_proj)
                for i in range(n_b):
                    p1, p2 = pts_proj[i], pts_proj[(i + 1) % n_b]
                    line = WpfLine()
                    line.X1, line.Y1 = p1[0], p1[1]
                    line.X2, line.Y2 = p2[0], p2[1]
                    line.Stroke = s_brush
                    line.StrokeThickness = 1.5
                    self.pc3DCanvas.Children.Add(line)

        # 3. Wireframe Region Cages & Badges
        for reg in self.view_model.ClusterRegions:
            b = reg.Bounds
            if not b or len(b) < 6:
                continue
            rz0, rz1 = float(b[4]), float(b[5])
            if rz1 < z_min_clip or rz0 > z_max_clip:
                continue

            r_corners = [
                (b[0], b[2], b[4]),
                (b[1], b[2], b[4]),
                (b[1], b[3], b[4]),
                (b[0], b[3], b[4]),
                (b[0], b[2], b[5]),
                (b[1], b[2], b[5]),
                (b[1], b[3], b[5]),
                (b[0], b[3], b[5])
            ]
            r_proj = [_project(c[0], c[1], c[2]) for c in r_corners]
            reg_brush = reg.AssignedColorBrush

            all_rpx = [p[0] for p in r_proj]
            all_rpy = [p[1] for p in r_proj]
            rx0, rx1 = min(all_rpx), max(all_rpx)
            ry0, ry1 = min(all_rpy), max(all_rpy)
            self._rendered_region_boxes.append((reg, rx0, ry0, rx1, ry1))

            edges = [
                (0, 1), (1, 2), (2, 3), (3, 0),
                (4, 5), (5, 6), (6, 7), (7, 4),
                (0, 4), (1, 5), (2, 6), (3, 7)
            ]
            for i1, i2 in edges:
                p1, p2 = r_proj[i1], r_proj[i2]
                line = WpfLine()
                line.X1, line.Y1 = p1[0], p1[1]
                line.X2, line.Y2 = p2[0], p2[1]
                line.Stroke = reg_brush
                line.StrokeThickness = 2.0
                self.pc3DCanvas.Children.Add(line)

            # Interactive Region Label Badge at top-right corner
            top_corner = r_proj[6]
            badge = Border()
            badge.Background = hex_to_brush("#1F2937")
            badge.BorderBrush = reg_brush
            badge.BorderThickness = Thickness(1.5)
            badge.CornerRadius = CornerRadius(3)
            badge.Padding = Thickness(4, 1, 4, 1)
            badge.Cursor = Cursors.Hand
            badge.Tag = reg

            tb = TextBlock()
            tb.Text = "{} [{}]".format(reg.Name, reg.ActionMode)
            tb.FontSize = 9.0
            tb.FontWeight = FontWeights.Bold
            tb.Foreground = reg_brush
            badge.Child = tb

            Canvas.SetLeft(badge, top_corner[0] - 20)
            Canvas.SetTop(badge, top_corner[1] - 18)

            def make_badge_click_handler(target_reg):
                def _on_click(sender, e):
                    if self._is_marquee_active() or self._is_drawbox_active():
                        return
                    e.Handled = True
                    if target_reg:
                        if target_reg.ActionMode == "Include":
                            target_reg.ActionMode = "Exclude"
                        elif target_reg.ActionMode == "Exclude":
                            target_reg.ActionMode = "EquipmentBox"
                        else:
                            target_reg.ActionMode = "Include"
                        self.render_3d_viewport(fast_drag=False)
                return _on_click

            badge.MouseLeftButtonDown += make_badge_click_handler(reg)
            self.pc3DCanvas.Children.Add(badge)

    def on_window_closing(self, sender, args):
        global _ACTIVE_WINDOW
        _ACTIVE_WINDOW = None
        self._dispose_revit_preview_control()
        if self.webgl_server:
            try:
                self.webgl_server.stop()
            except Exception:
                pass
            self.webgl_server = None
        try:
            if hasattr(self.view_model, "remove_PropertyChanged"):
                self.view_model.remove_PropertyChanged(self.on_vm_property_changed)
        except Exception:
            pass
        try:
            if self.ext_event and HAS_EXTERNAL_EVENT:
                self.event_handler.queue_action("close_cleanup")
                self.ext_event.Raise()
            else:
                self.do_close_cleanup(uidoc, doc)
        except Exception:
            pass

    # ══════════════════════════════════════════════════════════════════════════
    # REVIT API DISPATCHED METHODS (Run safely in API context via ExternalEvent)
    # ══════════════════════════════════════════════════════════════════════════

    def do_refresh_view(self, uidoc_live, doc_live):
        """Refreshes active view range, crop boundary, and element catalog."""
        if not doc_live:
            return
        if not self.pc:
            self.pc = get_point_cloud(uidoc_live, doc_live)
            if self.pc:
                self.view_model.PointCloudName = get_element_name(self.pc)
        active_v = doc_live.ActiveView
        full_b = get_pc_world_bounds(self.pc) if self.pc else None
        clip_info = get_active_view_clip_info(doc_live, active_v, full_b)
        self.view_model.ActiveViewSummary = clip_info.get("summary", "Active View: Ready")
        self.revit_catalog = extract_revit_catalog(doc_live)
        self.view_model.StatusMessage = "Active view refreshed: {}".format(clip_info.get("summary"))

    def do_focus_zone(self, uidoc_live, doc_live):
        """Focuses working 3D section box view on selected macro-zone."""
        if not self.view_model.SelectedScanZone:
            forms.alert("Please select a Scan Zone first.", title="No Zone Selected")
            return
        bounds = self.view_model.SelectedScanZone.Bounds
        if not bounds or len(bounds) < 6:
            return
        focus_working_zone_view(uidoc_live, doc_live, bounds, use_dedicated_3d=True)
        z0, z1 = bounds[4], bounds[5]
        self.view_model.ActiveViewSummary = "Zone: {} (Z: {:+.1f}' to {:+.1f}')".format(
            self.view_model.SelectedScanZone.Name, z0, z1
        )
        self.view_model.CurrentSliceText = "Z-Slice: {:+.1f}' to {:+.1f}'".format(z0, z1)
        self.view_model.StatusMessage = "Focused working 3D view on zone: {}.".format(
            self.view_model.SelectedScanZone.Name
        )

    def do_step_slice(self, uidoc_live, doc_live, direction):
        """Steps the active view Z-slice window up or down and updates section box."""
        if not doc_live:
            return
        active_v = doc_live.ActiveView
        full_b = get_pc_world_bounds(self.pc) if self.pc else None
        clip_info = get_active_view_clip_info(doc_live, active_v, full_b)
        cur_bounds = clip_info.get("bounds")
        bounds = self.view_model.step_active_zone_z(direction, current_bounds=cur_bounds)
        focus_working_zone_view(uidoc_live, doc_live, bounds, use_dedicated_3d=True)
        z0, z1 = bounds[4], bounds[5]
        self.view_model.ActiveViewSummary = "Z-Slice: {:+.1f}' to {:+.1f}'".format(z0, z1)
        self.view_model.StatusMessage = "Stepped active Z-slice to {:+.1f}' - {:+.1f}'.".format(z0, z1)

    def do_save_zone_views(self, uidoc_live, doc_live):
        """Creates or updates up to 8 dedicated macro-zone 3D views in Revit Project Browser."""
        if not doc_live:
            return
        zones_list = []
        for z in self.view_model.ScanZones:
            zones_list.append({
                "zone_id": z.ZoneId,
                "name": z.Name,
                "bounds": list(z.Bounds)
            })
        if not zones_list:
            forms.alert("No macro-zones are loaded to create views from.", title="No Zones Available")
            return
        created_names = save_macro_zone_views(doc_live, zones_list, max_views=8)
        if created_names:
            msg = "Created/updated {} macro-zone 3D views in Project Browser:\n\n• {}".format(
                len(created_names), "\n• ".join(created_names)
            )
            self.view_model.StatusMessage = "Saved {} macro-zone 3D views.".format(len(created_names))
            forms.alert(msg, title="Macro-Zone Views")
        else:
            self.view_model.StatusMessage = "Saved macro-zone views."

    def do_scan(self, uidoc_live, doc_live):
        """Executes full or view-range point cloud scan with 2D raster preview and auto-DirectShape preview."""
        if not self.pc:
            self.pc = get_point_cloud(uidoc_live, doc_live)
            if not self.pc:
                forms.alert("Please link or select a Point Cloud (.rcp/.rcs) in the model.", title="No Point Cloud")
                return
            self.view_model.PointCloudName = get_element_name(self.pc)

        self.view_model.StatusMessage = "Analyzing point cloud geometry..."

        pick_box = None
        if self.view_model.SelectedCropModeIndex == 1 and uidoc_live:
            self._dispose_revit_preview_control()
            self.Hide()
            try:
                pick_box = uidoc_live.Selection.PickBox(
                    PickBoxStyle.Crossing,
                    "Click opposite corners in the view to define scan crop boundary"
                )
            except OperationCanceledException:
                self.view_model.StatusMessage = "Scan cancelled by user."
                return
            except Exception as ex:
                self.view_model.StatusMessage = "PickBox error: {}".format(ex)
                return
            finally:
                self.Show()

        try:
            active_view = doc_live.ActiveView if doc_live else None
            clip_res = resolve_crop_clip(
                uidoc_live, doc_live, self.pc, self.view_model.SelectedCropModeIndex,
                pick_box=pick_box, active_view=active_view
            )
            if not clip_res:
                self.view_model.StatusMessage = "Scan cancelled or invalid crop bounds."
                return

            bounds = clip_res.get("bounds")
            planes_data = clip_res.get("planes_data")
            self.view_model.ActiveViewSummary = clip_res.get("summary", self.view_model.ActiveViewSummary)

            voxel = float(self.view_model.VoxelResolution or 0.20)

            def _on_tile_progress(cur_idx, total_cnt):
                self.view_model.StatusMessage = "Sampling point cloud tile {}/{}...".format(cur_idx, total_cnt)
                self._pump_ui_messages()

            scan_payload = sample_point_cloud_to_dict(
                self.pc, bounds, voxel_res=voxel, clip_planes_data=planes_data,
                progress_callback=_on_tile_progress
            )
            self.last_scan_points = list(scan_payload.get("points", []))
            self._last_extracted_points = self.last_scan_points
            self._last_extracted_bounds = list(bounds) if bounds else None

            self.view_model.StatusMessage = "Fitting walls, slabs & regions on {:,} voxels...".format(len(self.last_scan_points))
            self._pump_ui_messages()

            v_mode_idx = self.view_model.SelectedVisionModeIndex
            v_mode_map = {0: "off", 1: "ollama", 2: "claude"}
            v_mode_str = v_mode_map.get(v_mode_idx, "off")

            milestone_elevs_ft = self.view_model.get_slice_elevations_list()
            scan_params = {
                "voxel_resolution": voxel,
                "min_wall_length": float(self.view_model.MinWallLength or 2.0),
                "max_wall_thickness": float(self.view_model.MaxWallThickness or 2.0),
                "min_confidence": float(self.view_model.MinConfidence or 60.0),
                "vision_mode": v_mode_str,
                "vision_model": self.view_model.VisionModelName,
                "slice_height_ft": float(self.view_model.SliceHeightFt or 2.0),
                "use_slice_intent": bool(self.view_model.UseSliceIntentMode),
                "milestone_elevs_ft": milestone_elevs_ft
            }
            if clip_res.get("level_elevation") is not None:
                scan_params["active_level_elevation"] = clip_res["level_elevation"]

            results = run_external_or_inprocess_worker(
                scan_payload, self.revit_catalog, scan_params, venv_python=find_external_python()
            )
            self._last_gpu_milestones = []

            if (
                doc_live is not None
                and isinstance(results, dict)
                and pointcloud_extractor is not None
                and hasattr(pointcloud_extractor, "export_revit_plan_milestone_pngs")
            ):
                try:
                    datum = results.get("datum") or {}
                    slice_manifest = results.get("slice_manifest")
                    if isinstance(slice_manifest, dict):
                        gpu_out_dir = slice_manifest.get("session_dir") or tempfile.mkdtemp(prefix="scan2bim_gpu_")
                        gpu_milestones = pointcloud_extractor.export_revit_plan_milestone_pngs(
                            doc_live,
                            active_view,
                            datum,
                            bounds,
                            output_dir=gpu_out_dir,
                            step_ft=2.0,
                            pixel_size=2048,
                            milestone_elevs_ft=milestone_elevs_ft
                        )
                        self._last_gpu_milestones = list(gpu_milestones or [])
                        _apply_gpu_plan_milestones(slice_manifest, datum, self._last_gpu_milestones)
                        if self._last_gpu_milestones:
                            self._refine_with_gpu_milestone_lines(
                                slice_manifest,
                                datum,
                                self._last_gpu_milestones,
                                list(getattr(self.view_model, "_mask_rects", []) or []),
                                float(getattr(self.view_model, "ReferenceCutFt", 4.0) or 4.0),
                                results=results
                            )
                except Exception:
                    pass

            self.last_scan_results = dict(results) if isinstance(results, dict) else {}
            if hasattr(self, "_mri_bitmap_cache") and self._mri_bitmap_cache:
                self._mri_bitmap_cache.clear()
            self.view_model.load_detection_results(results, self.revit_catalog)

            # Generate 2D slice & noise map preview
            png_bytes = render_floorplan_png_bytes(self.last_scan_points, results)
            self.view_model.SlicePreviewImage = bytes_to_bitmap_image(png_bytes)
            self.render_plan_slice_viewport()
            self.render_3d_viewport(fast_drag=False)

            # Auto-preview DirectShapes in active view if enabled
            if self.view_model.AutoPreviewAfterScan and doc_live:
                active_v = doc_live.ActiveView
                self.preview_mgr.clear_preview_and_restore(doc_live, active_v)
                self.preview_mgr.create_preview_directshapes(doc_live, self.view_model.build_candidate_dicts(), view=active_v)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated
                if self.preview_mgr.last_preview_errors:
                    self.view_model.StatusMessage = self.preview_mgr.last_preview_errors[0]

        except Exception as ex:
            self.view_model.StatusMessage = "Scan error: {}".format(ex)
            forms.alert("Point cloud extraction error:\n\n{}".format(traceback.format_exc()), title="Extraction Error")

    def do_pick_wall(self, uidoc_live, doc_live):
        """Interactively detects and fits a single wall from user pick box."""
        if not self.pc:
            self.pc = get_point_cloud(uidoc_live, doc_live)
            if not self.pc:
                forms.alert("Please link or select a Point Cloud (.rcp/.rcs) in the model.", title="No Point Cloud")
                return
            self.view_model.PointCloudName = get_element_name(self.pc)

        self.view_model.StatusMessage = "Pick a box over one wall in the active view..."

        self._dispose_revit_preview_control()
        self.Hide()
        try:
            pbox = uidoc_live.Selection.PickBox(
                PickBoxStyle.Crossing,
                "Pick a box over one wall in the active view to fit it interactively"
            )
        except OperationCanceledException:
            self.view_model.StatusMessage = "Wall pick cancelled."
            return
        except Exception as ex:
            self.view_model.StatusMessage = "PickBox error: {}".format(ex)
            return
        finally:
            self.Show()

        if not pbox:
            return

        try:
            clip_res = resolve_crop_clip(
                uidoc_live, doc_live, self.pc, 1,
                pick_box=pbox, active_view=doc_live.ActiveView if doc_live else None
            )
            if not clip_res:
                self.view_model.StatusMessage = "Wall pick cancelled or invalid crop bounds."
                return

            bounds = clip_res.get("bounds")
            planes_data = clip_res.get("planes_data")
            bx0, bx1, by0, by1, bz0, bz1 = bounds

            voxel = float(self.view_model.VoxelResolution or 0.20)
            sub_payload = sample_point_cloud_to_dict(self.pc, bounds, voxel_res=voxel, clip_planes_data=planes_data)
            sub_pts = sub_payload.get("points", [])

            v_mode_idx = self.view_model.SelectedVisionModeIndex
            v_mode_map = {0: "off", 1: "ollama", 2: "claude"}
            v_mode_str = v_mode_map.get(v_mode_idx, "off")

            scan_params = {
                "voxel_resolution": voxel,
                "min_wall_length": 1.0,
                "max_wall_thickness": float(self.view_model.MaxWallThickness or 2.0),
                "min_confidence": 50.0,
                "vision_mode": v_mode_str,
                "vision_model": self.view_model.VisionModelName,
                "interactive_target": "wall"
            }
            if clip_res.get("level_elevation") is not None:
                scan_params["active_level_elevation"] = clip_res["level_elevation"]

            results = run_external_or_inprocess_worker(
                sub_payload, self.revit_catalog, scan_params, venv_python=find_external_python()
            )

            if not results.get("walls"):
                dx = bx1 - bx0
                dy = by1 - by0
                base_elev = clip_res.get("level_elevation") if clip_res.get("level_elevation") is not None else bounds[4]
                wall_h = max(4.0, bz1 - bz0)
                if dx >= dy:
                    sp = [bx0, (by0 + by1) / 2.0, base_elev]
                    ep = [bx1, (by0 + by1) / 2.0, base_elev]
                    thick = max(0.40, min(2.0, dy))
                    length = dx
                else:
                    sp = [(bx0 + bx1) / 2.0, by0, base_elev]
                    ep = [(bx0 + bx1) / 2.0, by1, base_elev]
                    thick = max(0.40, min(2.0, dx))
                    length = dy

                results["walls"] = [{
                    "uid": "WALL_PICK_1",
                    "name": "Wall-Pick",
                    "start_point": sp,
                    "end_point": ep,
                    "thickness_ft": round(thick, 2),
                    "height_ft": round(wall_h, 2),
                    "length_ft": round(length, 2),
                    "base_elevation_ft": base_elev,
                    "base_offset_ft": 0.0,
                    "wall_subcategory": "Full Walls",
                    "detection_type": "Interactive Pick",
                    "confidence": 95.0,
                    "checked": True,
                    "location_line": "WallCenterline"
                }]

            self.view_model.append_interactive_results(results, self.revit_catalog)
            if sub_pts:
                self.last_scan_points.extend(sub_pts)

            png_bytes = render_floorplan_png_bytes(self.last_scan_points, self.view_model.build_candidate_dicts(checked_only=False))
            self.view_model.SlicePreviewImage = bytes_to_bitmap_image(png_bytes)
            self.render_3d_viewport(fast_drag=False)

            if self.view_model.AutoPreviewAfterScan and doc_live:
                active_v = doc_live.ActiveView
                self.preview_mgr.clear_preview_and_restore(doc_live, active_v)
                self.preview_mgr.create_preview_directshapes(doc_live, self.view_model.build_candidate_dicts(), view=active_v)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated

        except Exception as ex:
            self.view_model.StatusMessage = "Wall pick error: {}".format(ex)

    def do_pick_slab(self, uidoc_live, doc_live):
        """Interactively detects and fits a floor or ceiling slab from user pick box."""
        if not self.pc:
            self.pc = get_point_cloud(uidoc_live, doc_live)
            if not self.pc:
                forms.alert("Please link or select a Point Cloud (.rcp/.rcs) in the model.", title="No Point Cloud")
                return
            self.view_model.PointCloudName = get_element_name(self.pc)

        self.view_model.StatusMessage = "Pick a box over a floor or ceiling slab in the active view..."

        self._dispose_revit_preview_control()
        self.Hide()
        try:
            pbox = uidoc_live.Selection.PickBox(
                PickBoxStyle.Crossing,
                "Pick a box over a floor or ceiling slab in the active view"
            )
        except OperationCanceledException:
            self.view_model.StatusMessage = "Slab pick cancelled."
            return
        except Exception as ex:
            self.view_model.StatusMessage = "PickBox error: {}".format(ex)
            return
        finally:
            self.Show()

        if not pbox:
            return

        try:
            clip_res = resolve_crop_clip(
                uidoc_live, doc_live, self.pc, 1,
                pick_box=pbox, active_view=doc_live.ActiveView if doc_live else None
            )
            if not clip_res:
                self.view_model.StatusMessage = "Slab pick cancelled or invalid crop bounds."
                return

            bounds = clip_res.get("bounds")
            planes_data = clip_res.get("planes_data")
            bx0, bx1, by0, by1, bz0, bz1 = bounds

            voxel = float(self.view_model.VoxelResolution or 0.20)
            sub_payload = sample_point_cloud_to_dict(self.pc, bounds, voxel_res=voxel, clip_planes_data=planes_data)
            sub_pts = sub_payload.get("points", [])

            v_mode_idx = self.view_model.SelectedVisionModeIndex
            v_mode_map = {0: "off", 1: "ollama", 2: "claude"}
            v_mode_str = v_mode_map.get(v_mode_idx, "off")

            scan_params = {
                "voxel_resolution": voxel,
                "min_wall_length": 1.0,
                "max_wall_thickness": float(self.view_model.MaxWallThickness or 2.0),
                "min_confidence": 50.0,
                "vision_mode": v_mode_str,
                "vision_model": self.view_model.VisionModelName,
                "interactive_target": "slab"
            }
            if clip_res.get("level_elevation") is not None:
                scan_params["active_level_elevation"] = clip_res["level_elevation"]

            results = run_external_or_inprocess_worker(
                sub_payload, self.revit_catalog, scan_params, venv_python=find_external_python()
            )

            if not results.get("floors") and not results.get("ceilings"):
                z_pts = [p[2] for p in sub_pts] if sub_pts else [bz0]
                med_z = sorted(z_pts)[len(z_pts) // 2] if z_pts else bz0
                boundary = [
                    [bx0, by0, med_z],
                    [bx1, by0, med_z],
                    [bx1, by1, med_z],
                    [bx0, by1, med_z]
                ]
                cut_z = clip_res.get("cut_z") if clip_res.get("cut_z") is not None else (bounds[4] + bounds[5]) / 2.0
                is_clg = (med_z > cut_z + 1.0)
                if is_clg:
                    results["ceilings"] = [{
                        "uid": "CEILING_PICK_1",
                        "name": "Ceiling-Pick",
                        "elevation_ft": round(med_z, 2),
                        "thickness_ft": 0.50,
                        "boundary": boundary,
                        "detection_type": "Interactive Pick",
                        "confidence": 92.0,
                        "checked": True
                    }]
                else:
                    results["floors"] = [{
                        "uid": "FLOOR_PICK_1",
                        "name": "Floor-Pick",
                        "elevation_ft": round(med_z, 2),
                        "thickness_ft": 0.83,
                        "boundary": boundary,
                        "detection_type": "Interactive Pick",
                        "confidence": 92.0,
                        "checked": True
                    }]

            self.view_model.append_interactive_results(results, self.revit_catalog)
            if sub_pts:
                self.last_scan_points.extend(sub_pts)

            png_bytes = render_floorplan_png_bytes(self.last_scan_points, self.view_model.build_candidate_dicts(checked_only=False))
            self.view_model.SlicePreviewImage = bytes_to_bitmap_image(png_bytes)
            self.render_3d_viewport(fast_drag=False)

            if self.view_model.AutoPreviewAfterScan and doc_live:
                active_v = doc_live.ActiveView
                self.preview_mgr.clear_preview_and_restore(doc_live, active_v)
                self.preview_mgr.create_preview_directshapes(doc_live, self.view_model.build_candidate_dicts(), view=active_v)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated

        except Exception as ex:
            self.view_model.StatusMessage = "Slab pick error: {}".format(ex)

    def do_toggle_preview(self, uidoc_live, doc_live):
        """Toggles temporary DirectShape previews and 60% halftone isolation in active view."""
        candidate_dicts = self.view_model.build_candidate_dicts()
        total_cand = sum(len(v) for v in candidate_dicts.values())
        if total_cand == 0:
            forms.alert("No elements are currently checked for preview.", title="Selection Empty")
            return
        try:
            active_view = doc_live.ActiveView if doc_live else None
            if not self.preview_mgr.is_isolated:
                self.preview_mgr.create_preview_directshapes(doc_live, candidate_dicts, view=active_view)
                self.preview_mgr.toggle_halftone_isolation(doc_live, active_view, enable=True)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated
                self.view_model.StatusMessage = "Preview active with halftone isolation."
            else:
                self.preview_mgr.clear_preview_and_restore(doc_live, active_view)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated
                self.view_model.StatusMessage = "Preview and isolation cleared."
        except Exception as ex:
            self.view_model.StatusMessage = "Preview error: {}".format(ex)

    def do_toggle_noise(self, uidoc_live, doc_live):
        """Toggles 3D inliers (green) and noise (red) DirectShape markers in Revit active view."""
        if not doc_live:
            return

        active_view = doc_live.ActiveView if doc_live else None
        try:
            enable_noise = not self.preview_mgr.is_noise_active
            self.preview_mgr.toggle_noise_point_cloud_preview(
                doc_live, active_view, self.view_model.PointCloudAudit, enable=enable_noise
            )
            self.view_model.IsNoisePreviewActive = self.preview_mgr.is_noise_active
            if self.view_model.IsNoisePreviewActive:
                self.view_model.StatusMessage = "3D Noise & Inlier markers displayed in view."
            else:
                self.view_model.StatusMessage = "3D Noise & Inlier markers hidden."
        except Exception as ex:
            self.view_model.StatusMessage = "Error toggling 3D noise: {}".format(ex)

    def do_clear_preview(self, uidoc_live, doc_live):
        """Clears all preview DirectShapes and noise markers, and restores view overrides."""
        active_view = doc_live.ActiveView if doc_live else None
        try:
            self.preview_mgr.clear_preview_and_restore(doc_live, active_view)
            if doc_live:
                self.preview_mgr.toggle_region_boundaries_in_revit(doc_live, active_view, [], enable=False)
            if hasattr(self, "_preview_manager") and self._preview_manager:
                self._preview_manager.clear_preview_model_lines(doc_live)
        except Exception:
            pass

        self.view_model.IsIsolateActive = False
        self.view_model.IsNoisePreviewActive = False
        self.view_model.IsRevitRegionsVisible = False
        self.view_model.StatusMessage = "Preview DirectShapes and view overrides cleared."
        self.render_3d_viewport(fast_drag=False)

    def do_bake(self, uidoc_live, doc_live):
        """Bakes checked candidates into native Revit model elements."""
        candidate_dicts = self.view_model.build_candidate_dicts()
        if hasattr(self.view_model, "build_approved_preview_wall_dicts"):
            preview_walls = self.view_model.build_approved_preview_wall_dicts()
            if preview_walls and (getattr(self.view_model, "IsPlanSliceViewActive", False) or not candidate_dicts.get("walls")):
                candidate_dicts["walls"] = preview_walls
        total_cand = sum(len(v) for v in candidate_dicts.values())
        if total_cand == 0:
            forms.alert("No elements are selected to bake.", title="Nothing to Bake")
            return

        self.view_model.StatusMessage = "Baking {} elements into native Revit model...".format(total_cand)

        try:
            bake_res = bake_checked_candidates(doc_live, candidate_dicts)
            active_view = doc_live.ActiveView if doc_live else None
            self.preview_mgr.clear_preview_and_restore(doc_live, active_view)
            if doc_live:
                self.preview_mgr.toggle_region_boundaries_in_revit(doc_live, active_view, [], enable=False)
            if hasattr(self, "_preview_manager") and self._preview_manager:
                self._preview_manager.clear_preview_model_lines(doc_live)
            self.view_model.IsIsolateActive = False
            self.view_model.IsNoisePreviewActive = False
            self.view_model.IsRevitRegionsVisible = False
            self.revit_catalog = extract_revit_catalog(doc_live)

            lvl_cnt = bake_res.get("created_levels", 0)
            wall_cnt = bake_res.get("created_walls", 0)
            flr_cnt = bake_res.get("created_floors", 0)
            clg_cnt = bake_res.get("created_ceilings", 0)
            equip_cnt = bake_res.get("created_equipment", 0)
            total_created = lvl_cnt + wall_cnt + flr_cnt + clg_cnt + equip_cnt

            msg = "Baked {} elements ({} Levels, {} Walls, {} Floors, {} Ceilings, {} Equipment Boxes).".format(
                total_created, lvl_cnt, wall_cnt, flr_cnt, clg_cnt, equip_cnt
            )
            self.view_model.StatusMessage = msg
            self.render_3d_viewport(fast_drag=False)
            forms.alert(msg, title="Bake Complete")
        except Exception as ex:
            self.view_model.StatusMessage = "Bake transaction failed: {}".format(ex)
            forms.alert("Error during Revit element creation:\n\n{}".format(traceback.format_exc()), title="Bake Failed")

    def do_zoom_candidate(self, uidoc_live, doc_live, item=None):
        """Auto-zooms the active view to center on the selected candidate item."""
        cand = item or self.view_model.SelectedGridItem
        if not cand or not uidoc_live or not doc_live:
            return
        try:
            active_view = doc_live.ActiveView if doc_live else None
            self.preview_mgr.zoom_and_highlight_candidate(
                uidoc_live, doc_live, active_view, cand.to_bake_dict()
            )
        except Exception:
            pass

    def do_add_exclude_box(self, uidoc_live, doc_live):
        """Interactively picks a box in Revit and adds it as a custom exclusion region."""
        if not uidoc_live:
            return
        self._dispose_revit_preview_control()
        self.Hide()
        pbox = None
        try:
            pbox = uidoc_live.Selection.PickBox(
                PickBoxStyle.Crossing,
                "Pick opposite corners in Revit to define an exclusion box"
            )
        except OperationCanceledException:
            self.view_model.StatusMessage = "Exclude box cancelled."
            return
        except Exception as ex:
            self.view_model.StatusMessage = "PickBox error: {}".format(ex)
            return
        finally:
            self.Show()

        if not pbox:
            return

        try:
            clip = resolve_crop_clip(
                uidoc_live, doc_live, self.pc, 1,
                pick_box=pbox, active_view=doc_live.ActiveView if doc_live else None
            )
            bounds = clip.get("bounds") if clip else None
            if bounds:
                reg = self.view_model.add_custom_region(bounds, action="Exclude")
                self.view_model.StatusMessage = "Added exclusion region: {}.".format(reg.Name)
                if self.view_model.IsRevitRegionsVisible and doc_live:
                    self.refresh_revit_region_cages(doc_live)
                self.render_3d_viewport(fast_drag=False)
        except Exception as ex:
            self.view_model.StatusMessage = "Add exclude box error: {}".format(ex)

    def do_show_revit_regions(self, uidoc_live, doc_live):
        """Toggles region wireframe bounding cages in the active Revit view."""
        if not doc_live:
            return
        active_v = doc_live.ActiveView
        regions_dicts = [
            {"region_id": r.RegionId, "name": r.Name, "bounds": r.Bounds, "action": r.ActionMode, "action_mode": r.ActionMode}
            for r in self.view_model.ClusterRegions
        ]
        target_enable = not self.view_model.IsRevitRegionsVisible
        self.preview_mgr.toggle_region_boundaries_in_revit(doc_live, active_v, regions_dicts, enable=target_enable)
        self.view_model.IsRevitRegionsVisible = target_enable
        self.view_model.StatusMessage = "Region wireframe boundaries {} in Revit.".format(
            "displayed" if target_enable else "hidden"
        )

    def do_pick_revit_regions(self, uidoc_live, doc_live):
        """Interactively picks region boundaries in Revit to toggle their inclusion/exclusion state."""
        if not uidoc_live or not doc_live:
            return
        active_v = doc_live.ActiveView
        regions_dicts = [
            {"region_id": r.RegionId, "name": r.Name, "bounds": r.Bounds, "action": r.ActionMode, "action_mode": r.ActionMode}
            for r in self.view_model.ClusterRegions
        ]
        if not regions_dicts:
            forms.alert("No regions are currently loaded.", title="No Regions")
            return

        self._dispose_revit_preview_control()
        self.Hide()
        picked_ids = []
        try:
            picked_ids = self.preview_mgr.pick_regions_interactively(uidoc_live, doc_live, active_v, regions_dicts)
        except Exception:
            pass
        finally:
            self.Show()

        if picked_ids:
            for pid in picked_ids:
                reg = next((r for r in self.view_model.ClusterRegions if str(r.RegionId) == str(pid)), None)
                if reg:
                    reg.ActionMode = "Exclude" if reg.ActionMode == "Include" else "Include"
            if self.view_model.IsRevitRegionsVisible:
                self.refresh_revit_region_cages(doc_live)
            self.render_3d_viewport(fast_drag=False)
            self.view_model.StatusMessage = "Toggled {} region(s).".format(len(picked_ids))

    def do_refit_regions(self, uidoc_live, doc_live):
        """Re-runs plane extraction excluding marked exclusion zones, preserving custom user boxes."""
        if not self.last_scan_points:
            forms.alert("Please run 'Scan Active View' first to acquire point cloud points.", title="No Points")
            return

        self.view_model.StatusMessage = "Re-fitting elements with active exclusion zones..."
        try:
            prev_regions = list(self.view_model.ClusterRegions)
            excluded_bounds = self.view_model.get_excluded_region_bounds()

            voxel = float(self.view_model.VoxelResolution or 0.20)
            v_mode_idx = self.view_model.SelectedVisionModeIndex
            v_mode_map = {0: "off", 1: "ollama", 2: "claude"}
            v_mode_str = v_mode_map.get(v_mode_idx, "off")

            scan_params = {
                "voxel_resolution": voxel,
                "min_wall_length": float(self.view_model.MinWallLength or 2.0),
                "max_wall_thickness": float(self.view_model.MaxWallThickness or 2.0),
                "min_confidence": float(self.view_model.MinConfidence or 60.0),
                "vision_mode": v_mode_str,
                "vision_model": self.view_model.VisionModelName,
                "excluded_regions": excluded_bounds,
                "slice_height_ft": float(self.view_model.SliceHeightFt or 2.0),
                "use_slice_intent": bool(self.view_model.UseSliceIntentMode),
                "milestone_elevs_ft": self.view_model.get_slice_elevations_list()
            }
            payload = {
                "points": self.last_scan_points,
                "bounds": list(self.view_model.ScanZones[0].Bounds) if self.view_model.ScanZones else [],
                "raw_count": len(self.last_scan_points),
                "voxel_count": len(self.last_scan_points),
                "voxel_resolution": voxel
            }
            results = run_external_or_inprocess_worker(
                payload, self.revit_catalog, scan_params, venv_python=find_external_python()
            )
            self.last_scan_results = dict(results) if isinstance(results, dict) else {}
            if hasattr(self, "_mri_bitmap_cache") and self._mri_bitmap_cache:
                self._mri_bitmap_cache.clear()
            self.view_model.load_detection_results(results, self.revit_catalog)

            # Preserve ALL regions previously marked "Exclude" (both REG_USER_ and any auto-discovered region
            # toggled to "Exclude" by the user) as well as any "EquipmentBox" overrides (matching by RegionId or
            # bounds if present, or re-adding excluded regions with ActionMode="Exclude" so they remain visible
            # in ClusterRegions and can be toggled back to "Include" anytime!).
            def _bounds_match(b1, b2, tol=0.5):
                if not b1 or not b2 or len(b1) < 6 or len(b2) < 6:
                    return False
                return all(abs(b1[i] - b2[i]) <= tol for i in range(6))

            matched_prev_ids = set()
            for new_r in list(self.view_model.ClusterRegions):
                for old_r in prev_regions:
                    if old_r.ActionMode in ("Exclude", "EquipmentBox"):
                        if new_r.RegionId == old_r.RegionId or _bounds_match(new_r.Bounds, old_r.Bounds):
                            new_r.ActionMode = old_r.ActionMode
                            matched_prev_ids.add(old_r.RegionId)
                            break

            for old_r in prev_regions:
                if old_r.RegionId in matched_prev_ids:
                    continue
                is_user = str(old_r.RegionId).startswith("REG_USER_")
                is_excluded = (old_r.ActionMode == "Exclude")
                is_equipment = (old_r.ActionMode == "EquipmentBox")
                if is_user or is_excluded or is_equipment:
                    if not any(r.RegionId == old_r.RegionId or _bounds_match(r.Bounds, old_r.Bounds) for r in self.view_model.ClusterRegions):
                        old_r._on_action_changed = self.view_model._on_region_action_changed
                        if is_excluded:
                            old_r.ActionMode = "Exclude"
                        elif is_equipment:
                            old_r.ActionMode = "EquipmentBox"
                        self.view_model.ClusterRegions.Add(old_r)
                        self.view_model._on_region_action_changed(old_r)

            png_bytes = render_floorplan_png_bytes(self.last_scan_points, results)
            self.view_model.SlicePreviewImage = bytes_to_bitmap_image(png_bytes)
            self.render_plan_slice_viewport()

            if self.view_model.AutoPreviewAfterScan and doc_live:
                active_v = doc_live.ActiveView
                self.preview_mgr.clear_preview_and_restore(doc_live, active_v)
                self.preview_mgr.create_preview_directshapes(doc_live, self.view_model.build_candidate_dicts(), view=active_v)
                self.view_model.IsIsolateActive = self.preview_mgr.is_isolated

            if self.view_model.IsRevitRegionsVisible and doc_live:
                self.refresh_revit_region_cages(doc_live)

            self.render_3d_viewport(fast_drag=False)
            self.view_model.StatusMessage = "Re-fit complete with {} excluded region(s).".format(len(excluded_bounds))
        except Exception as ex:
            self.view_model.StatusMessage = "Re-fit error: {}".format(ex)

    def do_close_cleanup(self, uidoc_live, doc_live):
        """Cleans up preview DirectShapes and restores view overrides upon window closing."""
        self._dispose_revit_preview_control()
        if self.webgl_server:
            try:
                self.webgl_server.stop()
            except Exception:
                pass
            self.webgl_server = None

        if not doc_live:
            return
        active_view = doc_live.ActiveView if doc_live else None
        try:
            self.preview_mgr.clear_preview_and_restore(doc_live, active_view)
            self.preview_mgr.toggle_region_boundaries_in_revit(doc_live, active_view, [], enable=False)
            if hasattr(self, "_preview_manager") and self._preview_manager:
                self._preview_manager.clear_preview_model_lines(doc_live)
        except Exception:
            pass

        if self.ext_event:
            try:
                self.ext_event.Dispose()
            except Exception:
                pass
            self.ext_event = None


# ══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

_ACTIVE_WINDOW = None


def main():
    global _ACTIVE_WINDOW
    try:
        if _ACTIVE_WINDOW is not None:
            try:
                _ACTIVE_WINDOW.Activate()
                if hasattr(_ACTIVE_WINDOW, "WindowState") and str(_ACTIVE_WINDOW.WindowState) == "Minimized":
                    from System.Windows import WindowState
                    _ACTIVE_WINDOW.WindowState = WindowState.Normal
                return
            except Exception:
                _ACTIVE_WINDOW = None

        pc_elem = get_point_cloud(uidoc, doc)
        xaml_path = os.path.join(os.path.dirname(__file__), "ui.xaml")
        win = ScanToBimWindow(xaml_path, pc_elem)
        _ACTIVE_WINDOW = win

        if HAS_EXTERNAL_EVENT:
            handler = ScanToBimExternalEventHandler(win)
            ext_ev = ExternalEvent.Create(handler)
            win.set_external_event(ext_ev, handler)
            win.Show()
        else:
            win.set_external_event(None, ScanToBimExternalEventHandler(win))
            win.ShowDialog()
            _ACTIVE_WINDOW = None

    except Exception as ex:
        _ACTIVE_WINDOW = None
        forms.alert(
            "Unexpected error launching Scan to BIM workbench:\n\n{}".format(traceback.format_exc()),
            title="Scan to BIM Error"
        )


if __name__ == "__main__":
    main()
