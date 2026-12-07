# -*- coding: utf-8 -*-
"""
Scan-to-BIM Workbench Data Model & ViewModel.
Strict MVVM implementation using INotifyPropertyChanged.
Adheres strictly to .agents/AGENTS.md and WPF binding specifications.
"""

import math
import re
import sys

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("System.Core")
    clr.AddReference("PresentationCore")
    clr.AddReference("PresentationFramework")
    clr.AddReference("WindowsBase")
    from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
    from System.Collections.ObjectModel import ObservableCollection
    from System.Windows.Media import SolidColorBrush, Colors, Color as WpfColor
except ImportError:
    class INotifyPropertyChanged(object):
        pass

    class PropertyChangedEventArgs(object):
        def __init__(self, name):
            self.PropertyName = name

    class _TypedObservableCollection(list):
        def __init__(self, items=None):
            list.__init__(self)
            if items:
                for item in items:
                    self.Add(item)

        def Add(self, item):
            list.append(self, item)

        def append(self, item):
            raise AttributeError("'ObservableCollection' object has no attribute 'append'; use 'Add'")

        def Clear(self):
            del self[:]

        def Remove(self, item):
            list.remove(self, item)

        @property
        def Count(self):
            return len(self)

    class _ObservableCollectionFactory(object):
        def __getitem__(self, item):
            return _TypedObservableCollection

        def __call__(self, *args, **kwargs):
            raise SystemError("No callable method.")

    ObservableCollection = _ObservableCollectionFactory()

    class SolidColorBrush(object):
        def __init__(self, color=None):
            self.Color = color

    class Colors(object):
        Black = "Black"
        White = "White"

    class WpfColor(object):
        @staticmethod
        def FromRgb(r, g, b):
            return (r, g, b)

        @staticmethod
        def FromArgb(a, r, g, b):
            return (a, r, g, b)


def make_observable_collection(items=None):
    """Creates a .NET-compatible ObservableCollection[object] and populates via .Add()."""
    col = ObservableCollection[object]()
    if items:
        for item in items:
            col.Add(item)
    return col


def hex_to_brush(hex_str):
    """Converts a hex color string (#RRGGBB or #AARRGGBB) into a SolidColorBrush."""
    try:
        hex_clean = hex_str.lstrip('#')
        if len(hex_clean) == 6:
            r = int(hex_clean[0:2], 16)
            g = int(hex_clean[2:4], 16)
            b = int(hex_clean[4:6], 16)
            return SolidColorBrush(WpfColor.FromRgb(r, g, b))
        elif len(hex_clean) == 8:
            a = int(hex_clean[0:2], 16)
            r = int(hex_clean[2:4], 16)
            g = int(hex_clean[4:6], 16)
            b = int(hex_clean[6:8], 16)
            return SolidColorBrush(WpfColor.FromArgb(a, r, g, b))
        return SolidColorBrush(Colors.Black)
    except Exception:
        try:
            return SolidColorBrush(Colors.Black)
        except Exception:
            return None


# Default semantic category brush colors
CATEGORY_COLORS = {
    "Levels": "#3B82F6",    # Blue
    "Walls": "#F97316",     # Orange
    "Floors": "#0D9488",    # Teal
    "Ceilings": "#8B5CF6",  # Violet
    "Neutral": "#111827"    # Dark Slate / Black
}

# Sub-category semantic colors for Wall classification
WALL_SUBCATEGORY_COLORS = {
    "Full Walls": "#0078D7",
    "Low / Parapet / Stepped Walls": "#06B6D4",
    "Ceiling Soffits / Bulkheads": "#F59E0B",
    "Equipment / Clutter Boxes": "#9CA3AF"
}

# Semantic colors for region action modes
REGION_ACTION_COLORS = {
    "Include": "#10B981",       # Green
    "Exclude": "#EF4444",       # Red
    "EquipmentBox": "#A855F7"   # Purple
}


class ViewModelBase(INotifyPropertyChanged):
    """Base class for ViewModels implementing INotifyPropertyChanged."""
    def __init__(self):
        self._property_changed_handlers = []

    def add_PropertyChanged(self, handler):
        self._property_changed_handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._property_changed_handlers:
            self._property_changed_handlers.remove(handler)

    def OnPropertyChanged(self, property_name):
        args = PropertyChangedEventArgs(property_name)
        for handler in list(self._property_changed_handlers):
            try:
                handler(self, args)
            except Exception:
                pass


class RevitTypeOption(ViewModelBase):
    """Wraps a Revit ElementType or Level for ComboBox binding."""
    def __init__(self, type_id, name, metric_val=0.0):
        ViewModelBase.__init__(self)
        self._id = type_id
        self._name = str(name or "")
        self._metric_val = float(metric_val or 0.0)

    @property
    def Id(self):
        return self._id

    @Id.setter
    def Id(self, value):
        self._id = value
        self.OnPropertyChanged("Id")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = str(value or "")
        self.OnPropertyChanged("Name")
        self.OnPropertyChanged("DisplayText")

    @property
    def MetricValue(self):
        return self._metric_val

    @MetricValue.setter
    def MetricValue(self, value):
        self._metric_val = float(value or 0.0)
        self.OnPropertyChanged("MetricValue")
        self.OnPropertyChanged("DisplayText")

    @property
    def DisplayText(self):
        if self._metric_val and abs(self._metric_val) > 0.0001:
            return "{} ({:.2f} ft)".format(self._name, self._metric_val)
        return self._name

    def __str__(self):
        return self.DisplayText


class ScanZoneItem(ViewModelBase):
    """Represents a spatial macro-zone or bounding volume for targeted scanning and view creation."""
    def __init__(self, zone_id, name, bounds=None):
        ViewModelBase.__init__(self)
        self._zone_id = zone_id
        self._name = str(name or "Zone")
        self._bounds = list(bounds) if bounds is not None else [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]

    @property
    def ZoneId(self):
        return self._zone_id

    @ZoneId.setter
    def ZoneId(self, value):
        self._zone_id = value
        self.OnPropertyChanged("ZoneId")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = str(value or "")
        self.OnPropertyChanged("Name")
        self.OnPropertyChanged("DisplayText")

    @property
    def Bounds(self):
        return self._bounds

    @Bounds.setter
    def Bounds(self, value):
        self._bounds = list(value) if value is not None else [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]
        self.OnPropertyChanged("Bounds")
        self.OnPropertyChanged("DisplayText")

    @property
    def DisplayText(self):
        if self._bounds and len(self._bounds) >= 6:
            return "{} (Z: {:+.1f}' to {:+.1f}')".format(self._name, self._bounds[4], self._bounds[5])
        return self._name

    def __str__(self):
        return self.DisplayText


class RegionItem(ViewModelBase):
    """Represents a spatial cluster or user-defined bounding region for inclusion/exclusion."""
    def __init__(self, region_id, name, bounds=None, point_count=0,
                 action_mode="Include", classification="Cluster", on_action_changed=None):
        ViewModelBase.__init__(self)
        self._region_id = region_id
        self._name = str(name or "Region")
        self._bounds = list(bounds) if bounds is not None else [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]
        self._point_count = int(point_count or 0)
        self._action_mode = str(action_mode or "Include")
        self._classification = str(classification or "Cluster")
        self._on_action_changed = on_action_changed
        self._assigned_color_brush = hex_to_brush(REGION_ACTION_COLORS.get(self._action_mode, "#10B981"))

    @property
    def RegionId(self):
        return self._region_id

    @RegionId.setter
    def RegionId(self, value):
        self._region_id = value
        self.OnPropertyChanged("RegionId")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = str(value or "")
        self.OnPropertyChanged("Name")
        self.OnPropertyChanged("DisplayText")

    @property
    def Classification(self):
        return self._classification

    @Classification.setter
    def Classification(self, value):
        self._classification = str(value or "Cluster")
        self.OnPropertyChanged("Classification")

    @property
    def ActionMode(self):
        return self._action_mode

    @ActionMode.setter
    def ActionMode(self, value):
        new_mode = str(value or "Include")
        if self._action_mode == new_mode:
            return
        self._action_mode = new_mode
        self.AssignedColorBrush = hex_to_brush(REGION_ACTION_COLORS.get(new_mode, "#10B981"))
        self.OnPropertyChanged("ActionMode")
        self.OnPropertyChanged("IsIncluded")
        if self._on_action_changed:
            self._on_action_changed(self)

    @property
    def IsIncluded(self):
        return self._action_mode == "Include"

    @IsIncluded.setter
    def IsIncluded(self, value):
        self.ActionMode = "Include" if bool(value) else "Exclude"

    @property
    def PointCount(self):
        return self._point_count

    @PointCount.setter
    def PointCount(self, value):
        self._point_count = int(value or 0)
        self.OnPropertyChanged("PointCount")
        self.OnPropertyChanged("DisplayText")

    @property
    def Bounds(self):
        return self._bounds

    @Bounds.setter
    def Bounds(self, value):
        self._bounds = list(value) if value is not None else [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]
        self.OnPropertyChanged("Bounds")
        self.OnPropertyChanged("DimensionsText")
        self.OnPropertyChanged("DisplayText")

    @property
    def DimensionsText(self):
        if self._bounds and len(self._bounds) >= 6:
            dx = abs(self._bounds[1] - self._bounds[0])
            dy = abs(self._bounds[3] - self._bounds[2])
            dz = abs(self._bounds[5] - self._bounds[4])
            return "{:.1f}' x {:.1f}' x {:.1f}'".format(dx, dy, dz)
        return ""

    @DimensionsText.setter
    def DimensionsText(self, value):
        pass

    @property
    def AssignedColorBrush(self):
        return self._assigned_color_brush

    @AssignedColorBrush.setter
    def AssignedColorBrush(self, value):
        self._assigned_color_brush = value
        self.OnPropertyChanged("AssignedColorBrush")

    @property
    def DisplayText(self):
        if self._point_count > 0:
            return "{} ({:,} pts)".format(self._name, self._point_count)
        return self._name

    @DisplayText.setter
    def DisplayText(self, value):
        pass

    def __str__(self):
        return self.DisplayText


class PlanSliceItem(ViewModelBase):
    """Represents a horizontal plan-cut slice with wall lines, loops, and equipment counts."""
    def __init__(self, slice_id="", name="", z_min_ft=0.0, z_max_ft=0.0,
                 point_count=0, wall_line_count=0, loop_count=0, equipment_count=0,
                 slice_data=None):
        ViewModelBase.__init__(self)
        self._slice_id = str(slice_id or "")
        self._name = str(name or "")
        self._z_min_ft = float(z_min_ft or 0.0)
        self._z_max_ft = float(z_max_ft or 0.0)
        self._point_count = int(point_count or 0)
        self._wall_line_count = int(wall_line_count or 0)
        self._loop_count = int(loop_count or 0)
        self._equipment_count = int(equipment_count or 0)
        self._slice_data = dict(slice_data or {})
        self._display_summary = "{} Walls | {} Loops | {} pts".format(
            self._wall_line_count, self._loop_count, self._point_count
        )

    @property
    def SliceId(self):
        return self._slice_id

    @SliceId.setter
    def SliceId(self, value):
        self._slice_id = str(value or "")
        self.OnPropertyChanged("SliceId")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = str(value or "")
        self.OnPropertyChanged("Name")

    @property
    def ZMinFt(self):
        return self._z_min_ft

    @ZMinFt.setter
    def ZMinFt(self, value):
        self._z_min_ft = float(value or 0.0)
        self.OnPropertyChanged("ZMinFt")

    @property
    def ZMaxFt(self):
        return self._z_max_ft

    @ZMaxFt.setter
    def ZMaxFt(self, value):
        self._z_max_ft = float(value or 0.0)
        self.OnPropertyChanged("ZMaxFt")

    @property
    def PointCount(self):
        return self._point_count

    @PointCount.setter
    def PointCount(self, value):
        self._point_count = int(value or 0)
        self.OnPropertyChanged("PointCount")
        self._update_display_summary()

    @property
    def WallLineCount(self):
        return self._wall_line_count

    @WallLineCount.setter
    def WallLineCount(self, value):
        self._wall_line_count = int(value or 0)
        self.OnPropertyChanged("WallLineCount")
        self._update_display_summary()

    @property
    def LoopCount(self):
        return self._loop_count

    @LoopCount.setter
    def LoopCount(self, value):
        self._loop_count = int(value or 0)
        self.OnPropertyChanged("LoopCount")
        self._update_display_summary()

    @property
    def EquipmentCount(self):
        return self._equipment_count

    @EquipmentCount.setter
    def EquipmentCount(self, value):
        self._equipment_count = int(value or 0)
        self.OnPropertyChanged("EquipmentCount")

    def _update_display_summary(self):
        self._display_summary = "{} Walls | {} Loops | {} pts".format(
            self._wall_line_count, self._loop_count, self._point_count
        )
        self.OnPropertyChanged("DisplaySummary")

    @property
    def DisplaySummary(self):
        return self._display_summary

    @DisplaySummary.setter
    def DisplaySummary(self, value):
        self._display_summary = str(value or "")
        self.OnPropertyChanged("DisplaySummary")

    @property
    def SliceData(self):
        return self._slice_data

    @SliceData.setter
    def SliceData(self, value):
        self._slice_data = dict(value or {})
        self.OnPropertyChanged("SliceData")

    def __str__(self):
        return "{} ({})".format(self._name, self._display_summary)


class ClosedLoopItem(ViewModelBase):
    """Represents a 2D closed polygon loop (room/space footprint) extracted from plan slice."""
    def __init__(self, loop_id="", name="", area_sqft=0.0, center_text="",
                 bounds_text="", z_range_text="", equipment_count=0, vertices=None):
        ViewModelBase.__init__(self)
        self._loop_id = str(loop_id or "")
        self._name = str(name or "")
        self._area_sqft = float(area_sqft or 0.0)
        self._center_text = str(center_text or "")
        self._bounds_text = str(bounds_text or "")
        self._z_range_text = str(z_range_text or "")
        self._equipment_count = int(equipment_count or 0)
        self._vertices = list(vertices or [])

    @property
    def LoopId(self):
        return self._loop_id

    @LoopId.setter
    def LoopId(self, value):
        self._loop_id = str(value or "")
        self.OnPropertyChanged("LoopId")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = str(value or "")
        self.OnPropertyChanged("Name")

    @property
    def AreaSqFt(self):
        return self._area_sqft

    @AreaSqFt.setter
    def AreaSqFt(self, value):
        self._area_sqft = float(value or 0.0)
        self.OnPropertyChanged("AreaSqFt")

    @property
    def CenterText(self):
        return self._center_text

    @CenterText.setter
    def CenterText(self, value):
        self._center_text = str(value or "")
        self.OnPropertyChanged("CenterText")

    @property
    def BoundsText(self):
        return self._bounds_text

    @BoundsText.setter
    def BoundsText(self, value):
        self._bounds_text = str(value or "")
        self.OnPropertyChanged("BoundsText")

    @property
    def ZRangeText(self):
        return self._z_range_text

    @ZRangeText.setter
    def ZRangeText(self, value):
        self._z_range_text = str(value or "")
        self.OnPropertyChanged("ZRangeText")

    @property
    def EquipmentCount(self):
        return self._equipment_count

    @EquipmentCount.setter
    def EquipmentCount(self, value):
        self._equipment_count = int(value or 0)
        self.OnPropertyChanged("EquipmentCount")

    @property
    def Vertices(self):
        return self._vertices

    @Vertices.setter
    def Vertices(self, value):
        self._vertices = list(value or [])
        self.OnPropertyChanged("Vertices")

    def __str__(self):
        return "{} ({:.1f} sq ft)".format(self._name, self._area_sqft)


def parse_closed_loop_item(l_data, idx=1, z_min=0.0, z_max=0.0):
    """Safely converts a loop dictionary or ClosedLoopItem into a ClosedLoopItem."""
    if isinstance(l_data, ClosedLoopItem):
        return l_data
    if not isinstance(l_data, dict):
        return ClosedLoopItem(
            loop_id="LOOP_{}".format(idx),
            name="Loop {}".format(idx)
        )
    lid = str(l_data.get("loop_id", l_data.get("id", "LOOP_{}".format(idx))))
    name = str(l_data.get("name", "Loop {}".format(idx)))
    try:
        area = float(l_data.get("area_sqft", l_data.get("area", 0.0)) or 0.0)
    except (ValueError, TypeError):
        area = 0.0

    center_text = str(l_data.get("center_text", ""))
    if not center_text and "center" in l_data:
        c = l_data["center"]
        if isinstance(c, (list, tuple)) and len(c) >= 2:
            try:
                center_text = "({:.1f}', {:.1f}')".format(float(c[0]), float(c[1]))
            except (ValueError, TypeError):
                center_text = ""

    bounds_text = str(l_data.get("bounds_text", ""))
    if not bounds_text and "bounds" in l_data:
        b = l_data["bounds"]
        if isinstance(b, (list, tuple)) and len(b) >= 4:
            try:
                bounds_text = "[{:.1f}..{:.1f}] x [{:.1f}..{:.1f}]".format(
                    float(b[0]), float(b[1]), float(b[2]), float(b[3])
                )
            except (ValueError, TypeError):
                bounds_text = ""

    z_range_text = str(l_data.get("z_range_text", ""))
    if not z_range_text:
        try:
            z0 = float(l_data.get("z_min_ft", l_data.get("z_min", z_min)) or 0.0)
            z1 = float(l_data.get("z_max_ft", l_data.get("z_max", z_max)) or 0.0)
            z_range_text = "{:+.1f}' to {:+.1f}'".format(z0, z1)
        except (ValueError, TypeError):
            z_range_text = ""

    try:
        eq_cnt = int(l_data.get("equipment_count", 0) or 0)
    except (ValueError, TypeError):
        eq_cnt = 0

    vertices = list(l_data.get("vertices", []))
    return ClosedLoopItem(
        loop_id=lid,
        name=name,
        area_sqft=area,
        center_text=center_text,
        bounds_text=bounds_text,
        z_range_text=z_range_text,
        equipment_count=eq_cnt,
        vertices=vertices
    )


def parse_plan_slice_item(s_data, idx=1):
    """Safely converts a slice dictionary or PlanSliceItem into a PlanSliceItem."""
    if isinstance(s_data, PlanSliceItem):
        return s_data
    if not isinstance(s_data, dict):
        return PlanSliceItem(
            slice_id="SLICE_{}".format(idx),
            name="Slice {}".format(idx)
        )
    sid = str(s_data.get("slice_id", s_data.get("id", "SLICE_{}".format(idx))))
    sname = str(s_data.get("name", "Slice {}".format(idx)))
    try:
        z_min = float(s_data.get("z_min_ft", s_data.get("z_min", 0.0)) or 0.0)
    except (ValueError, TypeError):
        z_min = 0.0
    try:
        z_max = float(s_data.get("z_max_ft", s_data.get("z_max", 0.0)) or 0.0)
    except (ValueError, TypeError):
        z_max = 0.0
    try:
        pts = int(s_data.get("point_count", s_data.get("points_count", 0)) or 0)
    except (ValueError, TypeError):
        pts = 0
    try:
        walls = int(s_data.get("wall_line_count", s_data.get("walls_count", len(s_data.get("wall_lines", [])))) or 0)
    except (ValueError, TypeError):
        walls = 0
    try:
        loops = int(s_data.get("loop_count", s_data.get("loops_count", len(s_data.get("loops", [])))) or 0)
    except (ValueError, TypeError):
        loops = 0
    try:
        eq = int(s_data.get("equipment_count", 0) or 0)
    except (ValueError, TypeError):
        eq = 0

    return PlanSliceItem(
        slice_id=sid,
        name=sname,
        z_min_ft=z_min,
        z_max_ft=z_max,
        point_count=pts,
        wall_line_count=walls,
        loop_count=loops,
        equipment_count=eq,
        slice_data=s_data
    )


class NodeBase(ViewModelBase):
    """Base TreeView node supporting reactive checkboxes and color aggregation."""
    def __init__(self, name, node_type="Item"):
        ViewModelBase.__init__(self)
        self._name = name
        self._node_type = node_type
        self._count = 0
        self._display_summary = ""
        self._font_weight = "Normal"
        self._is_checked = True
        self._is_selected = False
        self._is_expanded = True
        self._children = make_observable_collection()
        self._grid_rows = make_observable_collection()
        self._assigned_color_brush = hex_to_brush(CATEGORY_COLORS["Neutral"])

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = value
        self.OnPropertyChanged("Name")

    @property
    def NodeType(self):
        return self._node_type

    @NodeType.setter
    def NodeType(self, value):
        self._node_type = value
        self.OnPropertyChanged("NodeType")

    @property
    def Count(self):
        return self._count

    @Count.setter
    def Count(self, value):
        self._count = value
        self.OnPropertyChanged("Count")

    @property
    def DisplaySummary(self):
        return self._display_summary

    @DisplaySummary.setter
    def DisplaySummary(self, value):
        self._display_summary = value
        self.OnPropertyChanged("DisplaySummary")

    @property
    def FontWeight(self):
        return self._font_weight

    @FontWeight.setter
    def FontWeight(self, value):
        self._font_weight = value
        self.OnPropertyChanged("FontWeight")

    @property
    def IsChecked(self):
        return self._is_checked

    @IsChecked.setter
    def IsChecked(self, value):
        self._is_checked = value
        self.OnPropertyChanged("IsChecked")

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, value):
        self._is_selected = value
        self.OnPropertyChanged("IsSelected")

    @property
    def IsExpanded(self):
        return self._is_expanded

    @IsExpanded.setter
    def IsExpanded(self, value):
        self._is_expanded = value
        self.OnPropertyChanged("IsExpanded")

    @property
    def Children(self):
        return self._children

    @Children.setter
    def Children(self, value):
        self._children = value
        self.OnPropertyChanged("Children")

    @property
    def GridRows(self):
        return self._grid_rows

    @GridRows.setter
    def GridRows(self, value):
        self._grid_rows = value
        self.OnPropertyChanged("GridRows")

    @property
    def AssignedColorBrush(self):
        return self._assigned_color_brush

    @AssignedColorBrush.setter
    def AssignedColorBrush(self, value):
        self._assigned_color_brush = value
        self.OnPropertyChanged("AssignedColorBrush")


class CategoryNode(NodeBase):
    """Top-level category node in TreeView (e.g. Walls, Floors, Ceilings, Levels)."""
    def __init__(self, name, default_color_hex=None, on_change_callback=None):
        NodeBase.__init__(self, name, node_type="Category")
        self._font_weight = "Bold"
        self._default_hex = default_color_hex or CATEGORY_COLORS.get(name, CATEGORY_COLORS["Neutral"])
        self._assigned_color_brush = hex_to_brush(self._default_hex)
        self._on_change_callback = on_change_callback
        self._suppress_child_updates = False

    @property
    def GridRows(self):
        """Aggregates all CandidateElementItems across child FamilyTypeNodes."""
        rows = make_observable_collection()
        for ftype_node in self._children:
            for item in ftype_node.GridRows:
                rows.Add(item)
        return rows

    @property
    def IsChecked(self):
        return self._is_checked

    @IsChecked.setter
    def IsChecked(self, value):
        if self._is_checked == value:
            return
        self._is_checked = value
        self.OnPropertyChanged("IsChecked")

        if not self._suppress_child_updates and value is not None:
            self._suppress_child_updates = True
            try:
                for ftype in self._children:
                    ftype.IsChecked = bool(value)
            finally:
                self._suppress_child_updates = False

        self.update_aggregation()
        if self._on_change_callback:
            self._on_change_callback()

    def update_aggregation(self):
        """Evaluates state of child family types and updates count, summary, and color."""
        total_items = 0
        checked_items = 0
        has_true = False
        has_false = False

        for ftype in self._children:
            total_items += len(ftype.GridRows)
            for item in ftype.GridRows:
                if item.IsChecked:
                    checked_items += 1
                    has_true = True
                else:
                    has_false = True

        self._count = total_items
        self._display_summary = "({}/{} ready)".format(checked_items, total_items)
        self.OnPropertyChanged("Count")
        self.OnPropertyChanged("DisplaySummary")

        # Checkbox state synchronization
        if not self._suppress_child_updates:
            self._suppress_child_updates = True
            try:
                if total_items == 0 or not has_true:
                    self._is_checked = False
                elif not has_false:
                    self._is_checked = True
                else:
                    self._is_checked = None  # Mixed / Indeterminate
                self.OnPropertyChanged("IsChecked")
            finally:
                self._suppress_child_updates = False

        # Color aggregation: uniform category color if all checked or consistent, else neutral
        if has_true and not has_false:
            self.AssignedColorBrush = hex_to_brush(self._default_hex)
        elif has_true and has_false:
            self.AssignedColorBrush = hex_to_brush(CATEGORY_COLORS["Neutral"])
        else:
            self.AssignedColorBrush = hex_to_brush(self._default_hex)


class FamilyTypeNode(NodeBase):
    """Grouping node for specific Revit element types (e.g. Generic - 8")."""
    def __init__(self, name, category_node, on_change_callback=None):
        NodeBase.__init__(self, name, node_type="FamilyType")
        self._category_node = category_node
        self._on_change_callback = on_change_callback
        self._suppress_child_updates = False
        self._default_hex = category_node._default_hex if category_node else CATEGORY_COLORS["Neutral"]
        self._assigned_color_brush = hex_to_brush(self._default_hex)

    @property
    def IsChecked(self):
        return self._is_checked

    @IsChecked.setter
    def IsChecked(self, value):
        if self._is_checked == value:
            return
        self._is_checked = value
        self.OnPropertyChanged("IsChecked")

        if not self._suppress_child_updates and value is not None:
            self._suppress_child_updates = True
            try:
                for item in self._grid_rows:
                    item.IsChecked = bool(value)
            finally:
                self._suppress_child_updates = False

        self.update_aggregation()
        if self._category_node:
            self._category_node.update_aggregation()
        if self._on_change_callback:
            self._on_change_callback()

    def update_aggregation(self):
        """Evaluates state of child items and updates count, summary, and color."""
        total = len(self._grid_rows)
        checked = sum(1 for item in self._grid_rows if item.IsChecked)

        self._count = total
        self._display_summary = "({}/{})".format(checked, total)
        self.OnPropertyChanged("Count")
        self.OnPropertyChanged("DisplaySummary")

        if not self._suppress_child_updates:
            self._suppress_child_updates = True
            try:
                if total == 0 or checked == 0:
                    self._is_checked = False
                elif checked == total:
                    self._is_checked = True
                else:
                    self._is_checked = None  # Mixed
                self.OnPropertyChanged("IsChecked")
            finally:
                self._suppress_child_updates = False

        if checked == total and total > 0:
            self.AssignedColorBrush = hex_to_brush(self._default_hex)
        elif checked > 0:
            self.AssignedColorBrush = hex_to_brush(CATEGORY_COLORS["Neutral"])
        else:
            self.AssignedColorBrush = hex_to_brush(self._default_hex)


class CandidateElementItem(ViewModelBase):
    """Represents a single detected element row in the workbench DataGrid."""
    def __init__(self, uid, category_name, name, detection_mode="RANSAC Plane",
                 confidence=85.0, raw_data=None, on_checked_changed=None):
        ViewModelBase.__init__(self)
        self._element_uid = uid
        self._category_name = category_name
        self._name = name
        self._subcategory_name = "Standard"
        self._base_offset_ft = 0.0
        self._detection_mode = detection_mode
        self._is_checked = True
        self._confidence_pct = "{:.0f}%".format(confidence) if isinstance(confidence, (int, float)) else str(confidence)
        self._dimensions_text = ""
        self._thickness_ft = 0.0
        self._elevation_ft = 0.0
        self._available_types = make_observable_collection()
        self._selected_revit_type = None
        self._available_levels = make_observable_collection()
        self._selected_base_level = None
        self._selected_top_level = None
        self._location_line_mode = "WallCenterline"
        default_hex = CATEGORY_COLORS.get(category_name, CATEGORY_COLORS["Neutral"])
        self._assigned_color_brush = hex_to_brush(default_hex)
        self._preview_element_id = None
        self._raw_data = raw_data or {}
        self._on_checked_changed = on_checked_changed
        self._parent_node = None

    @property
    def ElementUid(self):
        return self._element_uid

    @ElementUid.setter
    def ElementUid(self, value):
        self._element_uid = value
        self.OnPropertyChanged("ElementUid")

    @property
    def CategoryName(self):
        return self._category_name

    @CategoryName.setter
    def CategoryName(self, value):
        self._category_name = value
        self.OnPropertyChanged("CategoryName")

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        self._name = value
        self.OnPropertyChanged("Name")

    @property
    def DetectionMode(self):
        return self._detection_mode

    @DetectionMode.setter
    def DetectionMode(self, value):
        self._detection_mode = value
        self.OnPropertyChanged("DetectionMode")

    @property
    def IsChecked(self):
        return self._is_checked

    @IsChecked.setter
    def IsChecked(self, value):
        val_bool = bool(value)
        if self._is_checked == val_bool:
            return
        self._is_checked = val_bool
        self.OnPropertyChanged("IsChecked")
        if self._on_checked_changed:
            self._on_checked_changed(self)
        if self._parent_node:
            self._parent_node.update_aggregation()
            if self._parent_node._category_node:
                self._parent_node._category_node.update_aggregation()

    @property
    def ConfidencePct(self):
        return self._confidence_pct

    @ConfidencePct.setter
    def ConfidencePct(self, value):
        self._confidence_pct = value
        self.OnPropertyChanged("ConfidencePct")

    @property
    def DimensionsText(self):
        return self._dimensions_text

    @DimensionsText.setter
    def DimensionsText(self, value):
        self._dimensions_text = value
        self.OnPropertyChanged("DimensionsText")

    @property
    def ThicknessFt(self):
        return self._thickness_ft

    @ThicknessFt.setter
    def ThicknessFt(self, value):
        self._thickness_ft = float(value or 0.0)
        self.OnPropertyChanged("ThicknessFt")

    @property
    def ElevationFt(self):
        return self._elevation_ft

    @ElevationFt.setter
    def ElevationFt(self, value):
        self._elevation_ft = float(value or 0.0)
        self.OnPropertyChanged("ElevationFt")

    @property
    def SubCategoryName(self):
        return self._subcategory_name

    @SubCategoryName.setter
    def SubCategoryName(self, value):
        self._subcategory_name = str(value or "Standard")
        self.OnPropertyChanged("SubCategoryName")

    @property
    def BaseOffsetFt(self):
        return self._base_offset_ft

    @BaseOffsetFt.setter
    def BaseOffsetFt(self, value):
        self._base_offset_ft = float(value or 0.0)
        self.OnPropertyChanged("BaseOffsetFt")

    @property
    def AvailableTypes(self):
        return self._available_types

    @AvailableTypes.setter
    def AvailableTypes(self, value):
        self._available_types = value
        self.OnPropertyChanged("AvailableTypes")

    @property
    def SelectedRevitType(self):
        return self._selected_revit_type

    @SelectedRevitType.setter
    def SelectedRevitType(self, value):
        self._selected_revit_type = value
        self.OnPropertyChanged("SelectedRevitType")

    @property
    def AvailableLevels(self):
        return self._available_levels

    @AvailableLevels.setter
    def AvailableLevels(self, value):
        self._available_levels = value
        self.OnPropertyChanged("AvailableLevels")

    @property
    def SelectedBaseLevel(self):
        return self._selected_base_level

    @SelectedBaseLevel.setter
    def SelectedBaseLevel(self, value):
        self._selected_base_level = value
        self.OnPropertyChanged("SelectedBaseLevel")

    @property
    def SelectedTopLevel(self):
        return self._selected_top_level

    @SelectedTopLevel.setter
    def SelectedTopLevel(self, value):
        self._selected_top_level = value
        self.OnPropertyChanged("SelectedTopLevel")

    @property
    def LocationLineMode(self):
        return self._location_line_mode

    @LocationLineMode.setter
    def LocationLineMode(self, value):
        self._location_line_mode = value
        self.OnPropertyChanged("LocationLineMode")

    @property
    def AssignedColorBrush(self):
        return self._assigned_color_brush

    @AssignedColorBrush.setter
    def AssignedColorBrush(self, value):
        self._assigned_color_brush = value
        self.OnPropertyChanged("AssignedColorBrush")

    @property
    def PreviewElementId(self):
        return self._preview_element_id

    @PreviewElementId.setter
    def PreviewElementId(self, value):
        self._preview_element_id = value
        self.OnPropertyChanged("PreviewElementId")

    @property
    def RawData(self):
        return self._raw_data

    @RawData.setter
    def RawData(self, value):
        self._raw_data = value or {}

    def to_bake_dict(self):
        """Returns resolved bake parameters ready for Revit transaction execution."""
        out = dict(self._raw_data)
        out.update({
            "uid": self.ElementUid,
            "category": self.CategoryName,
            "name": self.Name,
            "wall_subcategory": self.SubCategoryName,
            "base_offset_ft": self.BaseOffsetFt,
            "base_elevation_ft": self.ElevationFt,
            "checked": bool(self.IsChecked),
            "is_checked": bool(self.IsChecked),
            "matched_type_id": self.SelectedRevitType.Id if self.SelectedRevitType else None,
            "matched_type_name": self.SelectedRevitType.Name if self.SelectedRevitType else "",
            "type_id": self.SelectedRevitType.Id if self.SelectedRevitType else None,
            "type_name": self.SelectedRevitType.Name if self.SelectedRevitType else "",
            "matched_base_level_id": self.SelectedBaseLevel.Id if self.SelectedBaseLevel else None,
            "base_level_id": self.SelectedBaseLevel.Id if self.SelectedBaseLevel else None,
            "matched_top_level_id": self.SelectedTopLevel.Id if self.SelectedTopLevel else None,
            "top_level_id": self.SelectedTopLevel.Id if self.SelectedTopLevel else None,
            "matched_level_id": self.SelectedBaseLevel.Id if self.SelectedBaseLevel else (self.SelectedRevitType.Id if self.CategoryName == "Levels" else None),
            "location_line": self.LocationLineMode,
            "thickness_ft": self.ThicknessFt,
            "elevation_ft": self.ElevationFt,
            "confidence": self.ConfidencePct
        })
        return out


VALID_WALL_SIDE_MODES = (
    "Centerline",
    "Finish Face: Exterior",
    "Finish Face: Interior"
)


def _parse_wall_type_inches(name_str):
    """Extracts nominal wall thickness in inches from a Revit WallType name."""
    if not name_str:
        return None
    s = str(name_str)
    # Match fractional inches like '4 1/2"' or '4-1/2"'
    m_frac = re.search(r'(\d+)\s*[-\s]\s*(\d+)\s*/\s*(\d+)\s*(?:"|in\b)?', s, re.IGNORECASE)
    if m_frac:
        try:
            whole = float(m_frac.group(1))
            num = float(m_frac.group(2))
            den = float(m_frac.group(3))
            if den > 0.0:
                return whole + (num / den)
        except (ValueError, TypeError):
            pass
    # Match explicit inches like '6"', '8"', '5.5"'
    m_in = re.search(r'(\d+(?:\.\d+)?)\s*(?:"|in\b)', s, re.IGNORECASE)
    if m_in:
        try:
            return float(m_in.group(1))
        except (ValueError, TypeError):
            pass
    # Fallback: first numeric token
    m_num = re.search(r'(\d+(?:\.\d+)?)', s)
    if m_num:
        try:
            return float(m_num.group(1))
        except (ValueError, TypeError):
            pass
    return None


def _match_wall_type_name_by_thickness(thickness_in, wall_type_names):
    """Returns the wall type name whose nominal thickness best matches thickness_in."""
    names = list(wall_type_names or [])
    if not names:
        return ""
    try:
        target_in = float(thickness_in or 0.0)
    except (ValueError, TypeError):
        target_in = 0.0
    if target_in <= 0.0:
        return str(names[0])

    best_name = str(names[0])
    best_diff = float("inf")
    for wname in names:
        parsed = _parse_wall_type_inches(wname)
        if parsed is None:
            continue
        diff = abs(parsed - target_in)
        if diff < best_diff:
            best_diff = diff
            best_name = str(wname)
    return best_name


class PreviewLineItem(ViewModelBase):
    """Represents a categorized preview line/element at the reference cut plane."""
    def __init__(self, raw_dict=None, wall_type_names=None):
        ViewModelBase.__init__(self)
        self._raw = dict(raw_dict or {})
        if "is_approved" in self._raw:
            self._is_approved = bool(self._raw["is_approved"])
        elif "approved" in self._raw:
            self._is_approved = bool(self._raw["approved"])
        else:
            self._is_approved = True
        self._raw["is_approved"] = self._is_approved
        self._raw["approved"] = self._is_approved

        try:
            self._persistence_pct = float(
                self._raw.get("persistence_pct", self._raw.get("confidence_pct", self._raw.get("confidence", 0.0))) or 0.0
            )
        except (ValueError, TypeError):
            self._persistence_pct = 0.0

        wt_list = [str(n) for n in (wall_type_names or []) if n]
        self._wall_type_names = make_observable_collection(wt_list)

        wt_name = str(self._raw.get("wall_type_name", "") or "")
        if not wt_name and wt_list:
            val_in = self._raw.get("thickness_in")
            if val_in is None:
                val_in = self._raw.get("nominal_in")
            if val_in is None and "thickness_ft" in self._raw:
                try:
                    val_in = float(self._raw.get("thickness_ft", 0.0) or 0.0) * 12.0
                except (ValueError, TypeError):
                    val_in = 0.0
            wt_name = _match_wall_type_name_by_thickness(val_in, wt_list)
        self._selected_wall_type_name = wt_name
        self._raw["wall_type_name"] = self._selected_wall_type_name

        side_mode = str(self._raw.get("wall_side_mode", "Centerline") or "Centerline")
        if side_mode not in VALID_WALL_SIDE_MODES:
            side_mode = "Centerline"
        self._wall_side_mode = side_mode
        self._raw["wall_side_mode"] = self._wall_side_mode

    @property
    def Uid(self):
        return str(self._raw.get("uid", ""))

    @property
    def LayerCategory(self):
        return str(self._raw.get("layer", "Preview_Walls"))

    @property
    def Name(self):
        return str(self._raw.get("name", "") or self._raw.get("opening_class", "") or self._raw.get("layer", "Line"))

    @property
    def ThicknessText(self):
        val = self._raw.get("thickness_in")
        if val is None:
            val = self._raw.get("nominal_in")
        if val is None and "thickness_ft" in self._raw:
            val = float(self._raw.get("thickness_ft", 0.0) or 0.0) * 12.0
        try:
            val_f = float(val or 0.0)
        except (ValueError, TypeError):
            val_f = 0.0
        return '%.1f"' % val_f

    @property
    def PersistencePct(self):
        return self._persistence_pct

    @PersistencePct.setter
    def PersistencePct(self, value):
        try:
            self._persistence_pct = float(value or 0.0)
        except (ValueError, TypeError):
            self._persistence_pct = 0.0
        self._raw["persistence_pct"] = self._persistence_pct
        self._raw["confidence_pct"] = self._persistence_pct
        self.OnPropertyChanged("PersistencePct")
        self.OnPropertyChanged("ConfidenceText")

    @property
    def ConfidenceText(self):
        txt = '%.0f%%' % self._persistence_pct
        if self._persistence_pct < 65.0:
            txt += " [LOW]"
        return txt

    @property
    def OpeningClass(self):
        return str(self._raw.get("opening_class", "") or "-")

    @property
    def IsApproved(self):
        return self._is_approved

    @IsApproved.setter
    def IsApproved(self, value):
        val_bool = bool(value)
        if self._is_approved == val_bool:
            return
        self._is_approved = val_bool
        self._raw["is_approved"] = val_bool
        self._raw["approved"] = val_bool
        self.OnPropertyChanged("IsApproved")

    @property
    def SelectedWallTypeName(self):
        return self._selected_wall_type_name

    @SelectedWallTypeName.setter
    def SelectedWallTypeName(self, value):
        val_str = str(value or "")
        if self._selected_wall_type_name == val_str:
            return
        self._selected_wall_type_name = val_str
        self._raw["wall_type_name"] = val_str
        self.OnPropertyChanged("SelectedWallTypeName")

    @property
    def WallSideMode(self):
        return self._wall_side_mode

    @WallSideMode.setter
    def WallSideMode(self, value):
        val_str = str(value or "Centerline")
        if val_str not in VALID_WALL_SIDE_MODES:
            val_str = "Centerline"
        if self._wall_side_mode == val_str:
            return
        self._wall_side_mode = val_str
        self._raw["wall_side_mode"] = val_str
        self.OnPropertyChanged("WallSideMode")

    @property
    def WallTypeNames(self):
        return self._wall_type_names

    @property
    def RawDict(self):
        return self._raw

    def __str__(self):
        return "%s (%s, %s)" % (self.Name, self.LayerCategory, self.ConfidenceText)


class ScanToBimViewModel(ViewModelBase):
    """Main ViewModel governing the Scan to BIM workbench state."""
    def __init__(self):
        ViewModelBase.__init__(self)
        self._point_cloud_name = "No Point Cloud Selected"
        self._active_view_summary = "Active View: Ready"
        self._scan_zones = make_observable_collection()
        self._selected_scan_zone = None
        self._slice_step_ft = "2.0"
        self._current_slice_text = "Z-Slice: Full Range"
        self._crop_modes = make_observable_collection([
            "Active View Range & Crop",
            "Interactive PickBox (View Z)",
            "Full Point Cloud"
        ])
        self._selected_crop_mode_index = 0
        self._voxel_resolution = "0.20"
        self._min_wall_length = "2.0"
        self._max_wall_thickness = "2.0"
        self._min_confidence = "60"
        self._vision_modes = make_observable_collection([
            "Off (Pure Geometry)",
            "Ollama Local Vision",
            "Claude Vision API"
        ])
        self._selected_vision_mode_index = 0
        self._vision_model_name = "llama3.2-vision"
        self._auto_preview_after_scan = True
        self._auto_zoom_on_select = True
        self._is_noise_preview_active = False
        self._noise_button_text = "Show Noise / Inliers"
        self._noise_summary_text = "Inliers: 0 | Noise: 0 (0%)"
        self._slice_preview_image = None
        self._selected_grid_item = None
        self._point_cloud_audit = {}
        self._location_line_options = make_observable_collection([
            "WallCenterline",
            "FinishFaceInterior",
            "FinishFaceExterior"
        ])
        self._tree_categories = make_observable_collection()
        self._selected_node = None
        self._active_grid_rows = make_observable_collection()
        self._levels = make_observable_collection()
        self._wall_types = make_observable_collection()
        self._floor_types = make_observable_collection()
        self._ceiling_types = make_observable_collection()
        self._wall_count_text = "0 Walls"
        self._slab_count_text = "0 Slabs"
        self._level_count_text = "0 Levels"
        self._checked_summary_text = "0 / 0 Elements (0%)"
        self._is_isolate_active = False
        self._isolate_button_text = "Preview & Isolate"
        self._cluster_regions = make_observable_collection()
        self._selected_region = None
        self._region_action_options = make_observable_collection(["Include", "Exclude", "EquipmentBox"])
        self._region_summary_text = "Regions: 0 Included | 0 Excluded"
        self._is_3d_viewer_active = True
        self._viewer_mode_button_text = "Switch to 2D Slice"
        self._is_revit_regions_visible = False
        self._revit_regions_button_text = "Show Regions in Revit"
        self._can_bake = False
        self._status_message = "Ready to scan point cloud."
        self._is_busy = False
        self._revit_catalog_baseline = {}

        # v5 3D Studio & Workspace state
        self._active_workspace_tab_index = 0
        self._studio_tab_button_text = "1. 3D Point Cloud & Region Studio"
        self._elements_tab_button_text = "2. Detected Elements & Types (0)"
        self._is_left_pane_collapsed = False
        self._toggle_left_pane_button_text = "◀ Hide Tree"
        self._interaction_modes = make_observable_collection([
            "Orbit / Click Pick",
            "Marquee Box (Shift+Drag)",
            "Draw Exclude Box (Alt+Drag)"
        ])
        self._selected_interaction_mode = "Orbit / Click Pick"
        self._color_modes = make_observable_collection([
            "By Category / Inlier",
            "By Elevation (Z-Ramp)",
            "By Region Action"
        ])
        self._selected_color_mode = "By Category / Inlier"
        self._point_size_px = 2.5
        self._scan_z_min_ft = -10.0
        self._scan_z_max_ft = 50.0
        self._z_min_clip_ft = -10.0
        self._z_max_clip_ft = 50.0
        self._z_clip_summary_text = "Z-Clip: -10.0' to +50.0'"
        self._hover_status_text = "Hover region or wall to inspect | Shift+Drag: Marquee | Alt+Drag: Exclude Box"
        self._is_revit_preview_control_active = False
        self._revit_preview_button_text = "Native Revit 3D View"
        self._webgl_status_text = "↗ WebGL 3D Studio"

        # v6 Plan-Cut Slices & Closed Loops state
        self._slice_height_ft = "2.0"
        self._plan_slices = make_observable_collection()
        self._selected_plan_slice = None
        self._closed_loops = make_observable_collection()
        self._selected_closed_loop = None
        self._use_slice_intent_mode = True
        self._slice_inspector_summary = "0 Slices | 0 Closed Loops"
        self._is_plan_slice_view_active = True
        self._plan_view_toggle_text = "Switch to 3D Orbit"

        # v7 2D Slice Averaging & Cut-Plane Preview state
        self._reference_cut_ft = 4.0
        self._datum = {}
        self._averaged_lines = []
        self._openings = []
        self._slice_manifest = {}
        self._preview_lines = make_observable_collection([])
        self._sam3d_status_text = "SAM3D: Ready (Stage 2 Deferred)"

        # v7.1 MRI 1-Inch Z / X / Y Slice Viewer state
        self._mri_axis = "Z"
        self._mri_slice_index = 0
        self._show_mri_image = True
        self._show_slice_lines = True
        self._show_averaged_vectors = True

        # v7.3 Interactive Mask Brush, Z-Persistence Filter & Wall Type / Side Alignment
        self._min_persistence_pct = 45.0
        self._is_mask_paint_mode = False
        self._mask_rects = []  # list of [min_x, max_x, min_y, max_y]
        self._wall_side_options = make_observable_collection([
            "Centerline",
            "Finish Face: Exterior",
            "Finish Face: Interior"
        ])
        self._raw_preview_lines_cache = []
        self._slice_elevations_text = "2, 4, 6, 8"

    @property
    def PointCloudName(self):
        return self._point_cloud_name

    @PointCloudName.setter
    def PointCloudName(self, value):
        self._point_cloud_name = value
        self.OnPropertyChanged("PointCloudName")

    @property
    def ActiveViewSummary(self):
        return self._active_view_summary

    @ActiveViewSummary.setter
    def ActiveViewSummary(self, value):
        self._active_view_summary = str(value or "Active View: Ready")
        self.OnPropertyChanged("ActiveViewSummary")

    @property
    def ScanZones(self):
        return self._scan_zones

    @ScanZones.setter
    def ScanZones(self, value):
        self._scan_zones = value
        self.OnPropertyChanged("ScanZones")

    @property
    def SelectedScanZone(self):
        return self._selected_scan_zone

    @SelectedScanZone.setter
    def SelectedScanZone(self, value):
        self._selected_scan_zone = value
        self.OnPropertyChanged("SelectedScanZone")
        if value and value.Bounds and len(value.Bounds) >= 6:
            self.CurrentSliceText = "Z-Slice: {:+.1f}' to {:+.1f}'".format(value.Bounds[4], value.Bounds[5])

    @property
    def SliceStepFt(self):
        return self._slice_step_ft

    @SliceStepFt.setter
    def SliceStepFt(self, value):
        self._slice_step_ft = str(value or "2.0")
        self.OnPropertyChanged("SliceStepFt")

    @property
    def SliceElevationsText(self):
        return self._slice_elevations_text

    @SliceElevationsText.setter
    def SliceElevationsText(self, value):
        self._slice_elevations_text = str(value if value is not None else "2, 4, 6, 8")
        self.OnPropertyChanged("SliceElevationsText")

    def get_slice_elevations_list(self):
        """Parses comma-separated slice elevations in ft above floor; falls back to [2.0, 4.0, 6.0, 8.0]."""
        default_vals = [2.0, 4.0, 6.0, 8.0]
        raw = str(getattr(self, "_slice_elevations_text", "") or "").strip()
        if not raw:
            return list(default_vals)
        vals = []
        for part in raw.replace(";", ",").split(","):
            token = part.strip().rstrip("'").strip()
            if not token:
                continue
            try:
                fv = float(token)
                if fv >= 0.0 and fv not in vals:
                    vals.append(fv)
            except (ValueError, TypeError):
                continue
        if not vals:
            return list(default_vals)
        vals.sort()
        return vals

    @property
    def CurrentSliceText(self):
        return self._current_slice_text

    @CurrentSliceText.setter
    def CurrentSliceText(self, value):
        self._current_slice_text = str(value or "Z-Slice: Full Range")
        self.OnPropertyChanged("CurrentSliceText")

    def step_active_zone_z(self, direction, current_bounds=None):
        """
        Shifts (min_z, max_z) of SelectedScanZone.Bounds (or current_bounds) by direction * float(SliceStepFt or 2.0)
        with window width max(float(SliceStepFt or 2.0), 2.0).
        Updates CurrentSliceText and SelectedScanZone.Bounds, returning new 6-tuple bounds.
        """
        bounds = None
        if self._selected_scan_zone and self._selected_scan_zone.Bounds:
            bounds = list(self._selected_scan_zone.Bounds)
        elif current_bounds:
            bounds = list(current_bounds)
        else:
            bounds = [-100.0, 100.0, -100.0, 100.0, 0.0, 10.0]

        try:
            step_val = float(self._slice_step_ft or 2.0)
        except Exception:
            step_val = 2.0

        window_w = max(step_val, 2.0)
        shift = float(direction) * step_val

        min_x = bounds[0]
        max_x = bounds[1]
        min_y = bounds[2]
        max_y = bounds[3]
        cur_z0 = bounds[4]
        cur_z1 = bounds[5]

        new_z0 = round(cur_z0 + shift, 2)
        new_z1 = round(new_z0 + window_w, 2)
        new_bounds = (min_x, max_x, min_y, max_y, new_z0, new_z1)

        self.CurrentSliceText = "Z-Slice: {:+.1f}' to {:+.1f}'".format(new_z0, new_z1)

        if self._selected_scan_zone:
            self._selected_scan_zone.Bounds = new_bounds

        return new_bounds

    @property
    def AutoPreviewAfterScan(self):
        return self._auto_preview_after_scan

    @AutoPreviewAfterScan.setter
    def AutoPreviewAfterScan(self, value):
        self._auto_preview_after_scan = bool(value)
        self.OnPropertyChanged("AutoPreviewAfterScan")

    @property
    def AutoZoomOnSelect(self):
        return self._auto_zoom_on_select

    @AutoZoomOnSelect.setter
    def AutoZoomOnSelect(self, value):
        self._auto_zoom_on_select = bool(value)
        self.OnPropertyChanged("AutoZoomOnSelect")

    @property
    def IsNoisePreviewActive(self):
        return self._is_noise_preview_active

    @IsNoisePreviewActive.setter
    def IsNoisePreviewActive(self, value):
        self._is_noise_preview_active = bool(value)
        self.OnPropertyChanged("IsNoisePreviewActive")
        self.NoiseButtonText = "Hide Noise / Inliers" if self._is_noise_preview_active else "Show Noise / Inliers"

    @property
    def NoiseButtonText(self):
        return self._noise_button_text

    @NoiseButtonText.setter
    def NoiseButtonText(self, value):
        self._noise_button_text = str(value)
        self.OnPropertyChanged("NoiseButtonText")

    @property
    def NoiseSummaryText(self):
        return self._noise_summary_text

    @NoiseSummaryText.setter
    def NoiseSummaryText(self, value):
        self._noise_summary_text = str(value)
        self.OnPropertyChanged("NoiseSummaryText")

    @property
    def SlicePreviewImage(self):
        return self._slice_preview_image

    @SlicePreviewImage.setter
    def SlicePreviewImage(self, value):
        self._slice_preview_image = value
        self.OnPropertyChanged("SlicePreviewImage")

    @property
    def SelectedGridItem(self):
        return self._selected_grid_item

    @SelectedGridItem.setter
    def SelectedGridItem(self, value):
        self._selected_grid_item = value
        self.OnPropertyChanged("SelectedGridItem")

    @property
    def PointCloudAudit(self):
        return self._point_cloud_audit

    @PointCloudAudit.setter
    def PointCloudAudit(self, value):
        self._point_cloud_audit = dict(value or {})
        self.OnPropertyChanged("PointCloudAudit")
        inliers = self._point_cloud_audit.get("inliers", self._point_cloud_audit.get("inliers_count", self._point_cloud_audit.get("inlier_count", 0)))
        noise = self._point_cloud_audit.get("noise", self._point_cloud_audit.get("noise_count", 0))
        total = self._point_cloud_audit.get("total", inliers + noise)
        pct = int(round((float(noise) / float(total) * 100.0))) if total > 0 else 0
        self.NoiseSummaryText = "Inliers: {:,} | Noise: {:,} ({}%)".format(inliers, noise, pct)

    @property
    def CropModes(self):
        return self._crop_modes

    @CropModes.setter
    def CropModes(self, value):
        self._crop_modes = value
        self.OnPropertyChanged("CropModes")

    @property
    def SelectedCropModeIndex(self):
        return self._selected_crop_mode_index

    @SelectedCropModeIndex.setter
    def SelectedCropModeIndex(self, value):
        self._selected_crop_mode_index = int(value if value is not None else 0)
        self.OnPropertyChanged("SelectedCropModeIndex")

    @property
    def VoxelResolution(self):
        return self._voxel_resolution

    @VoxelResolution.setter
    def VoxelResolution(self, value):
        self._voxel_resolution = str(value)
        self.OnPropertyChanged("VoxelResolution")

    @property
    def MinWallLength(self):
        return self._min_wall_length

    @MinWallLength.setter
    def MinWallLength(self, value):
        self._min_wall_length = str(value)
        self.OnPropertyChanged("MinWallLength")

    @property
    def MaxWallThickness(self):
        return self._max_wall_thickness

    @MaxWallThickness.setter
    def MaxWallThickness(self, value):
        self._max_wall_thickness = str(value)
        self.OnPropertyChanged("MaxWallThickness")

    @property
    def MinConfidence(self):
        return self._min_confidence

    @MinConfidence.setter
    def MinConfidence(self, value):
        self._min_confidence = str(value)
        self.OnPropertyChanged("MinConfidence")

    @property
    def VisionModes(self):
        return self._vision_modes

    @VisionModes.setter
    def VisionModes(self, value):
        self._vision_modes = value
        self.OnPropertyChanged("VisionModes")

    @property
    def SelectedVisionModeIndex(self):
        return self._selected_vision_mode_index

    @SelectedVisionModeIndex.setter
    def SelectedVisionModeIndex(self, value):
        self._selected_vision_mode_index = int(value if value is not None else 0)
        self.OnPropertyChanged("SelectedVisionModeIndex")

    @property
    def VisionModelName(self):
        return self._vision_model_name

    @VisionModelName.setter
    def VisionModelName(self, value):
        self._vision_model_name = str(value)
        self.OnPropertyChanged("VisionModelName")

    @property
    def LocationLineOptions(self):
        return self._location_line_options

    @LocationLineOptions.setter
    def LocationLineOptions(self, value):
        self._location_line_options = value
        self.OnPropertyChanged("LocationLineOptions")

    @property
    def TreeCategories(self):
        return self._tree_categories

    @TreeCategories.setter
    def TreeCategories(self, value):
        self._tree_categories = value
        self.OnPropertyChanged("TreeCategories")

    @property
    def SelectedNode(self):
        return self._selected_node

    @SelectedNode.setter
    def SelectedNode(self, value):
        self._selected_node = value
        self.OnPropertyChanged("SelectedNode")
        if value is not None and hasattr(value, "GridRows"):
            self.ActiveGridRows = value.GridRows

    @property
    def ActiveGridRows(self):
        return self._active_grid_rows

    @ActiveGridRows.setter
    def ActiveGridRows(self, value):
        self._active_grid_rows = value
        self.OnPropertyChanged("ActiveGridRows")

    @property
    def Levels(self):
        return self._levels

    @Levels.setter
    def Levels(self, value):
        self._levels = value
        self.OnPropertyChanged("Levels")

    @property
    def WallTypes(self):
        return self._wall_types

    @WallTypes.setter
    def WallTypes(self, value):
        self._wall_types = value
        self.OnPropertyChanged("WallTypes")
        self.OnPropertyChanged("AvailableWallTypeNames")

    @property
    def FloorTypes(self):
        return self._floor_types

    @FloorTypes.setter
    def FloorTypes(self, value):
        self._floor_types = value
        self.OnPropertyChanged("FloorTypes")

    @property
    def CeilingTypes(self):
        return self._ceiling_types

    @CeilingTypes.setter
    def CeilingTypes(self, value):
        self._ceiling_types = value
        self.OnPropertyChanged("CeilingTypes")

    @property
    def WallCountText(self):
        return self._wall_count_text

    @WallCountText.setter
    def WallCountText(self, value):
        self._wall_count_text = value
        self.OnPropertyChanged("WallCountText")

    @property
    def SlabCountText(self):
        return self._slab_count_text

    @SlabCountText.setter
    def SlabCountText(self, value):
        self._slab_count_text = value
        self.OnPropertyChanged("SlabCountText")

    @property
    def LevelCountText(self):
        return self._level_count_text

    @LevelCountText.setter
    def LevelCountText(self, value):
        self._level_count_text = value
        self.OnPropertyChanged("LevelCountText")

    @property
    def CheckedSummaryText(self):
        return self._checked_summary_text

    @CheckedSummaryText.setter
    def CheckedSummaryText(self, value):
        self._checked_summary_text = value
        self.OnPropertyChanged("CheckedSummaryText")

    @property
    def IsIsolateActive(self):
        return self._is_isolate_active

    @IsIsolateActive.setter
    def IsIsolateActive(self, value):
        self._is_isolate_active = bool(value)
        self.OnPropertyChanged("IsIsolateActive")
        self.IsolateButtonText = "Clear Isolation" if self._is_isolate_active else "Preview & Isolate"

    @property
    def IsolateButtonText(self):
        return self._isolate_button_text

    @IsolateButtonText.setter
    def IsolateButtonText(self, value):
        self._isolate_button_text = value
        self.OnPropertyChanged("IsolateButtonText")

    @property
    def ClusterRegions(self):
        return self._cluster_regions

    @ClusterRegions.setter
    def ClusterRegions(self, value):
        self._cluster_regions = value
        self.OnPropertyChanged("ClusterRegions")

    @property
    def SelectedRegion(self):
        return self._selected_region

    @SelectedRegion.setter
    def SelectedRegion(self, value):
        self._selected_region = value
        self.OnPropertyChanged("SelectedRegion")

    @property
    def RegionActionOptions(self):
        return self._region_action_options

    @RegionActionOptions.setter
    def RegionActionOptions(self, value):
        self._region_action_options = value
        self.OnPropertyChanged("RegionActionOptions")

    @property
    def RegionSummaryText(self):
        return self._region_summary_text

    @RegionSummaryText.setter
    def RegionSummaryText(self, value):
        self._region_summary_text = str(value)
        self.OnPropertyChanged("RegionSummaryText")

    @property
    def Is3DViewerActive(self):
        return self._is_3d_viewer_active

    @Is3DViewerActive.setter
    def Is3DViewerActive(self, value):
        self._is_3d_viewer_active = bool(value)
        self.OnPropertyChanged("Is3DViewerActive")
        self.ViewerModeButtonText = "Switch to 2D Slice" if self._is_3d_viewer_active else "Switch to 3D Orbit"

    @property
    def ViewerModeButtonText(self):
        return self._viewer_mode_button_text

    @ViewerModeButtonText.setter
    def ViewerModeButtonText(self, value):
        self._viewer_mode_button_text = str(value)
        self.OnPropertyChanged("ViewerModeButtonText")

    @property
    def IsRevitRegionsVisible(self):
        return self._is_revit_regions_visible

    @IsRevitRegionsVisible.setter
    def IsRevitRegionsVisible(self, value):
        self._is_revit_regions_visible = bool(value)
        self.OnPropertyChanged("IsRevitRegionsVisible")
        self.RevitRegionsButtonText = "Hide Regions in Revit" if self._is_revit_regions_visible else "Show Regions in Revit"

    @property
    def RevitRegionsButtonText(self):
        return self._revit_regions_button_text

    @RevitRegionsButtonText.setter
    def RevitRegionsButtonText(self, value):
        self._revit_regions_button_text = str(value)
        self.OnPropertyChanged("RevitRegionsButtonText")

    @property
    def CanBake(self):
        return self._can_bake

    @CanBake.setter
    def CanBake(self, value):
        self._can_bake = bool(value)
        self.OnPropertyChanged("CanBake")

    @property
    def StatusMessage(self):
        return self._status_message

    @StatusMessage.setter
    def StatusMessage(self, value):
        self._status_message = value
        self.OnPropertyChanged("StatusMessage")
        self.OnPropertyChanged("StatusText")

    @property
    def StatusText(self):
        return self._status_message

    @StatusText.setter
    def StatusText(self, value):
        self.StatusMessage = value

    @property
    def IsBusy(self):
        return self._is_busy

    @IsBusy.setter
    def IsBusy(self, value):
        self._is_busy = bool(value)
        self.OnPropertyChanged("IsBusy")
        self.update_summary_counts()

    # --- v5 3D Studio & Workspace Properties ---

    @property
    def ActiveWorkspaceTabIndex(self):
        return self._active_workspace_tab_index

    @ActiveWorkspaceTabIndex.setter
    def ActiveWorkspaceTabIndex(self, value):
        try:
            self._active_workspace_tab_index = int(value)
        except Exception:
            self._active_workspace_tab_index = 0
        self.OnPropertyChanged("ActiveWorkspaceTabIndex")

    @property
    def StudioTabButtonText(self):
        return self._studio_tab_button_text

    @StudioTabButtonText.setter
    def StudioTabButtonText(self, value):
        self._studio_tab_button_text = str(value or "")
        self.OnPropertyChanged("StudioTabButtonText")

    @property
    def ElementsTabButtonText(self):
        return self._elements_tab_button_text

    @ElementsTabButtonText.setter
    def ElementsTabButtonText(self, value):
        self._elements_tab_button_text = str(value or "")
        self.OnPropertyChanged("ElementsTabButtonText")

    @property
    def IsLeftPaneCollapsed(self):
        return self._is_left_pane_collapsed

    @IsLeftPaneCollapsed.setter
    def IsLeftPaneCollapsed(self, value):
        self._is_left_pane_collapsed = bool(value)
        self.OnPropertyChanged("IsLeftPaneCollapsed")
        if self._is_left_pane_collapsed:
            self.ToggleLeftPaneButtonText = "▶ Show Tree"
        else:
            self.ToggleLeftPaneButtonText = "◀ Hide Tree"

    @property
    def ToggleLeftPaneButtonText(self):
        return self._toggle_left_pane_button_text

    @ToggleLeftPaneButtonText.setter
    def ToggleLeftPaneButtonText(self, value):
        self._toggle_left_pane_button_text = str(value or "")
        self.OnPropertyChanged("ToggleLeftPaneButtonText")

    @property
    def InteractionModes(self):
        return self._interaction_modes

    @InteractionModes.setter
    def InteractionModes(self, value):
        self._interaction_modes = value
        self.OnPropertyChanged("InteractionModes")

    @property
    def SelectedInteractionMode(self):
        return self._selected_interaction_mode

    @SelectedInteractionMode.setter
    def SelectedInteractionMode(self, value):
        mode_str = str(value or "Orbit / Click Pick")
        self._selected_interaction_mode = mode_str
        self.OnPropertyChanged("SelectedInteractionMode")
        if "Marquee" in mode_str:
            self.HoverStatusText = "Marquee mode active: Shift+Drag across 3D view to select or toggle regions"
        elif "Exclude Box" in mode_str:
            self.HoverStatusText = "Exclude Box mode active: Alt+Drag across 3D view to create custom exclude box"
        else:
            self.HoverStatusText = "Hover region or wall to inspect | Shift+Drag: Marquee | Alt+Drag: Exclude Box"

    @property
    def ColorModes(self):
        return self._color_modes

    @ColorModes.setter
    def ColorModes(self, value):
        self._color_modes = value
        self.OnPropertyChanged("ColorModes")

    @property
    def SelectedColorMode(self):
        return self._selected_color_mode

    @SelectedColorMode.setter
    def SelectedColorMode(self, value):
        self._selected_color_mode = str(value or "By Category / Inlier")
        self.OnPropertyChanged("SelectedColorMode")

    @property
    def PointSizePx(self):
        return self._point_size_px

    @PointSizePx.setter
    def PointSizePx(self, value):
        try:
            val = float(value)
        except Exception:
            val = 2.5
        if val < 1.0:
            val = 1.0
        elif val > 8.0:
            val = 8.0
        self._point_size_px = val
        self.OnPropertyChanged("PointSizePx")

    @property
    def ScanZMinFt(self):
        return self._scan_z_min_ft

    @ScanZMinFt.setter
    def ScanZMinFt(self, value):
        try:
            self._scan_z_min_ft = float(value)
        except Exception:
            pass
        self.OnPropertyChanged("ScanZMinFt")

    @property
    def ScanZMaxFt(self):
        return self._scan_z_max_ft

    @ScanZMaxFt.setter
    def ScanZMaxFt(self, value):
        try:
            self._scan_z_max_ft = float(value)
        except Exception:
            pass
        self.OnPropertyChanged("ScanZMaxFt")

    @property
    def ZMinClipFt(self):
        return self._z_min_clip_ft

    @ZMinClipFt.setter
    def ZMinClipFt(self, value):
        try:
            self._z_min_clip_ft = float(value)
        except Exception:
            pass
        self.OnPropertyChanged("ZMinClipFt")
        self.ZClipSummaryText = "Z-Clip: {:+.1f}' to {:+.1f}'".format(self._z_min_clip_ft, self._z_max_clip_ft)

    @property
    def ZMaxClipFt(self):
        return self._z_max_clip_ft

    @ZMaxClipFt.setter
    def ZMaxClipFt(self, value):
        try:
            self._z_max_clip_ft = float(value)
        except Exception:
            pass
        self.OnPropertyChanged("ZMaxClipFt")
        self.ZClipSummaryText = "Z-Clip: {:+.1f}' to {:+.1f}'".format(self._z_min_clip_ft, self._z_max_clip_ft)

    @property
    def ZClipSummaryText(self):
        return self._z_clip_summary_text

    @ZClipSummaryText.setter
    def ZClipSummaryText(self, value):
        self._z_clip_summary_text = str(value or "")
        self.OnPropertyChanged("ZClipSummaryText")

    @property
    def HoverStatusText(self):
        return self._hover_status_text

    @HoverStatusText.setter
    def HoverStatusText(self, value):
        self._hover_status_text = str(value or "")
        self.OnPropertyChanged("HoverStatusText")

    @property
    def IsRevitPreviewControlActive(self):
        return self._is_revit_preview_control_active

    @IsRevitPreviewControlActive.setter
    def IsRevitPreviewControlActive(self, value):
        self._is_revit_preview_control_active = bool(value)
        self.OnPropertyChanged("IsRevitPreviewControlActive")
        if self._is_revit_preview_control_active:
            self.RevitPreviewButtonText = "Exit Native Revit 3D"
        else:
            self.RevitPreviewButtonText = "Native Revit 3D View"

    @property
    def RevitPreviewButtonText(self):
        return self._revit_preview_button_text

    @RevitPreviewButtonText.setter
    def RevitPreviewButtonText(self, value):
        self._revit_preview_button_text = str(value or "Native Revit 3D View")
        self.OnPropertyChanged("RevitPreviewButtonText")

    @property
    def WebGLStatusText(self):
        return self._webgl_status_text

    @WebGLStatusText.setter
    def WebGLStatusText(self, value):
        self._webgl_status_text = str(value or "")
        self.OnPropertyChanged("WebGLStatusText")

    # -------------------------------------------------------------
    # v6 Plan-Cut Slice & Closed Loop Properties
    # -------------------------------------------------------------
    @property
    def SliceHeightFt(self):
        return self._slice_height_ft

    @SliceHeightFt.setter
    def SliceHeightFt(self, value):
        self._slice_height_ft = str(value or "2.0")
        self.OnPropertyChanged("SliceHeightFt")
        self._update_slice_inspector_summary()

    @property
    def PlanSlices(self):
        return self._plan_slices

    @PlanSlices.setter
    def PlanSlices(self, value):
        self._plan_slices = value
        self.OnPropertyChanged("PlanSlices")
        self._update_slice_inspector_summary()

    @property
    def SelectedPlanSlice(self):
        return self._selected_plan_slice

    @SelectedPlanSlice.setter
    def SelectedPlanSlice(self, value):
        self._selected_plan_slice = value
        self.OnPropertyChanged("SelectedPlanSlice")
        if value and hasattr(value, "SliceData") and isinstance(value.SliceData, dict):
            raw_loops = value.SliceData.get("loops")
            if raw_loops is not None:
                loop_items = []
                for idx, l_data in enumerate(raw_loops):
                    loop_items.append(parse_closed_loop_item(l_data, idx + 1, value.ZMinFt, value.ZMaxFt))
                self.ClosedLoops = make_observable_collection(loop_items)
                if loop_items:
                    self.SelectedClosedLoop = loop_items[0]
                else:
                    self.SelectedClosedLoop = None
        self._update_slice_inspector_summary()

    @property
    def ClosedLoops(self):
        return self._closed_loops

    @ClosedLoops.setter
    def ClosedLoops(self, value):
        self._closed_loops = value
        self.OnPropertyChanged("ClosedLoops")
        self._update_slice_inspector_summary()

    @property
    def SelectedClosedLoop(self):
        return self._selected_closed_loop

    @SelectedClosedLoop.setter
    def SelectedClosedLoop(self, value):
        self._selected_closed_loop = value
        self.OnPropertyChanged("SelectedClosedLoop")

    @property
    def UseSliceIntentMode(self):
        return self._use_slice_intent_mode

    @UseSliceIntentMode.setter
    def UseSliceIntentMode(self, value):
        self._use_slice_intent_mode = bool(value)
        self.OnPropertyChanged("UseSliceIntentMode")

    @property
    def SliceInspectorSummary(self):
        return self._slice_inspector_summary

    @SliceInspectorSummary.setter
    def SliceInspectorSummary(self, value):
        self._slice_inspector_summary = str(value or "0 Slices | 0 Closed Loops")
        self.OnPropertyChanged("SliceInspectorSummary")

    @property
    def IsPlanSliceViewActive(self):
        return self._is_plan_slice_view_active

    @IsPlanSliceViewActive.setter
    def IsPlanSliceViewActive(self, value):
        self._is_plan_slice_view_active = bool(value)
        self.OnPropertyChanged("IsPlanSliceViewActive")
        if self._is_plan_slice_view_active:
            self.PlanViewToggleText = "Switch to 3D Orbit"
        else:
            self.PlanViewToggleText = "2D Plan-Cut Slices"

    @property
    def PlanViewToggleText(self):
        return self._plan_view_toggle_text

    @PlanViewToggleText.setter
    def PlanViewToggleText(self, value):
        self._plan_view_toggle_text = str(value or "Switch to 3D Orbit")
        self.OnPropertyChanged("PlanViewToggleText")

    def _update_slice_inspector_summary(self):
        slice_cnt = len(self._plan_slices) if self._plan_slices else 0
        loop_cnt = len(self._closed_loops) if self._closed_loops else 0
        if slice_cnt == 0 and loop_cnt == 0:
            self.SliceInspectorSummary = "0 Slices | 0 Closed Loops"
        else:
            self.SliceInspectorSummary = "{} Slices ({}' step) | {} Closed Loops".format(
                slice_cnt, self._slice_height_ft, loop_cnt
            )

    # -------------------------------------------------------------
    # v7 2D Slice Averaging & Cut-Plane Preview Properties & Methods
    # -------------------------------------------------------------
    @property
    def ReferenceCutFt(self):
        return self._reference_cut_ft

    @ReferenceCutFt.setter
    def ReferenceCutFt(self, value):
        try:
            val = float(value)
        except (ValueError, TypeError):
            val = 4.0
        if val < -2.0:
            val = -2.0
        elif val > 50.0:
            val = 50.0
        self._reference_cut_ft = val
        self.refresh_preview_lines_at_cut()
        self.OnPropertyChanged("ReferenceCutFt")
        self.OnPropertyChanged("ReferenceCutText")

    @property
    def ReferenceCutText(self):
        val = float(self._reference_cut_ft)
        tot_in = int(round(abs(val) * 12.0))
        ft_part = tot_in // 12
        in_part = tot_in % 12
        if val < 0.0:
            return "Ref Cut: -%.1f' (-%d'-%d\")" % (abs(val), ft_part, in_part)
        return "Ref Cut: +%.1f' (%d'-%d\")" % (val, ft_part, in_part)

    @property
    def DatumSummaryText(self):
        if self._datum and isinstance(self._datum, dict):
            z_f = self._datum.get("z_floor")
            z_c = self._datum.get("z_ceiling")
            if z_c is None and "ceiling_height_ft" in self._datum and z_f is not None:
                try:
                    z_c = float(z_f) + float(self._datum["ceiling_height_ft"])
                except (ValueError, TypeError):
                    z_c = None
            if z_f is not None and z_c is not None:
                try:
                    return "Z_floor: %+0.1f' | Z_ceil: %+0.1f'" % (float(z_f), float(z_c))
                except (ValueError, TypeError):
                    pass
            elif z_f is not None:
                try:
                    return "Z_floor: %+0.1f' | Z_ceil: --" % float(z_f)
                except (ValueError, TypeError):
                    pass
        return "Z_floor: -- | Z_ceil: --"

    @property
    def PreviewLines(self):
        return self._preview_lines

    @PreviewLines.setter
    def PreviewLines(self, value):
        self._preview_lines = value
        self.OnPropertyChanged("PreviewLines")
        self.OnPropertyChanged("LowConfidenceCountText")

    @property
    def LowConfidenceCountText(self):
        cnt = sum(1 for p in self._preview_lines if getattr(p, "PersistencePct", 100.0) < 65.0)
        return "%d low-conf (<65%%)" % cnt

    @property
    def Sam3dStatusText(self):
        return self._sam3d_status_text

    @Sam3dStatusText.setter
    def Sam3dStatusText(self, value):
        self._sam3d_status_text = str(value or "")
        self.OnPropertyChanged("Sam3dStatusText")

    # -------------------------------------------------------------
    # v7.1 MRI 1-Inch Z / X / Y Slice Viewer Properties & Helpers
    # -------------------------------------------------------------
    def get_active_mri_slices(self):
        """Returns active MRI slice list for current MriAxis ('Z', 'X', or 'Y')."""
        sm = self._slice_manifest
        if isinstance(sm, dict):
            if self._mri_axis == "X":
                return list(sm.get("x_slices") or [])
            elif self._mri_axis == "Y":
                return list(sm.get("y_slices") or [])
            z_slices = list(sm.get("slices") or [])
            milestone_slices = [
                s for s in z_slices
                if isinstance(s, dict) and s.get("png_path")
            ]
            if milestone_slices:
                return milestone_slices
            return z_slices
        elif isinstance(sm, list):
            if self._mri_axis == "Z":
                z_slices = list(sm)
                milestone_slices = [
                    s for s in z_slices
                    if isinstance(s, dict) and s.get("png_path")
                ]
                if milestone_slices:
                    return milestone_slices
                return z_slices
            return []
        return []

    def get_active_mri_slice(self):
        """Returns (slice_dict, grid_meta_dict) for the current MriSliceIndex."""
        slices = self.get_active_mri_slices()
        if not slices:
            return None, {}
        idx = int(self._mri_slice_index)
        if idx < 0:
            idx = 0
        elif idx >= len(slices):
            idx = len(slices) - 1
        s = slices[idx]
        grid_meta = {}
        if isinstance(s, dict) and isinstance(s.get("grid_meta"), dict) and s.get("grid_meta"):
            grid_meta = s.get("grid_meta")
        elif isinstance(self._slice_manifest, dict) and self._mri_axis == "Z":
            grid_meta = self._slice_manifest.get("grid_meta") or {}
        return s, grid_meta

    def _find_default_mri_slice_index(self, axis=None):
        """Selects non-empty reference slice index (closest to z_floor + ReferenceCutFt for Z, or middle for X/Y)."""
        ax = str(axis or self._mri_axis or "Z").strip().upper()
        slices = self.get_active_mri_slices()
        if not slices:
            return 0
        non_empty = [i for i, s in enumerate(slices) if isinstance(s, dict) and int(s.get("point_count", 0) or 0) > 0]
        candidates = non_empty if non_empty else list(range(len(slices)))
        if ax == "Z":
            z_floor = 0.0
            if isinstance(self._datum, dict):
                try:
                    z_floor = float(self._datum.get("z_floor", 0.0) or 0.0)
                except (ValueError, TypeError):
                    z_floor = 0.0
            target_z = z_floor + float(self._reference_cut_ft)
            best_idx = candidates[0]
            best_dist = float("inf")
            for i in candidates:
                s = slices[i]
                try:
                    z_mid = float(s.get("z_mid", 0.0) if isinstance(s, dict) else 0.0)
                except (ValueError, TypeError):
                    z_mid = 0.0
                dist = abs(z_mid - target_z)
                if dist < best_dist:
                    best_dist = dist
                    best_idx = i
            return best_idx
        return candidates[len(candidates) // 2]

    @property
    def MriAxis(self):
        return self._mri_axis

    @MriAxis.setter
    def MriAxis(self, value):
        val = str(value or "Z").strip().upper()
        if val not in ("Z", "X", "Y"):
            val = "Z"
        self._mri_axis = val
        self._mri_slice_index = self._find_default_mri_slice_index(val)
        self.OnPropertyChanged("MriAxis")
        self.OnPropertyChanged("MriSliceMaxIndex")
        self.OnPropertyChanged("MriSliceIndex")
        self.OnPropertyChanged("MriSliceLabelText")

    @property
    def MriSliceMaxIndex(self):
        slices = self.get_active_mri_slices()
        return max(0, len(slices) - 1)

    @property
    def MriSliceIndex(self):
        return self._mri_slice_index

    @MriSliceIndex.setter
    def MriSliceIndex(self, value):
        try:
            idx = int(round(float(value)))
        except (ValueError, TypeError):
            idx = 0
        max_idx = self.MriSliceMaxIndex
        if idx < 0:
            idx = 0
        elif idx > max_idx:
            idx = max_idx
        self._mri_slice_index = idx
        self.OnPropertyChanged("MriSliceIndex")
        self.OnPropertyChanged("MriSliceLabelText")

    @property
    def MriSliceLabelText(self):
        slices = self.get_active_mri_slices()
        if not slices:
            return "No MRI slices"
        idx = int(self._mri_slice_index)
        if idx < 0:
            idx = 0
        elif idx >= len(slices):
            idx = len(slices) - 1
        s = slices[idx] if isinstance(slices[idx], dict) else {}
        total = len(slices)
        pts = int(s.get("point_count", 0) or 0)
        overlays = s.get("overlays") or {}
        lines_cnt = len(overlays.get("segments") or [])
        if self._mri_axis == "Z":
            coord = float(s.get("z_mid", 0.0) or 0.0)
        else:
            coord = float(s.get("coord_mid", 0.0) or 0.0)
        return "%s %d/%d | %+.1f' | %d pts | %d lines" % (
            self._mri_axis, idx + 1, total, coord, pts, lines_cnt
        )

    @property
    def ShowMriImage(self):
        return self._show_mri_image

    @ShowMriImage.setter
    def ShowMriImage(self, value):
        self._show_mri_image = bool(value)
        self.OnPropertyChanged("ShowMriImage")

    @property
    def ShowSliceLines(self):
        return self._show_slice_lines

    @ShowSliceLines.setter
    def ShowSliceLines(self, value):
        self._show_slice_lines = bool(value)
        self.OnPropertyChanged("ShowSliceLines")

    @property
    def ShowAveragedVectors(self):
        return self._show_averaged_vectors

    @ShowAveragedVectors.setter
    def ShowAveragedVectors(self, value):
        self._show_averaged_vectors = bool(value)
        self.OnPropertyChanged("ShowAveragedVectors")

    # -------------------------------------------------------------
    # v7.3 Mask Brush, Z-Persistence Filter & Wall Alignment
    # -------------------------------------------------------------
    @property
    def MinPersistencePct(self):
        return self._min_persistence_pct

    @MinPersistencePct.setter
    def MinPersistencePct(self, value):
        try:
            val = float(value)
        except (ValueError, TypeError):
            val = 45.0
        if val < 0.0:
            val = 0.0
        elif val > 100.0:
            val = 100.0
        self._min_persistence_pct = val
        self.refresh_preview_lines_at_cut()
        self.OnPropertyChanged("MinPersistencePct")

    @property
    def IsMaskPaintMode(self):
        return self._is_mask_paint_mode

    @IsMaskPaintMode.setter
    def IsMaskPaintMode(self, value):
        self._is_mask_paint_mode = bool(value)
        self.OnPropertyChanged("IsMaskPaintMode")

    @property
    def MaskCountText(self):
        return "%d masked zones" % len(self._mask_rects)

    @property
    def AvailableWallTypeNames(self):
        return make_observable_collection([wt.Name for wt in (self._wall_types or []) if getattr(wt, "Name", "")])

    @property
    def WallSideOptions(self):
        return self._wall_side_options

    def add_mask_rect(self, min_x, max_x, min_y, max_y):
        """Adds a 2D world XY exclusion mask rectangle [min_x, max_x, min_y, max_y]."""
        x0 = float(min_x)
        x1 = float(max_x)
        y0 = float(min_y)
        y1 = float(max_y)
        rect = [min(x0, x1), max(x0, x1), min(y0, y1), max(y0, y1)]
        self._mask_rects.append(rect)
        self.OnPropertyChanged("MaskCountText")
        return rect

    def clear_mask_rects(self):
        """Clears all 2D XY exclusion mask rectangles."""
        self._mask_rects = []
        self.OnPropertyChanged("MaskCountText")

    def _get_wall_type_names_list(self):
        return [wt.Name for wt in (self._wall_types or []) if getattr(wt, "Name", "")]

    def _extract_item_persistence(self, item):
        if isinstance(item, PreviewLineItem):
            return float(item.PersistencePct)
        if isinstance(item, dict):
            if "persistence_pct" in item:
                return float(item["persistence_pct"] or 0.0)
            if "confidence_pct" in item:
                return float(item["confidence_pct"] or 0.0)
            if "confidence" in item:
                return float(item["confidence"] or 0.0)
        return 100.0

    def refresh_preview_lines_at_cut(self):
        """Projects and filters averaged lines & openings at the current reference cut plane elevation."""
        items = []
        try:
            import scan2bim
            pbridge = getattr(scan2bim, "preview_bridge", None)
            if pbridge is None:
                from scan2bim import preview_bridge as pbridge
        except Exception:
            try:
                from scan2bim import preview_bridge as pbridge
            except Exception:
                pbridge = None

        if self._averaged_lines and pbridge and hasattr(pbridge, "slice_averaged_network_at_elevation"):
            try:
                items = pbridge.slice_averaged_network_at_elevation(
                    self._averaged_lines,
                    self._openings,
                    cut_elev_above_floor_ft=self._reference_cut_ft,
                    datum=self._datum
                )
            except Exception:
                items = []
        elif not self._averaged_lines and self._raw_preview_lines_cache:
            items = list(self._raw_preview_lines_cache)

        wt_names = self._get_wall_type_names_list()
        min_pers = float(self._min_persistence_pct or 0.0)
        line_items = []
        for p in (items or []):
            if self._extract_item_persistence(p) < min_pers:
                continue
            if isinstance(p, PreviewLineItem):
                line_items.append(p)
            else:
                line_items.append(PreviewLineItem(p, wall_type_names=wt_names))

        self._preview_lines = make_observable_collection(line_items)
        self.OnPropertyChanged("PreviewLines")
        self.OnPropertyChanged("LowConfidenceCountText")
        self.update_summary_counts()

    def apply_sam3d_verification_results(self, sam_res):
        """
        Updates preview lines and status text with Stage 2 SAM3D verification results.
        Updates IsApproved, PersistencePct on matching items, and appends any newly discovered details.
        """
        if not sam_res or not isinstance(sam_res, dict):
            self.Sam3dStatusText = "SAM3D: No results"
            return

        summary = sam_res.get("summary")
        verified_lines = sam_res.get("verified_lines") or []
        detail_elements = sam_res.get("detail_elements") or []

        if summary:
            self.Sam3dStatusText = str(summary)
        else:
            self.Sam3dStatusText = "SAM3D: %d lines verified, %d details discovered" % (
                len(verified_lines), len(detail_elements)
            )

        ver_map = {}
        for vl in verified_lines:
            if isinstance(vl, dict):
                v_uid = str(vl.get("uid", vl.get("id", "")))
                if v_uid:
                    ver_map[v_uid] = vl

        # Update existing preview lines
        for p in self._preview_lines:
            if p.Uid in ver_map:
                vl = ver_map[p.Uid]
                v_status = vl.get("verification_status", "")
                if "verified_confidence" in vl:
                    p.PersistencePct = float(vl["verified_confidence"] or 0.0)
                elif "confidence" in vl:
                    p.PersistencePct = float(vl["confidence"] or 0.0)
                elif "persistence_pct" in vl:
                    p.PersistencePct = float(vl["persistence_pct"] or 0.0)

                if v_status == "REJECTED_NOISE":
                    p.IsApproved = False
                elif "is_approved" in vl:
                    p.IsApproved = bool(vl["is_approved"])
                elif "approved" in vl:
                    p.IsApproved = bool(vl["approved"])

        # Append new detail elements if not already present
        existing_uids = set(p.Uid for p in self._preview_lines)
        for det in detail_elements:
            if not isinstance(det, dict):
                continue
            det_id = str(det.get("element_id", det.get("uid", "")))
            if not det_id or det_id in existing_uids:
                continue
            existing_uids.add(det_id)

            classification = str(det.get("classification", "Detail Element"))
            conf = float(det.get("confidence", 85.0) or 85.0)
            dim = det.get("dimensions_ft") or []
            thick_in = round(float(dim[1]) * 12.0, 1) if len(dim) >= 2 else 0.0

            raw_item = {
                "uid": det_id,
                "layer": "Preview_Openings" if ("Open" in classification or "Door" in classification or "Window" in classification) else "Preview_Walls",
                "name": classification,
                "thickness_in": thick_in,
                "persistence_pct": conf,
                "opening_class": classification if ("Open" in classification or "Door" in classification or "Window" in classification) else "-",
                "is_approved": True,
                "approved": True,
                "raw_detail": det
            }
            new_item = PreviewLineItem(raw_item, wall_type_names=self._get_wall_type_names_list())
            self._preview_lines.Add(new_item)

        self.OnPropertyChanged("PreviewLines")
        self.OnPropertyChanged("LowConfidenceCountText")
        self.OnPropertyChanged("Sam3dStatusText")

    def update_summary_counts(self):
        """Updates summary badges, checked counters, and bake eligibility."""
        wall_count = 0
        slab_count = 0
        level_count = 0
        total_count = 0
        checked_count = 0

        for cat in self._tree_categories:
            for ftype in cat.Children:
                for item in ftype.GridRows:
                    total_count += 1
                    if item.IsChecked:
                        checked_count += 1
                    cat_name = item.CategoryName
                    if cat_name == "Walls":
                        wall_count += 1
                    elif cat_name in ("Floors", "Ceilings"):
                        slab_count += 1
                    elif cat_name == "Levels":
                        level_count += 1

        self.WallCountText = "{} Walls".format(wall_count)
        self.SlabCountText = "{} Slabs".format(slab_count)
        self.LevelCountText = "{} Levels".format(level_count)

        pct = int(round((float(checked_count) / float(total_count) * 100.0))) if total_count > 0 else 0
        self.CheckedSummaryText = "{} / {} ({}%)".format(checked_count, total_count, pct)
        has_equip_box = any(r.ActionMode == "EquipmentBox" for r in self._cluster_regions)
        has_approved_preview = any(
            getattr(p, "IsApproved", False) and getattr(p, "LayerCategory", "") == "Preview_Walls"
            for p in (self._preview_lines or [])
        )
        self.CanBake = ((checked_count > 0 or has_equip_box or has_approved_preview) and not self._is_busy)
        self.ElementsTabButtonText = "2. Detected Elements & Types ({})".format(total_count)

    def _on_region_action_changed(self, region_item):
        """
        Updates RegionSummaryText and synchronizes candidate check states based on region bounds.
        """
        inc = sum(1 for r in self._cluster_regions if r.ActionMode == "Include")
        exc = sum(1 for r in self._cluster_regions if r.ActionMode == "Exclude")
        eq = sum(1 for r in self._cluster_regions if r.ActionMode == "EquipmentBox")
        self.RegionSummaryText = "Regions: {} Included | {} Excluded | {} Equip".format(inc, exc, eq)

        b = region_item.Bounds
        if b and len(b) >= 6:
            min_x, max_x, min_y, max_y, min_z, max_z = b[0], b[1], b[2], b[3], b[4], b[5]
            target_checked = (region_item.ActionMode == "Include")

            for cat in self._tree_categories:
                for ftype in cat.Children:
                    for item in ftype.GridRows:
                        rd = item.RawData or {}
                        mx, my, mz = None, None, None
                        if item.CategoryName == "Walls":
                            sp = rd.get("start_point")
                            ep = rd.get("end_point")
                            h = float(rd.get("height_ft", 10.0))
                            elev = item.ElevationFt
                            if sp and ep and len(sp) >= 2 and len(ep) >= 2:
                                mx = (sp[0] + ep[0]) / 2.0
                                my = (sp[1] + ep[1]) / 2.0
                                mz = elev + (h / 2.0)
                        elif item.CategoryName in ("Floors", "Ceilings"):
                            boundary = rd.get("boundary", [])
                            if boundary:
                                mx = sum(p[0] for p in boundary) / float(len(boundary))
                                my = sum(p[1] for p in boundary) / float(len(boundary))
                                mz = item.ElevationFt

                        if mx is not None and my is not None and mz is not None:
                            if (min_x - 0.05 <= mx <= max_x + 0.05 and
                                min_y - 0.05 <= my <= max_y + 0.05 and
                                min_z - 0.05 <= mz <= max_z + 0.05):
                                item.IsChecked = target_checked

        for cat in self._tree_categories:
            cat.update_aggregation()
            for ftype in cat.Children:
                ftype.update_aggregation()
        self.update_summary_counts()

    def add_custom_region(self, bounds, action="Exclude", name=None):
        """
        Appends a new custom RegionItem (e.g., REG_USER_1) to self.ClusterRegions,
        selects it (self.SelectedRegion), triggers _on_region_action_changed, and returns it.
        """
        user_count = sum(1 for r in self._cluster_regions if str(r.RegionId).startswith("REG_USER_"))
        idx = user_count + 1
        rid = "REG_USER_{}".format(idx)
        rname = name or "Exclude Box {}".format(idx)
        new_reg = RegionItem(
            region_id=rid,
            name=rname,
            bounds=bounds,
            point_count=0,
            action_mode=action,
            classification="User Box",
            on_action_changed=self._on_region_action_changed
        )
        self._cluster_regions.Add(new_reg)
        self.SelectedRegion = new_reg
        self._on_region_action_changed(new_reg)
        return new_reg

    def get_excluded_region_bounds(self):
        """Returns list of 6-float bounds for all regions with ActionMode == 'Exclude'."""
        return [list(r.Bounds) for r in self._cluster_regions if r.ActionMode == "Exclude"]

    def load_detection_results(self, results_dict, revit_catalog=None):
        """
        Builds pristine baseline from revit_catalog (AGENTS.md §6).
        Constructs proposed levels (negative temp IDs) alongside existing levels.
        Populates TreeCategories (Levels, Floors, Ceilings, Walls -> FamilyTypeNode -> CandidateElementItem).
        Integrates v7 2D slice averaging, datum, and cut-plane preview lines.
        """
        self._revit_catalog_baseline = dict(revit_catalog or self._revit_catalog_baseline or {})
        self.PointCloudAudit = results_dict.get("point_cloud_audit", {})

        # Store v7 Datum & Line-Averaged Network (ensure canonical UIDs for clean PreviewLines & Cage sync)
        self._datum = results_dict.get("datum") or {}
        had_missing_uid = False
        clean_avg = []
        for idx, ln in enumerate(results_dict.get("averaged_lines") or []):
            if isinstance(ln, dict):
                d = dict(ln)
                if not d.get("uid") and not d.get("id"):
                    d["uid"] = "wall_%d" % (idx + 1)
                    had_missing_uid = True
                elif not d.get("uid"):
                    d["uid"] = str(d["id"])
                clean_avg.append(d)
        self._averaged_lines = clean_avg
        self._openings = list(results_dict.get("openings") or [])
        raw_sm = results_dict.get("slice_manifest")
        if isinstance(raw_sm, dict):
            self._slice_manifest = raw_sm
        elif isinstance(raw_sm, list):
            self._slice_manifest = {
                "slices": list(raw_sm),
                "x_slices": [],
                "y_slices": [],
                "grid_meta": {}
            }
        else:
            self._slice_manifest = {}

        self._mri_axis = "Z"
        self._mri_slice_index = self._find_default_mri_slice_index("Z")
        self.OnPropertyChanged("MriAxis")
        self.OnPropertyChanged("MriSliceMaxIndex")
        self.OnPropertyChanged("MriSliceIndex")
        self.OnPropertyChanged("MriSliceLabelText")

        # Populate Cluster Regions
        raw_regions = results_dict.get("cluster_regions", [])
        region_items = []
        for idx, r_data in enumerate(raw_regions):
            rid = r_data.get("region_id", r_data.get("id", "REG_{}".format(idx + 1)))
            rname = r_data.get("name", "Region {}".format(idx + 1))
            rbounds = r_data.get("bounds", [0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
            pts_cnt = r_data.get("point_count", r_data.get("points_count", 0))
            action = r_data.get("action_mode", r_data.get("action", "Include"))
            classif = r_data.get("classification", "Cluster")
            reg_item = RegionItem(
                region_id=rid,
                name=rname,
                bounds=rbounds,
                point_count=pts_cnt,
                action_mode=action,
                classification=classif,
                on_action_changed=self._on_region_action_changed
            )
            region_items.append(reg_item)

        self.ClusterRegions = make_observable_collection(region_items)
        if region_items:
            self.SelectedRegion = region_items[0]
        else:
            self.SelectedRegion = None

        inc = sum(1 for r in self._cluster_regions if r.ActionMode == "Include")
        exc = sum(1 for r in self._cluster_regions if r.ActionMode == "Exclude")
        eq = sum(1 for r in self._cluster_regions if r.ActionMode == "EquipmentBox")
        self.RegionSummaryText = "Regions: {} Included | {} Excluded | {} Equip".format(inc, exc, eq)

        # Populate Macro Scan Zones
        raw_zones = results_dict.get("scan_zones", [])
        zone_items = []
        for idx, z_data in enumerate(raw_zones):
            zid = z_data.get("zone_id", z_data.get("id", "zone_{}".format(idx + 1)))
            zname = z_data.get("name", "Zone {}".format(idx + 1))
            zbounds = z_data.get("bounds", [0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
            zone_items.append(ScanZoneItem(zid, zname, zbounds))
        self.ScanZones = make_observable_collection(zone_items)
        if zone_items:
            self.SelectedScanZone = zone_items[0]
            if zone_items[0].Bounds and len(zone_items[0].Bounds) >= 6:
                z0, z1 = zone_items[0].Bounds[4], zone_items[0].Bounds[5]
                self.CurrentSliceText = "Z-Slice: {:+.1f}' to {:+.1f}'".format(z0, z1)
        else:
            self.SelectedScanZone = None
            self.CurrentSliceText = "Z-Slice: Full Range"

        # Populate Plan-Cut Slices and Closed Loops (v6)
        raw_slices = results_dict.get("plan_slices", [])
        slice_items = []
        for idx, s_data in enumerate(raw_slices):
            slice_items.append(parse_plan_slice_item(s_data, idx + 1))
        self.PlanSlices = make_observable_collection(slice_items)

        raw_loops = results_dict.get("closed_loops", [])
        loop_items = []
        for idx, l_data in enumerate(raw_loops):
            loop_items.append(parse_closed_loop_item(l_data, idx + 1))
        self.ClosedLoops = make_observable_collection(loop_items)
        if loop_items:
            self.SelectedClosedLoop = loop_items[0]
        else:
            self.SelectedClosedLoop = None

        # Pick the middle wall-rich slice (e.g. slice with max wall_line_count, falling back to middle slice)
        best_slice = None
        if slice_items:
            wall_slices = [s for s in slice_items if s.WallLineCount > 0]
            if wall_slices:
                max_walls = max(s.WallLineCount for s in wall_slices)
                top_slices = [s for s in wall_slices if s.WallLineCount == max_walls]
                mid_idx = len(slice_items) // 2
                best_slice = min(top_slices, key=lambda s: abs(slice_items.index(s) - mid_idx))
            else:
                best_slice = slice_items[len(slice_items) // 2]

        self.SelectedPlanSlice = best_slice

        self.SliceInspectorSummary = "{} Slices ({}' step) | {} Closed Loops".format(
            len(slice_items), self._slice_height_ft, len(self._closed_loops)
        )

        # 1. Parse Native Catalog Options
        native_levels = []
        level_by_key = {}
        for l_data in self._revit_catalog_baseline.get("levels", []):
            opt = RevitTypeOption(
                l_data.get("id"),
                l_data.get("name", "Level"),
                l_data.get("elevation", 0.0)
            )
            native_levels.append(opt)
            level_by_key[opt.Id] = opt
            level_by_key[str(opt.Id)] = opt
        native_levels.sort(key=lambda lvl: lvl.MetricValue)

        native_walls = []
        for w_data in self._revit_catalog_baseline.get("wall_types", []):
            native_walls.append(RevitTypeOption(
                w_data.get("id"),
                w_data.get("name", "Wall Type"),
                w_data.get("width", w_data.get("thickness", 0.0))
            ))
        native_walls.sort(key=lambda wt: wt.Name)

        native_floors = []
        for f_data in self._revit_catalog_baseline.get("floor_types", []):
            native_floors.append(RevitTypeOption(
                f_data.get("id"),
                f_data.get("name", "Floor Type"),
                f_data.get("thickness", 0.0)
            ))
        native_floors.sort(key=lambda ft: ft.Name)

        native_ceilings = []
        for c_data in self._revit_catalog_baseline.get("ceiling_types", []):
            native_ceilings.append(RevitTypeOption(
                c_data.get("id"),
                c_data.get("name", "Ceiling Type"),
                c_data.get("thickness", 0.0)
            ))
        native_ceilings.sort(key=lambda ct: ct.Name)

        # 2. Integrate Proposed Levels (Negative temp IDs like -1001)
        all_levels = list(native_levels)
        raw_levels = results_dict.get("levels", [])
        for idx, pl in enumerate(raw_levels):
            temp_id = pl.get("temp_id", -1001 - idx)
            elev = float(pl.get("elevation_ft", 0.0))
            name = pl.get("name", "Proposed Level {}".format(idx + 1))
            lvl_opt = RevitTypeOption(temp_id, name, elev)
            all_levels.append(lvl_opt)
            level_by_key[temp_id] = lvl_opt
            level_by_key[str(temp_id)] = lvl_opt
            uid = pl.get("uid")
            if uid:
                level_by_key[uid] = lvl_opt
                level_by_key[str(uid)] = lvl_opt
        all_levels.sort(key=lambda lvl: lvl.MetricValue)

        self.Levels = make_observable_collection(all_levels)
        self.WallTypes = make_observable_collection(native_walls)
        self.FloorTypes = make_observable_collection(native_floors)
        self.CeilingTypes = make_observable_collection(native_ceilings)

        # Populate v7 / v7.3 PreviewLines now that WallTypes are loaded
        raw_pl = results_dict.get("preview_lines")
        if raw_pl is not None and len(raw_pl) > 0 and not had_missing_uid:
            self._raw_preview_lines_cache = [
                dict(p.RawDict) if isinstance(p, PreviewLineItem) else dict(p)
                for p in raw_pl
            ]
            wt_names = self._get_wall_type_names_list()
            min_pers = float(self._min_persistence_pct or 0.0)
            filtered_pl = []
            for p in raw_pl:
                if self._extract_item_persistence(p) < min_pers:
                    continue
                if isinstance(p, PreviewLineItem):
                    filtered_pl.append(p)
                else:
                    filtered_pl.append(PreviewLineItem(p, wall_type_names=wt_names))
            self._preview_lines = make_observable_collection(filtered_pl)
        else:
            self._raw_preview_lines_cache = []
            self.refresh_preview_lines_at_cut()

        self.OnPropertyChanged("DatumSummaryText")
        self.OnPropertyChanged("PreviewLines")
        self.OnPropertyChanged("LowConfidenceCountText")
        self.OnPropertyChanged("ReferenceCutText")

        # Helper to find nearest level
        def find_nearest_level(elev):
            if not all_levels:
                return None
            return min(all_levels, key=lambda lvl: abs(lvl.MetricValue - elev))

        # Helper to find closest thickness match
        def find_closest_type(type_collection, thickness):
            if not type_collection:
                return None
            valid_types = [t for t in type_collection if t.MetricValue > 0.001]
            if not valid_types:
                return type_collection[0]
            return min(valid_types, key=lambda t: abs(t.MetricValue - thickness))

        # 3. Build Category and Family Nodes
        categories_dict = {}
        for cat_name in ["Levels", "Floors", "Ceilings", "Walls"]:
            cat_node = CategoryNode(cat_name, on_change_callback=self.update_summary_counts)
            categories_dict[cat_name] = cat_node

        # Populate Levels
        for idx, lvl_data in enumerate(raw_levels):
            uid = lvl_data.get("uid") or "lvl_{}".format(idx)
            name = lvl_data.get("name", "Proposed Level {}".format(idx + 1))
            elev = float(lvl_data.get("elevation_ft", 0.0))
            detection_mode = lvl_data.get("detection_type", lvl_data.get("mode", "Elevation Slice"))
            item = CandidateElementItem(
                uid=uid,
                category_name="Levels",
                name=name,
                detection_mode=detection_mode,
                confidence=lvl_data.get("confidence", 95.0),
                raw_data=lvl_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(lvl_data.get("checked", True))
            item.ElevationFt = elev
            item.DimensionsText = "Elev: {:+.2f} ft".format(elev)
            item.AvailableTypes = self.Levels
            matched_lvl = level_by_key.get(lvl_data.get("temp_id")) or level_by_key.get(uid) or find_nearest_level(elev)
            item.SelectedRevitType = matched_lvl
            ftype_key = "Proposed Level" if not lvl_data.get("is_existing") else "Existing Level"
            ftype_node = next((fn for fn in categories_dict["Levels"].Children if fn.Name == ftype_key), None)
            if not ftype_node:
                ftype_node = FamilyTypeNode(ftype_key, categories_dict["Levels"], on_change_callback=self.update_summary_counts)
                categories_dict["Levels"].Children.Add(ftype_node)
            item._parent_node = ftype_node
            ftype_node.GridRows.Add(item)

        # Populate Floors
        raw_floors = results_dict.get("floors", [])
        for idx, fl_data in enumerate(raw_floors):
            uid = fl_data.get("uid") or "floor_{}".format(idx)
            name = fl_data.get("name", "Floor-{:02d}".format(idx + 1))
            elev = float(fl_data.get("elevation_ft", 0.0))
            thick = float(fl_data.get("thickness_ft", 0.83))
            detection_mode = fl_data.get("detection_type", fl_data.get("mode", "Horizontal-Slab"))
            item = CandidateElementItem(
                uid=uid,
                category_name="Floors",
                name=name,
                detection_mode=detection_mode,
                confidence=fl_data.get("confidence", 90.0),
                raw_data=fl_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(fl_data.get("checked", True))
            item.ElevationFt = elev
            item.ThicknessFt = thick
            boundary = fl_data.get("boundary", [])
            v_cnt = len(boundary)
            if v_cnt > 0:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft | Verts: {}".format(elev, thick, v_cnt)
            else:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft".format(elev, thick)
            item.AvailableTypes = self.FloorTypes

            matched_type = None
            if "matched_type_id" in fl_data and fl_data["matched_type_id"] is not None:
                mt_id = fl_data["matched_type_id"]
                matched_type = next((t for t in self.FloorTypes if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self.FloorTypes, thick)
            item.SelectedRevitType = matched_type

            matched_lvl = None
            if "matched_level_id" in fl_data and fl_data["matched_level_id"] is not None:
                ml_id = fl_data["matched_level_id"]
                matched_lvl = level_by_key.get(ml_id) or next((l for l in self.Levels if l.Id == ml_id or str(l.Id) == str(ml_id)), None)
            if not matched_lvl:
                matched_lvl = find_nearest_level(elev)
            item.AvailableLevels = self.Levels
            item.SelectedBaseLevel = matched_lvl

            ftype_key = matched_type.Name if matched_type else "Default Floor"
            ftype_node = next((fn for fn in categories_dict["Floors"].Children if fn.Name == ftype_key), None)
            if not ftype_node:
                ftype_node = FamilyTypeNode(ftype_key, categories_dict["Floors"], on_change_callback=self.update_summary_counts)
                categories_dict["Floors"].Children.Add(ftype_node)
            item._parent_node = ftype_node
            ftype_node.GridRows.Add(item)

        # Populate Ceilings
        raw_ceilings = results_dict.get("ceilings", [])
        for idx, c_data in enumerate(raw_ceilings):
            uid = c_data.get("uid") or "ceiling_{}".format(idx)
            name = c_data.get("name", "Ceiling-{:02d}".format(idx + 1))
            elev = float(c_data.get("elevation_ft", 9.0))
            thick = float(c_data.get("thickness_ft", 0.5))
            detection_mode = c_data.get("detection_type", c_data.get("mode", "Horizontal-Slab"))
            item = CandidateElementItem(
                uid=uid,
                category_name="Ceilings",
                name=name,
                detection_mode=detection_mode,
                confidence=c_data.get("confidence", 88.0),
                raw_data=c_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(c_data.get("checked", True))
            item.ElevationFt = elev
            item.ThicknessFt = thick
            boundary = c_data.get("boundary", [])
            v_cnt = len(boundary)
            if v_cnt > 0:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft | Verts: {}".format(elev, thick, v_cnt)
            else:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft".format(elev, thick)
            item.AvailableTypes = self.CeilingTypes

            matched_type = None
            if "matched_type_id" in c_data and c_data["matched_type_id"] is not None:
                mt_id = c_data["matched_type_id"]
                matched_type = next((t for t in self.CeilingTypes if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self.CeilingTypes, thick)
            item.SelectedRevitType = matched_type

            matched_lvl = None
            if "matched_level_id" in c_data and c_data["matched_level_id"] is not None:
                ml_id = c_data["matched_level_id"]
                matched_lvl = level_by_key.get(ml_id) or next((l for l in self.Levels if l.Id == ml_id or str(l.Id) == str(ml_id)), None)
            if not matched_lvl:
                matched_lvl = find_nearest_level(elev)
            item.AvailableLevels = self.Levels
            item.SelectedBaseLevel = matched_lvl

            ftype_key = matched_type.Name if matched_type else "Default Ceiling"
            ftype_node = next((fn for fn in categories_dict["Ceilings"].Children if fn.Name == ftype_key), None)
            if not ftype_node:
                ftype_node = FamilyTypeNode(ftype_key, categories_dict["Ceilings"], on_change_callback=self.update_summary_counts)
                categories_dict["Ceilings"].Children.Add(ftype_node)
            item._parent_node = ftype_node
            ftype_node.GridRows.Add(item)

        # Populate Walls
        raw_walls = results_dict.get("walls", [])
        wall_nodes_by_key = {}
        subcat_order = [
            "Full Walls",
            "Low / Parapet / Stepped Walls",
            "Ceiling Soffits / Bulkheads",
            "Equipment / Clutter Boxes"
        ]

        for idx, w_data in enumerate(raw_walls):
            uid = w_data.get("uid") or "wall_{}".format(idx)
            name = w_data.get("name", "Wall-{:02d}".format(idx + 1))
            length_ft = float(w_data.get("length_ft", 10.0))
            height_ft = float(w_data.get("height_ft", 10.0))
            thick = float(w_data.get("thickness_ft", 0.67))
            if "start_point" in w_data and len(w_data["start_point"]) >= 3:
                elev = float(w_data["start_point"][2])
            else:
                elev = float(w_data.get("elevation_ft", 0.0))

            base_elev = float(w_data.get("base_elevation_ft", elev))
            base_off = float(w_data.get("base_offset_ft", 0.0))
            subcat = w_data.get("wall_subcategory", "Full Walls")
            detection_mode = w_data.get("detection_type", w_data.get("mode", "RANSAC Plane"))

            item = CandidateElementItem(
                uid=uid,
                category_name="Walls",
                name=name,
                detection_mode=detection_mode,
                confidence=w_data.get("confidence", 92.0),
                raw_data=w_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(w_data.get("checked", True))
            item.SubCategoryName = subcat
            item.ThicknessFt = thick
            item.ElevationFt = base_elev
            item.BaseOffsetFt = base_off
            item.DimensionsText = "L: {:.1f}' | Base: {:+.1f}' | H: {:.1f}' | T: {:.2f}'".format(length_ft, base_elev, height_ft, thick)
            subcat_hex = WALL_SUBCATEGORY_COLORS.get(subcat, "#0078D7")
            item.AssignedColorBrush = hex_to_brush(subcat_hex)
            item.AvailableTypes = self.WallTypes

            matched_type = None
            if "matched_type_id" in w_data and w_data["matched_type_id"] is not None:
                mt_id = w_data["matched_type_id"]
                matched_type = next((t for t in self.WallTypes if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self.WallTypes, thick)
            item.SelectedRevitType = matched_type

            matched_base = None
            if "matched_base_level_id" in w_data and w_data["matched_base_level_id"] is not None:
                mbl_id = w_data["matched_base_level_id"]
                matched_base = level_by_key.get(mbl_id) or next((l for l in self.Levels if l.Id == mbl_id or str(l.Id) == str(mbl_id)), None)
            if not matched_base:
                matched_base = find_nearest_level(base_elev)

            # CRITICAL: Only set item.SelectedTopLevel = matched_top when subcat == "Full Walls" AND w_data.get("matched_top_level_id") is not None
            if subcat == "Full Walls" and w_data.get("matched_top_level_id") is not None:
                mtl_id = w_data["matched_top_level_id"]
                matched_top = level_by_key.get(mtl_id) or next((l for l in self.Levels if l.Id == mtl_id or str(l.Id) == str(mtl_id)), None)
                if not matched_top:
                    matched_top = find_nearest_level(base_elev + height_ft)
                item.SelectedTopLevel = matched_top
            else:
                item.SelectedTopLevel = None

            item.AvailableLevels = self.Levels
            item.SelectedBaseLevel = matched_base
            item.LocationLineMode = w_data.get("location_line", "WallCenterline")

            ftype_key = "{}: {}".format(subcat, matched_type.Name if matched_type else "Generic Wall")
            if ftype_key not in wall_nodes_by_key:
                ftype_node = FamilyTypeNode(ftype_key, categories_dict["Walls"], on_change_callback=self.update_summary_counts)
                ftype_node._default_hex = subcat_hex
                ftype_node.AssignedColorBrush = hex_to_brush(subcat_hex)
                wall_nodes_by_key[ftype_key] = (subcat, ftype_node)
            else:
                _, ftype_node = wall_nodes_by_key[ftype_key]

            item._parent_node = ftype_node
            ftype_node.GridRows.Add(item)

        # Sort and add FamilyTypeNodes in clean order: Full Walls, Low / Parapet / Stepped Walls, Ceiling Soffits / Bulkheads, Equipment / Clutter Boxes
        def wall_node_sort_key(item_tuple):
            f_key, (scat, f_node) = item_tuple
            scat_idx = subcat_order.index(scat) if scat in subcat_order else 99
            return (scat_idx, f_node.Name)

        sorted_wall_nodes = sorted(wall_nodes_by_key.items(), key=wall_node_sort_key)
        for _, (_, f_node) in sorted_wall_nodes:
            categories_dict["Walls"].Children.Add(f_node)

        # 4. Finalize Tree and Row Collections
        tree_list = make_observable_collection()
        for cat_name in ["Levels", "Floors", "Ceilings", "Walls"]:
            cat = categories_dict[cat_name]
            cat.update_aggregation()
            for ftype in cat.Children:
                ftype.update_aggregation()
            tree_list.Add(cat)

        self.TreeCategories = tree_list

        # Default selection: Wall category or first category with rows
        default_node = next((c for c in tree_list if c.Name == "Walls" and len(c.GridRows) > 0), None)
        if not default_node:
            default_node = next((c for c in tree_list if len(c.GridRows) > 0), tree_list[0] if tree_list else None)

        self.SelectedNode = default_node
        if default_node:
            default_node.IsSelected = True
            self.ActiveGridRows = default_node.GridRows

        # Reset Z-Clip range to scan bounds
        scan_bounds = results_dict.get("bounds") or results_dict.get("scan_bounds")
        self.reset_z_clip_to_scan_bounds(bounds=scan_bounds)

        self.update_summary_counts()
        total_cand = sum(len(c.GridRows) for c in tree_list)
        self.StatusMessage = "Scan completed. Discovered {} candidate elements across {} categories.".format(
            total_cand, len(tree_list)
        )

    def append_interactive_results(self, results_dict, revit_catalog=None):
        """
        Without clearing existing TreeCategories, parses any new 'levels', 'floors', 'ceilings', 'walls'
        returned by '+ Pick Wall' or '+ Pick Slab' using the same type/level matching logic
        (creating unique UIDs like 'WALL_PICK_1' so UIDs never collide with existing items).
        Adds new CandidateElementItems into CategoryNode -> FamilyTypeNode, updates PointCloudAudit /
        aggregations / counts, selects target CategoryNode, sets ActiveGridRows, and selects newly
        appended item (SelectedGridItem).
        """
        if revit_catalog:
            self._revit_catalog_baseline.update(revit_catalog)

        # If tree categories have not been initialized yet, run load_detection_results
        if not self._tree_categories or len(self._tree_categories) == 0:
            self.load_detection_results(results_dict, self._revit_catalog_baseline)
            return

        # Build quick lookups for levels and types
        level_by_key = {}
        for lvl in self._levels:
            level_by_key[lvl.Id] = lvl
            level_by_key[str(lvl.Id)] = lvl

        def find_nearest_level(elev):
            if not self._levels or len(self._levels) == 0:
                return None
            return min(self._levels, key=lambda lvl: abs(lvl.MetricValue - elev))

        def find_closest_type(type_collection, thickness):
            if not type_collection or len(type_collection) == 0:
                return None
            valid_types = [t for t in type_collection if t.MetricValue > 0.001]
            if not valid_types:
                return type_collection[0]
            return min(valid_types, key=lambda t: abs(t.MetricValue - thickness))

        # Collect all existing UIDs across all categories
        existing_uids = set()
        categories_dict = {}
        for cat in self._tree_categories:
            categories_dict[cat.Name] = cat
            for ftype in cat.Children:
                for item in ftype.GridRows:
                    existing_uids.add(item.ElementUid)

        newly_added_items = []
        target_category = None

        # 1. Append Levels
        raw_levels = results_dict.get("levels", [])
        for lvl_data in raw_levels:
            uid = lvl_data.get("uid")
            if not uid or uid in existing_uids:
                c = 1
                while "LVL_PICK_{}".format(c) in existing_uids:
                    c += 1
                uid = "LVL_PICK_{}".format(c)
            existing_uids.add(uid)

            elev = float(lvl_data.get("elevation_ft", 0.0))
            name = lvl_data.get("name", "Level (Pick)")
            item = CandidateElementItem(
                uid=uid,
                category_name="Levels",
                name=name,
                detection_mode=lvl_data.get("detection_type", lvl_data.get("mode", "Interactive Pick")),
                confidence=lvl_data.get("confidence", 95.0),
                raw_data=lvl_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(lvl_data.get("checked", True))
            item.ElevationFt = elev
            item.DimensionsText = "Elev: {:+.2f} ft".format(elev)
            item.AvailableTypes = self._levels
            matched_lvl = level_by_key.get(lvl_data.get("temp_id")) or level_by_key.get(uid) or find_nearest_level(elev)
            item.SelectedRevitType = matched_lvl

            cat_node = categories_dict.get("Levels")
            if cat_node:
                ftype_key = "Proposed Level" if not lvl_data.get("is_existing") else "Existing Level"
                ftype_node = next((fn for fn in cat_node.Children if fn.Name == ftype_key), None)
                if not ftype_node:
                    ftype_node = FamilyTypeNode(ftype_key, cat_node, on_change_callback=self.update_summary_counts)
                    cat_node.Children.Add(ftype_node)
                item._parent_node = ftype_node
                ftype_node.GridRows.Add(item)
                newly_added_items.append(item)
                target_category = cat_node

        # 2. Append Floors
        raw_floors = results_dict.get("floors", [])
        for fl_data in raw_floors:
            uid = fl_data.get("uid")
            if not uid or uid in existing_uids:
                c = 1
                while "FLOOR_PICK_{}".format(c) in existing_uids:
                    c += 1
                uid = "FLOOR_PICK_{}".format(c)
            existing_uids.add(uid)

            elev = float(fl_data.get("elevation_ft", 0.0))
            thick = float(fl_data.get("thickness_ft", 0.83))
            name = fl_data.get("name", "Floor-Pick")
            item = CandidateElementItem(
                uid=uid,
                category_name="Floors",
                name=name,
                detection_mode=fl_data.get("detection_type", fl_data.get("mode", "Interactive Pick")),
                confidence=fl_data.get("confidence", 92.0),
                raw_data=fl_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(fl_data.get("checked", True))
            item.ElevationFt = elev
            item.ThicknessFt = thick
            boundary = fl_data.get("boundary", [])
            v_cnt = len(boundary)
            if v_cnt > 0:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft | Verts: {}".format(elev, thick, v_cnt)
            else:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft".format(elev, thick)
            item.AvailableTypes = self._floor_types

            matched_type = None
            if "matched_type_id" in fl_data and fl_data["matched_type_id"] is not None:
                mt_id = fl_data["matched_type_id"]
                matched_type = next((t for t in self._floor_types if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self._floor_types, thick)
            item.SelectedRevitType = matched_type

            matched_lvl = None
            if "matched_level_id" in fl_data and fl_data["matched_level_id"] is not None:
                ml_id = fl_data["matched_level_id"]
                matched_lvl = level_by_key.get(ml_id) or next((l for l in self._levels if l.Id == ml_id or str(l.Id) == str(ml_id)), None)
            if not matched_lvl:
                matched_lvl = find_nearest_level(elev)
            item.AvailableLevels = self._levels
            item.SelectedBaseLevel = matched_lvl

            cat_node = categories_dict.get("Floors")
            if cat_node:
                ftype_key = matched_type.Name if matched_type else "Default Floor"
                ftype_node = next((fn for fn in cat_node.Children if fn.Name == ftype_key), None)
                if not ftype_node:
                    ftype_node = FamilyTypeNode(ftype_key, cat_node, on_change_callback=self.update_summary_counts)
                    cat_node.Children.Add(ftype_node)
                item._parent_node = ftype_node
                ftype_node.GridRows.Add(item)
                newly_added_items.append(item)
                target_category = cat_node

        # 3. Append Ceilings
        raw_ceilings = results_dict.get("ceilings", [])
        for c_data in raw_ceilings:
            uid = c_data.get("uid")
            if not uid or uid in existing_uids:
                c = 1
                while "CEILING_PICK_{}".format(c) in existing_uids:
                    c += 1
                uid = "CEILING_PICK_{}".format(c)
            existing_uids.add(uid)

            elev = float(c_data.get("elevation_ft", 9.0))
            thick = float(c_data.get("thickness_ft", 0.5))
            name = c_data.get("name", "Ceiling-Pick")
            item = CandidateElementItem(
                uid=uid,
                category_name="Ceilings",
                name=name,
                detection_mode=c_data.get("detection_type", c_data.get("mode", "Interactive Pick")),
                confidence=c_data.get("confidence", 90.0),
                raw_data=c_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(c_data.get("checked", True))
            item.ElevationFt = elev
            item.ThicknessFt = thick
            boundary = c_data.get("boundary", [])
            v_cnt = len(boundary)
            if v_cnt > 0:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft | Verts: {}".format(elev, thick, v_cnt)
            else:
                item.DimensionsText = "Elev: {:+.2f} ft | Thick: {:.2f} ft".format(elev, thick)
            item.AvailableTypes = self._ceiling_types

            matched_type = None
            if "matched_type_id" in c_data and c_data["matched_type_id"] is not None:
                mt_id = c_data["matched_type_id"]
                matched_type = next((t for t in self._ceiling_types if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self._ceiling_types, thick)
            item.SelectedRevitType = matched_type

            matched_lvl = None
            if "matched_level_id" in c_data and c_data["matched_level_id"] is not None:
                ml_id = c_data["matched_level_id"]
                matched_lvl = level_by_key.get(ml_id) or next((l for l in self._levels if l.Id == ml_id or str(l.Id) == str(ml_id)), None)
            if not matched_lvl:
                matched_lvl = find_nearest_level(elev)
            item.AvailableLevels = self._levels
            item.SelectedBaseLevel = matched_lvl

            cat_node = categories_dict.get("Ceilings")
            if cat_node:
                ftype_key = matched_type.Name if matched_type else "Default Ceiling"
                ftype_node = next((fn for fn in cat_node.Children if fn.Name == ftype_key), None)
                if not ftype_node:
                    ftype_node = FamilyTypeNode(ftype_key, cat_node, on_change_callback=self.update_summary_counts)
                    cat_node.Children.Add(ftype_node)
                item._parent_node = ftype_node
                ftype_node.GridRows.Add(item)
                newly_added_items.append(item)
                target_category = cat_node

        # 4. Append Walls
        raw_walls = results_dict.get("walls", [])
        subcat_order = [
            "Full Walls",
            "Low / Parapet / Stepped Walls",
            "Ceiling Soffits / Bulkheads",
            "Equipment / Clutter Boxes"
        ]
        for w_data in raw_walls:
            uid = w_data.get("uid")
            if not uid or uid in existing_uids:
                c = 1
                while "WALL_PICK_{}".format(c) in existing_uids:
                    c += 1
                uid = "WALL_PICK_{}".format(c)
            existing_uids.add(uid)

            name = w_data.get("name", "Wall-Pick")
            length_ft = float(w_data.get("length_ft", 10.0))
            height_ft = float(w_data.get("height_ft", 10.0))
            thick = float(w_data.get("thickness_ft", 0.67))
            if "start_point" in w_data and len(w_data["start_point"]) >= 3:
                elev = float(w_data["start_point"][2])
            else:
                elev = float(w_data.get("elevation_ft", 0.0))

            base_elev = float(w_data.get("base_elevation_ft", elev))
            base_off = float(w_data.get("base_offset_ft", 0.0))
            subcat = w_data.get("wall_subcategory", "Full Walls")
            detection_mode = w_data.get("detection_type", w_data.get("mode", "Interactive Pick"))

            item = CandidateElementItem(
                uid=uid,
                category_name="Walls",
                name=name,
                detection_mode=detection_mode,
                confidence=w_data.get("confidence", 92.0),
                raw_data=w_data,
                on_checked_changed=lambda itm: self.update_summary_counts()
            )
            item.IsChecked = bool(w_data.get("checked", True))
            item.SubCategoryName = subcat
            item.ThicknessFt = thick
            item.ElevationFt = base_elev
            item.BaseOffsetFt = base_off
            item.DimensionsText = "L: {:.1f}' | Base: {:+.1f}' | H: {:.1f}' | T: {:.2f}'".format(length_ft, base_elev, height_ft, thick)
            subcat_hex = WALL_SUBCATEGORY_COLORS.get(subcat, "#0078D7")
            item.AssignedColorBrush = hex_to_brush(subcat_hex)
            item.AvailableTypes = self._wall_types

            matched_type = None
            if "matched_type_id" in w_data and w_data["matched_type_id"] is not None:
                mt_id = w_data["matched_type_id"]
                matched_type = next((t for t in self._wall_types if t.Id == mt_id or str(t.Id) == str(mt_id)), None)
            if not matched_type:
                matched_type = find_closest_type(self._wall_types, thick)
            item.SelectedRevitType = matched_type

            matched_base = None
            if "matched_base_level_id" in w_data and w_data["matched_base_level_id"] is not None:
                mbl_id = w_data["matched_base_level_id"]
                matched_base = level_by_key.get(mbl_id) or next((l for l in self._levels if l.Id == mbl_id or str(l.Id) == str(mbl_id)), None)
            if not matched_base:
                matched_base = find_nearest_level(base_elev)

            # CRITICAL: Only set item.SelectedTopLevel = matched_top when subcat == "Full Walls" AND w_data.get("matched_top_level_id") is not None
            if subcat == "Full Walls" and w_data.get("matched_top_level_id") is not None:
                mtl_id = w_data["matched_top_level_id"]
                matched_top = level_by_key.get(mtl_id) or next((l for l in self._levels if l.Id == mtl_id or str(l.Id) == str(mtl_id)), None)
                if not matched_top:
                    matched_top = find_nearest_level(base_elev + height_ft)
                item.SelectedTopLevel = matched_top
            else:
                item.SelectedTopLevel = None

            item.AvailableLevels = self._levels
            item.SelectedBaseLevel = matched_base
            item.LocationLineMode = w_data.get("location_line", "WallCenterline")

            cat_node = categories_dict.get("Walls")
            if cat_node:
                ftype_key = "{}: {}".format(subcat, matched_type.Name if matched_type else "Generic Wall")
                ftype_node = next((fn for fn in cat_node.Children if fn.Name == ftype_key), None)
                if not ftype_node:
                    ftype_node = FamilyTypeNode(ftype_key, cat_node, on_change_callback=self.update_summary_counts)
                    ftype_node._default_hex = subcat_hex
                    ftype_node.AssignedColorBrush = hex_to_brush(subcat_hex)

                    # Keep children in sorted order
                    curr_children = list(cat_node.Children)
                    curr_children.append(ftype_node)
                    def sort_key(fn):
                        s_name = fn.Name.split(":")[0].strip()
                        s_idx = subcat_order.index(s_name) if s_name in subcat_order else 99
                        return (s_idx, fn.Name)
                    curr_children.sort(key=sort_key)
                    cat_node.Children = make_observable_collection(curr_children)

                item._parent_node = ftype_node
                ftype_node.GridRows.Add(item)
                newly_added_items.append(item)
                target_category = cat_node

        if "scan_zones" in results_dict and results_dict["scan_zones"]:
            raw_zones = results_dict.get("scan_zones", [])
            zone_items = []
            for idx, z_data in enumerate(raw_zones):
                zid = z_data.get("zone_id", z_data.get("id", "zone_{}".format(idx + 1)))
                zname = z_data.get("name", "Zone {}".format(idx + 1))
                zbounds = z_data.get("bounds", [0.0, 0.0, 0.0, 0.0, 0.0, 0.0])
                zone_items.append(ScanZoneItem(zid, zname, zbounds))
            self.ScanZones = make_observable_collection(zone_items)
            if zone_items and not self.SelectedScanZone:
                self.SelectedScanZone = zone_items[0]
                if zone_items[0].Bounds and len(zone_items[0].Bounds) >= 6:
                    z0, z1 = zone_items[0].Bounds[4], zone_items[0].Bounds[5]
                    self.CurrentSliceText = "Z-Slice: {:+.1f}' to {:+.1f}'".format(z0, z1)

        if "point_cloud_audit" in results_dict and results_dict["point_cloud_audit"]:
            self.PointCloudAudit = results_dict["point_cloud_audit"]

        # Update aggregations
        for cat in self._tree_categories:
            cat.update_aggregation()
            for ftype in cat.Children:
                ftype.update_aggregation()

        self.update_summary_counts()

        if newly_added_items:
            last_item = newly_added_items[-1]
            if target_category:
                target_category.IsSelected = True
                self.SelectedNode = target_category
                self.ActiveGridRows = target_category.GridRows
            self.SelectedGridItem = last_item
            self.StatusMessage = "Added interactive element {} to {}.".format(last_item.Name, last_item.CategoryName)

    def get_checked_candidates(self):
        """Returns flat list of all checked CandidateElementItems across all categories."""
        checked = []
        for cat in self._tree_categories:
            for ftype in cat.Children:
                for item in ftype.GridRows:
                    if item.IsChecked:
                        checked.append(item)
        return checked

    def build_candidate_dicts(self, checked_only=True):
        """
        Constructs dictionary keyed by category ('levels', 'walls', 'floors', 'ceilings', 'equipment_boxes')
        containing to_bake_dict() representations for candidate items and equipment boxes.
        """
        out = {
            "levels": [],
            "walls": [],
            "floors": [],
            "ceilings": [],
            "equipment_boxes": []
        }
        for cat in self._tree_categories:
            cat_key = str(cat.Name).lower()
            if cat_key not in out:
                continue
            for ftype in cat.Children:
                for item in ftype.GridRows:
                    if checked_only and not item.IsChecked:
                        continue
                    out[cat_key].append(item.to_bake_dict())

        for r in self._cluster_regions:
            if r.ActionMode == "EquipmentBox":
                out["equipment_boxes"].append({
                    "region_id": r.RegionId,
                    "name": r.Name,
                    "bounds": list(r.Bounds),
                    "checked": True
                })

        return out

    def build_approved_preview_wall_dicts(self):
        """
        Builds native Revit wall bake dicts from approved PreviewLines (LayerCategory == 'Preview_Walls').
        Applies perpendicular centerline shift (+/- 0.5 * wall_thickness_ft) when WallSideMode
        is 'Finish Face: Exterior' or 'Finish Face: Interior', and resolves wall_type_id
        from self._wall_types by SelectedWallTypeName.
        """
        wall_dicts = []
        wt_by_name = {}
        for wt in (self._wall_types or []):
            wt_by_name[str(wt.Name)] = wt

        avg_by_uid = {}
        for al in (self._averaged_lines or []):
            if isinstance(al, dict):
                al_uid = str(al.get("uid") or al.get("id") or "")
                if al_uid:
                    avg_by_uid[al_uid] = al

        datum = self._datum if isinstance(self._datum, dict) else {}
        z_floor = float(datum.get("z_floor", 0.0) or 0.0)
        z_ceil = datum.get("z_ceiling")
        if z_ceil is not None:
            default_height = max(0.5, float(z_ceil) - z_floor)
        else:
            default_height = max(0.5, float(datum.get("story_height", 10.0) or 10.0))

        all_levels = list(self._levels or [])

        for idx, p in enumerate(self._preview_lines or []):
            if not getattr(p, "IsApproved", False):
                continue
            if getattr(p, "LayerCategory", "") != "Preview_Walls":
                continue

            raw = p.RawDict if hasattr(p, "RawDict") else {}
            sp = raw.get("start_point") or raw.get("start")
            ep = raw.get("end_point") or raw.get("end")
            if not sp or not ep or len(sp) < 2 or len(ep) < 2:
                continue

            sx = float(sp[0])
            sy = float(sp[1])
            ex = float(ep[0])
            ey = float(ep[1])
            dx = ex - sx
            dy = ey - sy
            length_ft = math.hypot(dx, dy)
            if length_ft < 0.05:
                continue

            wt_name = str(getattr(p, "SelectedWallTypeName", "") or raw.get("wall_type_name", "") or "")
            matched_wt = wt_by_name.get(wt_name)
            wt_id = matched_wt.Id if matched_wt is not None else None

            if matched_wt is not None and float(matched_wt.MetricValue or 0.0) > 0.001:
                wall_thickness_ft = float(matched_wt.MetricValue)
            elif raw.get("thickness_ft") is not None:
                wall_thickness_ft = float(raw.get("thickness_ft") or 0.5)
            elif raw.get("thickness_in") is not None:
                wall_thickness_ft = float(raw.get("thickness_in") or 6.0) / 12.0
            elif raw.get("nominal_in") is not None:
                wall_thickness_ft = float(raw.get("nominal_in") or 6.0) / 12.0
            else:
                wall_thickness_ft = 0.5

            ux = dx / length_ft
            uy = dy / length_ft
            nx = -uy
            ny = ux

            side_mode = str(getattr(p, "WallSideMode", "Centerline") or "Centerline")
            if side_mode == "Finish Face: Exterior":
                offset = 0.5 * wall_thickness_ft
            elif side_mode == "Finish Face: Interior":
                offset = -0.5 * wall_thickness_ft
            else:
                offset = 0.0

            sx_c = sx + nx * offset
            sy_c = sy + ny * offset
            ex_c = ex + nx * offset
            ey_c = ey + ny * offset

            al_info = avg_by_uid.get(str(getattr(p, "Uid", "")), {})
            base_z = float(al_info.get("z_min", raw.get("base_elevation_ft", z_floor)) or z_floor)
            if al_info.get("z_max") is not None and al_info.get("z_min") is not None:
                height_ft = max(0.5, float(al_info["z_max"]) - float(al_info["z_min"]))
            else:
                height_ft = max(0.5, float(al_info.get("height_ft", raw.get("height_ft", default_height)) or default_height))

            base_lvl_id = None
            if all_levels:
                nearest_lvl = min(all_levels, key=lambda lv: abs(float(lv.MetricValue) - base_z))
                base_lvl_id = nearest_lvl.Id

            wall_dicts.append({
                "uid": str(getattr(p, "Uid", "") or ("preview_wall_%d" % (idx + 1))),
                "category": "Walls",
                "name": str(getattr(p, "Name", "") or ("Wall-%02d" % (idx + 1))),
                "checked": True,
                "is_checked": True,
                "start_point": [round(sx_c, 4), round(sy_c, 4), round(base_z, 4)],
                "end_point": [round(ex_c, 4), round(ey_c, 4), round(base_z, 4)],
                "thickness_ft": round(wall_thickness_ft, 4),
                "height_ft": round(height_ft, 4),
                "length_ft": round(length_ft, 4),
                "base_elevation_ft": round(base_z, 4),
                "elevation_ft": round(base_z, 4),
                "base_offset_ft": 0.0,
                "matched_type_id": wt_id,
                "wall_type_id": wt_id,
                "wall_type_name": wt_name,
                "matched_base_level_id": base_lvl_id,
                "wall_side_mode": side_mode,
                "location_line": "WallCenterline",
                "wall_subcategory": "Full Walls",
                "persistence_pct": float(getattr(p, "PersistencePct", 100.0) or 0.0)
            })

        return wall_dicts

    # --- v5 3D Studio & Point Cloud Methods ---

    def reset_z_clip_to_scan_bounds(self, bounds=None):
        """
        Resets ScanZMinFt, ScanZMaxFt, ZMinClipFt, and ZMaxClipFt to scan bounds.
        If bounds (len >= 6) is passed, uses (bounds[4], bounds[5]). Otherwise gathers
        all Z coords from scan_zones, cluster_regions, point_cloud_audit samples,
        and candidate elements. Fallback (-10.0, 50.0).
        Ensures z_max >= z_min + 1.0.
        """
        z_min = None
        z_max = None

        if bounds and len(bounds) >= 6:
            try:
                z_min = float(bounds[4])
                z_max = float(bounds[5])
            except Exception:
                z_min, z_max = None, None

        if z_min is None or z_max is None:
            z_vals = []

            for z in self._scan_zones:
                if z.Bounds and len(z.Bounds) >= 6:
                    z_vals.append(float(z.Bounds[4]))
                    z_vals.append(float(z.Bounds[5]))

            for r in self._cluster_regions:
                if r.Bounds and len(r.Bounds) >= 6:
                    z_vals.append(float(r.Bounds[4]))
                    z_vals.append(float(r.Bounds[5]))

            if isinstance(self._point_cloud_audit, dict):
                for k in ("inlier_sample", "noise_sample", "sample_points"):
                    samples = self._point_cloud_audit.get(k) or []
                    for pt in samples:
                        if pt and len(pt) >= 3:
                            try:
                                z_vals.append(float(pt[2]))
                            except Exception:
                                pass

            for cat in self._tree_categories:
                for ftype in cat.Children:
                    for item in ftype.GridRows:
                        if item.ElevationFt is not None:
                            try:
                                elev = float(item.ElevationFt)
                                z_vals.append(elev)
                                rd = item.RawData or {}
                                h = float(rd.get("height_ft", 0.0) or 0.0)
                                if h > 0:
                                    z_vals.append(elev + h)
                            except Exception:
                                pass

            if z_vals:
                z_min = min(z_vals)
                z_max = max(z_vals)
            else:
                z_min = -10.0
                z_max = 50.0

        if z_max < z_min + 1.0:
            z_max = z_min + 1.0

        z_min = round(z_min, 1)
        z_max = round(z_max, 1)

        self.ScanZMinFt = z_min
        self.ScanZMaxFt = z_max
        self.ZMinClipFt = z_min
        self.ZMaxClipFt = z_max

    def apply_marquee_to_regions(self, region_screen_boxes, marquee_rect, target_action="Exclude"):
        """
        Applies target_action ("Exclude", "Include", "EquipmentBox", or "Toggle")
        to all RegionItems in region_screen_boxes whose 2D screen bounding boxes
        overlap marquee_rect (x0, y0, x1, y1).
        Updates StatusMessage and returns list of modified RegionItem objects.
        """
        if not marquee_rect or len(marquee_rect) < 4:
            return []

        mx0 = min(float(marquee_rect[0]), float(marquee_rect[2]))
        mx1 = max(float(marquee_rect[0]), float(marquee_rect[2]))
        my0 = min(float(marquee_rect[1]), float(marquee_rect[3]))
        my1 = max(float(marquee_rect[1]), float(marquee_rect[3]))

        modified = []
        for entry in (region_screen_boxes or []):
            if not entry or len(entry) < 5:
                continue
            reg_item = entry[0]
            rx0, ry0, rx1, ry1 = entry[1], entry[2], entry[3], entry[4]
            nrx0 = min(float(rx0), float(rx1))
            nrx1 = max(float(rx0), float(rx1))
            nry0 = min(float(ry0), float(ry1))
            nry1 = max(float(ry0), float(ry1))

            if not (nrx1 < mx0 or nrx0 > mx1 or nry1 < my0 or nry0 > my1):
                if target_action == "Toggle":
                    new_action = "Exclude" if reg_item.ActionMode == "Include" else "Include"
                else:
                    new_action = str(target_action)
                reg_item.ActionMode = new_action
                modified.append(reg_item)

        self.StatusMessage = "Marquee updated {} region(s) to action '{}'.".format(len(modified), target_action)
        return modified

    def export_studio_state_dict(self, scan_points=None, max_points=15000):
        """
        Builds and returns a JSON-serializable dictionary representing the current 3D Studio state:
        downsampled scan points, point cloud audit, cluster regions, candidates, Z-clip range, and counts.
        """
        def _safe_json_val(val):
            if val is None or isinstance(val, (bool, str, int, float)):
                return val
            try:
                if isinstance(val, unicode):
                    return val
            except NameError:
                pass
            if isinstance(val, (list, tuple)):
                return [_safe_json_val(item) for item in val]
            if isinstance(val, dict):
                res = {}
                for k, v in val.items():
                    res[str(k)] = _safe_json_val(v)
                return res
            if hasattr(val, "Value"):
                return int(val.Value)
            elif hasattr(val, "IntegerValue"):
                return int(val.IntegerValue)
            try:
                return int(val)
            except Exception:
                try:
                    return float(val)
                except Exception:
                    return str(val)

        pts = []
        if scan_points:
            n = len(scan_points)
            if n <= max_points:
                step = 1
            else:
                step = int(round(float(n) / float(max_points)))
                if step < 1:
                    step = 1
            for i in range(0, n, step):
                p = scan_points[i]
                if len(p) >= 6:
                    pts.append([
                        float(p[0]), float(p[1]), float(p[2]),
                        int(p[3]), int(p[4]), int(p[5])
                    ])
                elif len(p) >= 3:
                    pts.append([
                        float(p[0]), float(p[1]), float(p[2]),
                        200, 200, 200
                    ])
                if len(pts) >= max_points:
                    break

        audit = self._point_cloud_audit or {}
        inliers = audit.get("inlier_count", audit.get("inliers", audit.get("inliers_count", 0)))
        noise = audit.get("noise_count", audit.get("noise", 0))
        audit_dict = {
            "inlier_count": int(inliers or 0),
            "noise_count": int(noise or 0),
            "inlier_sample": _safe_json_val(audit.get("inlier_sample", [])),
            "noise_sample": _safe_json_val(audit.get("noise_sample", []))
        }

        regions_list = []
        for r in self._cluster_regions:
            b_list = [float(b) for b in r.Bounds] if r.Bounds else [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]
            regions_list.append({
                "region_id": str(r.RegionId),
                "name": str(r.Name),
                "classification": str(r.Classification),
                "action_mode": str(r.ActionMode),
                "point_count": int(r.PointCount or 0),
                "bounds": b_list,
                "dimensions_text": str(r.DimensionsText or "")
            })

        raw_candidates = self.build_candidate_dicts(checked_only=False)
        safe_candidates = _safe_json_val(raw_candidates)

        z_clip_dict = {
            "scan_z_min": float(self._scan_z_min_ft),
            "scan_z_max": float(self._scan_z_max_ft),
            "z_min_clip": float(self._z_min_clip_ft),
            "z_max_clip": float(self._z_max_clip_ft)
        }

        summary_dict = {
            "wall_count_text": str(self._wall_count_text),
            "slab_count_text": str(self._slab_count_text),
            "level_count_text": str(self._level_count_text),
            "checked_summary_text": str(self._checked_summary_text),
            "region_summary_text": str(self._region_summary_text),
            "noise_summary_text": str(self._noise_summary_text),
            "slice_inspector_summary": str(self._slice_inspector_summary)
        }

        slices_list = []
        for s in self._plan_slices:
            s_data = s.SliceData or {}
            slices_list.append({
                "slice_id": str(s.SliceId),
                "name": str(s.Name),
                "z_min_ft": float(s.ZMinFt),
                "z_max_ft": float(s.ZMaxFt),
                "point_count": int(s.PointCount or 0),
                "wall_line_count": int(s.WallLineCount or 0),
                "loop_count": int(s.LoopCount or 0),
                "equipment_count": int(s.EquipmentCount or 0),
                "display_summary": str(s.DisplaySummary or ""),
                "wall_lines": _safe_json_val(s_data.get("wall_lines", [])),
                "loops": _safe_json_val(s_data.get("loops", []))
            })

        loops_list = []
        for l in self._closed_loops:
            loops_list.append({
                "loop_id": str(l.LoopId),
                "name": str(l.Name),
                "area_sqft": float(l.AreaSqFt or 0.0),
                "center_text": str(l.CenterText or ""),
                "bounds_text": str(l.BoundsText or ""),
                "z_range_text": str(l.ZRangeText or ""),
                "equipment_count": int(l.EquipmentCount or 0),
                "vertices": _safe_json_val(l.Vertices or [])
            })

        return {
            "points": pts,
            "audit": audit_dict,
            "regions": regions_list,
            "candidates": safe_candidates,
            "z_clip": z_clip_dict,
            "summary": summary_dict,
            "plan_slices": _safe_json_val(slices_list),
            "closed_loops": _safe_json_val(loops_list)
        }

    def apply_studio_command(self, cmd_dict):
        """
        Dispatches and executes command dictionary received from WebGL 3D Studio or external bridge.
        Supports:
          - 'set_region_action'
          - 'bulk_region_action'
          - 'add_custom_region'
          - 'set_candidate_checked'
          - 'set_z_clip'
        Updates summary counts and returns response status dictionary.
        """
        data = cmd_dict or {}
        cmd = data.get("cmd", "")

        if cmd == "set_region_action":
            target_id = str(data.get("region_id", ""))
            action_mode = str(data.get("action_mode", "Include"))
            for r in self._cluster_regions:
                if str(r.RegionId) == target_id:
                    r.ActionMode = action_mode
                    break

        elif cmd == "bulk_region_action":
            region_ids = set(str(x) for x in data.get("region_ids", []))
            action_mode = str(data.get("action_mode", "Exclude"))
            for r in self._cluster_regions:
                if str(r.RegionId) in region_ids:
                    r.ActionMode = action_mode

        elif cmd == "add_custom_region":
            bounds = data.get("bounds")
            action = str(data.get("action_mode", "Exclude"))
            name = data.get("name")
            self.add_custom_region(bounds, action=action, name=name)

        elif cmd == "set_candidate_checked":
            target_uid = str(data.get("uid", ""))
            is_checked = bool(data.get("checked", True))
            found = False
            for cat in self._tree_categories:
                for ftype in cat.Children:
                    for item in ftype.GridRows:
                        if str(item.ElementUid) == target_uid or str(item.Name) == target_uid:
                            item.IsChecked = is_checked
                            found = True
                            break
                    if found:
                        break
                if found:
                    break

        elif cmd == "set_z_clip":
            if "z_min" in data:
                try:
                    self.ZMinClipFt = float(data["z_min"])
                except Exception:
                    pass
            elif "z_min_clip" in data:
                try:
                    self.ZMinClipFt = float(data["z_min_clip"])
                except Exception:
                    pass

            if "z_max" in data:
                try:
                    self.ZMaxClipFt = float(data["z_max"])
                except Exception:
                    pass
            elif "z_max_clip" in data:
                try:
                    self.ZMaxClipFt = float(data["z_max_clip"])
                except Exception:
                    pass

        self.update_summary_counts()
        return {
            "status": "ok",
            "revit_action": data.get("revit_action")
        }
