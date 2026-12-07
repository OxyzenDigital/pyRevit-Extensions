# -*- coding: utf-8 -*-
"""
ViewModels and Reactive State for Quantify & Measure v2.0.

Strict MVVM ViewModel layer. IronPython 2.7 + CPython 3 compatible.
Zero Revit API calls and zero hardcoded hex colors.
"""

import colorsys
import math

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("PresentationCore")
    clr.AddReference("PresentationFramework")
    clr.AddReference("WindowsBase")
    from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
    from System.Collections.ObjectModel import ObservableCollection
    from System.Windows.Input import ICommand
    from System.Windows.Media import SolidColorBrush, Color as WpfColor
    _HAS_CLR = True
except Exception:
    _HAS_CLR = False
    SolidColorBrush = None
    WpfColor = None

    class INotifyPropertyChanged(object):
        pass

    class PropertyChangedEventArgs(object):
        def __init__(self, name):
            self.PropertyName = name

    class ICommand(object):
        pass

    class _FallbackList(list):
        def Add(self, item):
            self.append(item)

        def Clear(self):
            del self[:]

        @property
        def Count(self):
            return len(self)

    class _FallbackObservableCollection(object):
        def __getitem__(self, _item):
            return _FallbackList

    ObservableCollection = _FallbackObservableCollection()

try:
    from .calculators import MaterialCalculator
except Exception:
    try:
        from quantifymeasure.calculators import MaterialCalculator
    except Exception:
        from calculators import MaterialCalculator


_NAMED_PALETTE = [
    ("Red", 220, 38, 38),
    ("Green", 22, 163, 74),
    ("Blue", 37, 99, 235),
    ("Yellow", 234, 179, 8),
    ("Cyan", 6, 182, 212),
    ("Magenta", 217, 70, 239),
    ("Orange", 249, 115, 22),
    ("Purple", 147, 51, 234),
    ("Lime", 132, 204, 22),
    ("Pink", 236, 72, 153),
    ("Teal", 20, 184, 166),
    ("Lavender", 196, 181, 253),
    ("Brown", 146, 64, 14),
    ("Beige", 245, 245, 220),
    ("Maroon", 128, 0, 0),
    ("Mint", 167, 243, 208),
    ("Olive", 128, 128, 0),
    ("Coral", 255, 127, 80),
    ("Navy", 0, 0, 128),
    ("Grey", 128, 128, 128),
    ("Gold", 255, 215, 0),
    ("Indigo", 75, 0, 130),
    ("Turquoise", 64, 224, 208),
    ("Violet", 139, 92, 246),
    ("Salmon", 250, 128, 114),
    ("Khaki", 240, 230, 140),
    ("Plum", 221, 160, 221),
]

_PRIMARY_MEASUREMENT_ORDER = (
    u"Area",
    u"Length",
    u"Cut Length",
    u"Volume",
    u"Perimeter",
    u"Width",
    u"Height",
    u"Thickness",
    u"Diameter",
)


def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def _new_obs(item_type=object):
    try:
        return ObservableCollection[item_type]()
    except Exception:
        return ObservableCollection[object]()


def _make_brush(rgb):
    if rgb is None or not _HAS_CLR or SolidColorBrush is None or WpfColor is None:
        return None
    try:
        r = max(0, min(255, int(rgb[0])))
        g = max(0, min(255, int(rgb[1])))
        b = max(0, min(255, int(rgb[2])))
        brush = SolidColorBrush(WpfColor.FromRgb(r, g, b))
        if getattr(brush, "CanFreeze", False):
            brush.Freeze()
        return brush
    except Exception:
        return None


def _normalize_rgb(rgb):
    if rgb is None:
        return None
    try:
        return (int(rgb[0]), int(rgb[1]), int(rgb[2]))
    except Exception:
        return None


def _normalize_dim_transparency(value, default=60):
    """Normalize dim transparency to an integer multiple of 10 in [10, 100]."""
    if isinstance(value, bool) or value is None:
        return int(default)
    try:
        val = float(value)
    except (TypeError, ValueError, OverflowError):
        return int(default)
    if math.isnan(val) or math.isinf(val):
        return int(default)
    snapped = int(round(val / 10.0) * 10)
    if snapped < 10:
        snapped = 10
    elif snapped > 100:
        snapped = 100
    return snapped


def format_value(val):
    """Format numeric quantity cleanly with 2 decimals or integer-like display."""
    if val is None:
        return u"-"
    try:
        num = float(val)
    except (TypeError, ValueError):
        return _to_str(val)

    if abs(num) < 1e-9:
        return u"0"
    rounded = round(num)
    if abs(num - rounded) < 1e-6:
        return u"{:,.0f}".format(float(rounded))
    return u"{:,.2f}".format(float(num))


def aggregate_rgb_colors(rgb_list):
    """Aggregate child RGB tuples: None if all None, (r,g,b) if uniform, (0,0,0) if mixed."""
    if not rgb_list:
        return None
    unique = set()
    for c in rgb_list:
        unique.add(_normalize_rgb(c))
    if len(unique) == 1:
        return next(iter(unique))
    return (0, 0, 0)


def generate_distinct_rgb(index):
    """Generate a visually distinct (r, g, b) tuple using golden-ratio HSV spacing."""
    golden_ratio = 0.618033988749895
    h = (float(index) * golden_ratio) % 1.0
    s = 0.68
    v = 0.90
    r_f, g_f, b_f = colorsys.hsv_to_rgb(h, s, v)
    r = max(0, min(255, int(round(r_f * 255.0))))
    g = max(0, min(255, int(round(g_f * 255.0))))
    b = max(0, min(255, int(round(b_f * 255.0))))
    return (r, g, b)


# ---------------------------------------------------------------------------
# Base MVVM Infrastructure
# ---------------------------------------------------------------------------

class ViewModelBase(INotifyPropertyChanged):
    """Base ViewModel implementing INotifyPropertyChanged."""

    def __init__(self):
        self._property_changed_handlers = []

    def add_PropertyChanged(self, handler):
        if handler not in self._property_changed_handlers:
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


class RelayCommand(ICommand):
    """ICommand implementation compatible with IronPython 2.7 and CPython 3."""

    def __init__(self, action, can_execute=None):
        self.action = action
        self.can_execute = can_execute
        self._can_execute_handlers = []

    def add_CanExecuteChanged(self, handler):
        if handler not in self._can_execute_handlers:
            self._can_execute_handlers.append(handler)

    def remove_CanExecuteChanged(self, handler):
        if handler in self._can_execute_handlers:
            self._can_execute_handlers.remove(handler)

    def CanExecute(self, parameter=None):
        if self.can_execute is not None:
            return bool(self.can_execute())
        return True

    def Execute(self, parameter=None):
        if self.CanExecute(parameter):
            self.action()

    def RaiseCanExecuteChanged(self):
        try:
            import System
            args = System.EventArgs.Empty
        except Exception:
            args = None
        for handler in list(self._can_execute_handlers):
            try:
                handler(self, args)
            except Exception:
                pass


class ColorOption(ViewModelBase):
    """Named color swatch item for the Color ComboBox."""

    def __init__(self, name, r, g, b):
        ViewModelBase.__init__(self)
        self._name = _to_str(name)
        self._r = int(r)
        self._g = int(g)
        self._b = int(b)
        self._brush = _make_brush((self._r, self._g, self._b))

    @property
    def Name(self):
        return self._name

    @property
    def R(self):
        return self._r

    @property
    def G(self):
        return self._g

    @property
    def B(self):
        return self._b

    @property
    def RgbTuple(self):
        return (self._r, self._g, self._b)

    @property
    def Brush(self):
        return self._brush


# ---------------------------------------------------------------------------
# Hierarchical Tree & DataGrid Row Models
# ---------------------------------------------------------------------------

class InstanceItem(ViewModelBase):
    """Leaf element row representing a single Revit element instance."""

    def __init__(
        self,
        element_id,
        name,
        category_name,
        family_name,
        level_name,
        value,
        unit_label,
        measurement_name,
        raw_metrics=None,
        color_rgb=None,
        calculated_value=u"-",
        breadcrumb=u"",
    ):
        ViewModelBase.__init__(self)
        self._id = int(element_id)
        self._name = _to_str(name)
        self._category_name = _to_str(category_name)
        self._family_name = _to_str(family_name)
        self._level_name = _to_str(level_name) or u"-"
        self._value = float(value) if value is not None else 0.0
        self._unit_label = _to_str(unit_label)
        self._measurement_name = _to_str(measurement_name)
        self._raw_metrics = dict(raw_metrics or {})
        self._calculated_value = _to_str(calculated_value) or u"-"
        self._breadcrumb = _to_str(breadcrumb)
        self._color_rgb = _normalize_rgb(color_rgb)
        self._assigned_color_brush = _make_brush(self._color_rgb)

    @property
    def Id(self):
        return self._id

    @property
    def Name(self):
        return self._name

    @property
    def Type(self):
        return u"Element"

    @property
    def CategoryName(self):
        return self._category_name

    @property
    def FamilyName(self):
        return self._family_name

    @property
    def LevelName(self):
        return self._level_name

    @property
    def Count(self):
        return 1

    @property
    def CountText(self):
        return u"1 ea"

    @property
    def CountBadge(self):
        return u"Qty: 1"

    @property
    def Value(self):
        return self._value

    @property
    def UnitLabel(self):
        return self._unit_label

    @property
    def DisplayValue(self):
        val_txt = format_value(self._value)
        if self._unit_label:
            return u"{} {}".format(val_txt, self._unit_label)
        return val_txt

    @property
    def CalculatedValue(self):
        return self._calculated_value

    @CalculatedValue.setter
    def CalculatedValue(self, value):
        sval = _to_str(value) or u"-"
        if sval == self._calculated_value:
            return
        self._calculated_value = sval
        self.OnPropertyChanged("CalculatedValue")

    @property
    def MeasurementName(self):
        return self._measurement_name

    @property
    def RawMetrics(self):
        return self._raw_metrics

    @property
    def FontWeight(self):
        return u"Normal"

    @property
    def Breadcrumb(self):
        return self._breadcrumb

    @property
    def ColorRgb(self):
        return self._color_rgb

    @ColorRgb.setter
    def ColorRgb(self, value):
        norm = _normalize_rgb(value)
        if norm == self._color_rgb:
            return
        self._color_rgb = norm
        self._assigned_color_brush = _make_brush(norm)
        self.OnPropertyChanged("ColorRgb")
        self.OnPropertyChanged("AssignedColorBrush")
        self.OnPropertyChanged("HasAssignedColor")

    @property
    def AssignedColorBrush(self):
        return self._assigned_color_brush

    @property
    def HasAssignedColor(self):
        return self._color_rgb is not None


class NodeBase(ViewModelBase):
    """Base hierarchical node for QuantitiesTree and summary GridRows."""

    def __init__(
        self,
        name,
        node_type,
        category_name=u"",
        breadcrumb=u"",
        font_weight=u"Normal",
        on_check_changed=None,
    ):
        ViewModelBase.__init__(self)
        self._name = _to_str(name)
        self._node_type = _to_str(node_type)
        self._category_name = _to_str(category_name)
        self._breadcrumb = _to_str(breadcrumb) or self._name
        self._font_weight = _to_str(font_weight)
        self._on_check_changed = on_check_changed

        self._children = _new_obs(NodeBase)
        self._instances = _new_obs(InstanceItem)
        self._all_elements = []

        self._is_checked = False
        self._is_selected = False
        self._is_expanded = False
        self._count = 0
        self._selected_count = 0
        self._value = 0.0
        self._unit_label = u""
        self._calculated_value = u"-"
        self._calculated_qty = None
        self._calculated_unit = u""
        self._color_rgb = None
        self._assigned_color_brush = None

    @property
    def Name(self):
        return self._name

    @property
    def Type(self):
        return self._node_type

    @property
    def Id(self):
        return u"-"

    @property
    def CategoryName(self):
        return self._category_name

    @property
    def LevelName(self):
        return u"-"

    @property
    def Children(self):
        return self._children

    @property
    def Instances(self):
        return self._instances

    @property
    def AllElements(self):
        return self._all_elements

    @property
    def IsChecked(self):
        return self._is_checked

    def _set_checked_internal(self, bval):
        if bval != self._is_checked:
            self._is_checked = bval
            self.OnPropertyChanged("IsChecked")
        for child in self._children:
            child._set_checked_internal(bval)

    @IsChecked.setter
    def IsChecked(self, value):
        bval = bool(value)
        self._set_checked_internal(bval)
        if self._on_check_changed is not None:
            self._on_check_changed()

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, value):
        bval = bool(value)
        if bval == self._is_selected:
            return
        self._is_selected = bval
        self.OnPropertyChanged("IsSelected")

    @property
    def IsExpanded(self):
        return self._is_expanded

    @IsExpanded.setter
    def IsExpanded(self, value):
        bval = bool(value)
        if bval == self._is_expanded:
            return
        self._is_expanded = bval
        self.OnPropertyChanged("IsExpanded")

    @property
    def Count(self):
        return self._count

    @Count.setter
    def Count(self, value):
        ival = int(value or 0)
        if ival == self._count:
            return
        self._count = ival
        self.OnPropertyChanged("Count")
        self.OnPropertyChanged("CountText")
        self.OnPropertyChanged("CountBadge")

    @property
    def CountText(self):
        if self._selected_count > 0:
            return u"{} ({} sel)".format(self._count, self._selected_count)
        return u"{} ea".format(self._count)

    @property
    def CountBadge(self):
        return u"Qty: {}".format(self._count)

    @property
    def Value(self):
        return self._value

    @Value.setter
    def Value(self, value):
        fval = float(value) if value is not None else 0.0
        if fval == self._value:
            return
        self._value = fval
        self.OnPropertyChanged("Value")
        self.OnPropertyChanged("DisplayValue")

    @property
    def UnitLabel(self):
        return self._unit_label

    @UnitLabel.setter
    def UnitLabel(self, value):
        sval = _to_str(value)
        if sval == self._unit_label:
            return
        self._unit_label = sval
        self.OnPropertyChanged("UnitLabel")
        self.OnPropertyChanged("DisplayValue")

    @property
    def DisplayValue(self):
        val_txt = format_value(self._value)
        if self._unit_label:
            return u"{} {}".format(val_txt, self._unit_label)
        return val_txt

    @property
    def CalculatedValue(self):
        return self._calculated_value

    @CalculatedValue.setter
    def CalculatedValue(self, value):
        sval = _to_str(value) or u"-"
        if sval == self._calculated_value:
            return
        self._calculated_value = sval
        self.OnPropertyChanged("CalculatedValue")

    @property
    def FontWeight(self):
        return self._font_weight

    @property
    def Breadcrumb(self):
        return self._breadcrumb

    @property
    def ColorRgb(self):
        return self._color_rgb

    @ColorRgb.setter
    def ColorRgb(self, value):
        norm = _normalize_rgb(value)
        if norm == self._color_rgb:
            return
        self._color_rgb = norm
        self._assigned_color_brush = _make_brush(norm)
        self.OnPropertyChanged("ColorRgb")
        self.OnPropertyChanged("AssignedColorBrush")
        self.OnPropertyChanged("HasAssignedColor")

    @property
    def AssignedColorBrush(self):
        return self._assigned_color_brush

    @property
    def HasAssignedColor(self):
        return self._color_rgb is not None

    @property
    def GridRows(self):
        return self._children


class MeasurementNode(NodeBase):
    """Top-level measurement grouping node (e.g., Area, Length, Volume)."""

    def __init__(self, name, on_check_changed=None):
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"Measurement",
            category_name=u"",
            breadcrumb=name,
            font_weight=u"Bold",
            on_check_changed=on_check_changed,
        )
        self._is_expanded = True


class CategoryNode(NodeBase):
    """Revit category grouping node."""

    def __init__(self, name, breadcrumb=u"", is_expanded=False, on_check_changed=None):
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"Category",
            category_name=name,
            breadcrumb=breadcrumb or name,
            font_weight=u"Bold",
            on_check_changed=on_check_changed,
        )
        self._is_expanded = bool(is_expanded)


class FamilyTypeNode(NodeBase):
    """Family / Type grouping node containing leaf InstanceItem rows."""

    def __init__(
        self,
        name,
        category_name,
        measurement_name=u"",
        breadcrumb=u"",
        on_check_changed=None,
    ):
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"Type",
            category_name=category_name,
            breadcrumb=breadcrumb or name,
            font_weight=u"SemiBold",
            on_check_changed=on_check_changed,
        )
        self._measurement_name = _to_str(measurement_name)

    @property
    def MeasurementName(self):
        return self._measurement_name

    @property
    def GridRows(self):
        return self._instances


# ---------------------------------------------------------------------------
# Main Workbench ViewModel
# ---------------------------------------------------------------------------

def _empty_harvest():
    return {
        "doc_title": u"",
        "doc_key": "",
        "view_name": u"",
        "view_id_int": -1,
        "source_mode": "selection",
        "selected_ids_int": [],
        "elements": [],
    }


def _pick_primary_measurement(el_record):
    """Pick the primary (measurement_name, value, unit_label) for By Category mode."""
    meas = el_record.get("measurements") or {}
    for key in _PRIMARY_MEASUREMENT_ORDER:
        if key in meas:
            entry = meas[key]
            return key, float(entry.get("value", 0.0)), _to_str(entry.get("unit", u""))
    if meas:
        first_key = sorted(meas.keys())[0]
        entry = meas[first_key]
        return first_key, float(entry.get("value", 0.0)), _to_str(entry.get("unit", u""))
    return u"Count", 1.0, u"ea"


def _build_type_display_name(el_record):
    name = _to_str(el_record.get("name") or u"Unnamed Type")
    family_name = _to_str(el_record.get("family_name") or u"")
    cat_name = _to_str(el_record.get("category_name") or u"")
    if family_name and family_name != cat_name and family_name != name:
        return u"{} : {}".format(family_name, name)
    return name


class QuantifyMeasureViewModel(ViewModelBase):
    """Main ViewModel for the Quantify & Measure modeless WPF workbench."""

    def __init__(self, calculator=None):
        ViewModelBase.__init__(self)
        self._raw_harvest = _empty_harvest()
        self.persistent_rgb_map = {}
        self.disabled_filter_ids = []
        self.dimmed_ids = []
        self.category_presets = {}
        self.calculator = calculator if calculator is not None else MaterialCalculator()

        self._theme_mode = u"Auto"
        self._scope_mode = u"selection"
        self._is_selection_locked = False
        self._search_text = u""
        self._dim_background_enabled = True
        self._dim_transparency = 60
        self._auto_zoom_enabled = True
        self._is_isolated = False
        self._banner_visible = False
        self._banner_message = u""

        self._group_by_options = [u"By Measurement", u"By Category"]
        self._selected_group_by = u"By Measurement"

        self._tree_nodes = _new_obs(NodeBase)
        self._grid_rows = _new_obs(object)
        self._all_type_nodes = []
        self._selected_tree_node = None
        self._selected_grid_items = []
        self._filtered_elements = []

        self._summary_elements_count = u"0"
        self._summary_categories_subtitle = u"0 categories"
        self._summary_length_text = u"0"
        self._summary_length_sub = u"-"
        self._summary_area_text = u"0"
        self._summary_area_sub = u"-"
        self._summary_volume_text = u"0"
        self._summary_volume_sub = u"-"
        self._summary_estimate_text = u"-"
        self._summary_estimate_sub = u"No preset"

        self._header_title = u"No Elements Loaded"
        self._header_type_label = u"SCOPE"
        self._header_breadcrumb = u"Selection"
        self._header_count_text = u"0 items"
        self._header_total_text = u""

        self._has_selected_grid_subtotal = False
        self._selected_grid_subtotal_text = u""
        self._selected_grid_total_value = 0.0

        self._show_preset_selector = False
        self._available_presets = [u"(None)"]
        self._selected_preset = u"(None)"

        self._color_options = _new_obs(ColorOption)
        for cname, r, g, b in _NAMED_PALETTE:
            self._color_options.Add(ColorOption(cname, r, g, b))
        self._selected_color_option = self._color_options[0] if len(self._color_options) > 0 else None

        self._status_message = u"Ready."
        self._selection_status_text = u"0 elements"

    # ------------------------------------------------------------------
    # Window / Context / Theme / Scope Properties
    # ------------------------------------------------------------------

    @property
    def WindowTitle(self):
        return u"Quantify & Measure"

    @property
    def DocumentContextText(self):
        doc_title = _to_str(self._raw_harvest.get("doc_title") or u"")
        view_name = _to_str(self._raw_harvest.get("view_name") or u"")
        if doc_title and view_name:
            return u"{} \u2014 {}".format(doc_title, view_name)
        if doc_title:
            return doc_title
        if view_name:
            return view_name
        return u"No Active Model"

    @property
    def ThemeMode(self):
        return self._theme_mode

    @ThemeMode.setter
    def ThemeMode(self, value):
        mode = _to_str(value)
        if mode not in (u"Auto", u"Light", u"Dark"):
            mode = u"Auto"
        if mode == self._theme_mode:
            return
        self._theme_mode = mode
        self.OnPropertyChanged("ThemeMode")
        self.OnPropertyChanged("ThemeButtonText")

    @property
    def ThemeButtonText(self):
        return u"Theme: {}".format(self._theme_mode)

    @property
    def ScopeIsSelection(self):
        return self._scope_mode == u"selection"

    @ScopeIsSelection.setter
    def ScopeIsSelection(self, value):
        bval = bool(value)
        if bval and self._scope_mode != u"selection":
            self._scope_mode = u"selection"
            self._notify_scope_changed()
        elif not bval and self._scope_mode == u"selection":
            self._scope_mode = u"view"
            self._is_selection_locked = False
            self._notify_scope_changed()

    @property
    def ScopeIsView(self):
        return self._scope_mode == u"view"

    @ScopeIsView.setter
    def ScopeIsView(self, value):
        bval = bool(value)
        if bval and self._scope_mode != u"view":
            self._scope_mode = u"view"
            self._is_selection_locked = False
            self._notify_scope_changed()
        elif not bval and self._scope_mode == u"view":
            self._scope_mode = u"selection"
            self._notify_scope_changed()

    def _notify_scope_changed(self):
        self.OnPropertyChanged("ScopeIsSelection")
        self.OnPropertyChanged("ScopeIsView")
        self.OnPropertyChanged("IsSelectionLocked")
        self.OnPropertyChanged("LockButtonText")
        self.OnPropertyChanged("CanLockSelection")
        self.OnPropertyChanged("ModeBadgeText")
        self.OnPropertyChanged("ModeBadgeStatus")
        self._update_header_and_preset()

    @property
    def IsSelectionLocked(self):
        return self._is_selection_locked

    @IsSelectionLocked.setter
    def IsSelectionLocked(self, value):
        bval = bool(value) if self.ScopeIsSelection else False
        if bval == self._is_selection_locked:
            return
        self._is_selection_locked = bval
        self.OnPropertyChanged("IsSelectionLocked")
        self.OnPropertyChanged("LockButtonText")
        self.OnPropertyChanged("ModeBadgeText")
        self.OnPropertyChanged("ModeBadgeStatus")

    @property
    def LockButtonText(self):
        return u"Locked" if self._is_selection_locked else u"Lock Selection"

    @property
    def CanLockSelection(self):
        return self.ScopeIsSelection

    @property
    def SearchText(self):
        return self._search_text

    @SearchText.setter
    def SearchText(self, value):
        sval = _to_str(value)
        if sval == self._search_text:
            return
        self._search_text = sval
        self.OnPropertyChanged("SearchText")
        self.OnPropertyChanged("HasSearchText")
        self.rebuild_view()

    @property
    def HasSearchText(self):
        return bool(self._search_text and self._search_text.strip())

    @property
    def DimBackgroundEnabled(self):
        return self._dim_background_enabled

    @DimBackgroundEnabled.setter
    def DimBackgroundEnabled(self, value):
        bval = bool(value)
        if bval == self._dim_background_enabled:
            return
        self._dim_background_enabled = bval
        self.OnPropertyChanged("DimBackgroundEnabled")

    @property
    def DimTransparency(self):
        return int(self._dim_transparency)

    @DimTransparency.setter
    def DimTransparency(self, value):
        norm = _normalize_dim_transparency(value, default=60)
        if norm != self._dim_transparency:
            self._dim_transparency = norm
            self.OnPropertyChanged("DimTransparency")
            self.OnPropertyChanged("DimTransparencyText")

    @property
    def DimTransparencyText(self):
        return u"{}%".format(int(self._dim_transparency))

    @property
    def AutoZoomEnabled(self):
        return self._auto_zoom_enabled

    @AutoZoomEnabled.setter
    def AutoZoomEnabled(self, value):
        bval = bool(value)
        if bval == self._auto_zoom_enabled:
            return
        self._auto_zoom_enabled = bval
        self.OnPropertyChanged("AutoZoomEnabled")

    @property
    def IsIsolated(self):
        return self._is_isolated

    @IsIsolated.setter
    def IsIsolated(self, value):
        bval = bool(value)
        if bval == self._is_isolated:
            return
        self._is_isolated = bval
        self.OnPropertyChanged("IsIsolated")
        self.OnPropertyChanged("IsolateButtonText")
        self.OnPropertyChanged("CanIsolate")

    @property
    def IsolateButtonText(self):
        return u"Unisolate" if self._is_isolated else u"Isolate"

    @property
    def CanIsolate(self):
        return bool(self.HasData or self._is_isolated)

    @property
    def BannerVisible(self):
        return self._banner_visible

    @BannerVisible.setter
    def BannerVisible(self, value):
        bval = bool(value)
        if bval == self._banner_visible:
            return
        self._banner_visible = bval
        self.OnPropertyChanged("BannerVisible")

    @property
    def BannerMessage(self):
        return self._banner_message

    @BannerMessage.setter
    def BannerMessage(self, value):
        sval = _to_str(value)
        if sval == self._banner_message:
            return
        self._banner_message = sval
        self.OnPropertyChanged("BannerMessage")

    # ------------------------------------------------------------------
    # Grouping & Tree Properties
    # ------------------------------------------------------------------

    @property
    def GroupByOptions(self):
        return self._group_by_options

    @property
    def SelectedGroupBy(self):
        return self._selected_group_by

    @SelectedGroupBy.setter
    def SelectedGroupBy(self, value):
        sval = _to_str(value)
        if sval not in self._group_by_options:
            sval = u"By Measurement"
        if sval == self._selected_group_by:
            return
        self._selected_group_by = sval
        self.OnPropertyChanged("SelectedGroupBy")
        self.rebuild_view()

    @property
    def TreeSummaryText(self):
        node_count = len(self._tree_nodes)
        el_count = len(self._filtered_elements)
        if el_count == 0:
            return u"No elements"
        return u"{} groups \u2022 {} elements".format(node_count, el_count)

    @property
    def TreeNodes(self):
        return self._tree_nodes

    @property
    def SelectedTreeNode(self):
        return self._selected_tree_node

    @SelectedTreeNode.setter
    def SelectedTreeNode(self, value):
        self.set_selected_tree_node(value)

    @property
    def CheckAllButtonText(self):
        if len(self._tree_nodes) > 0 and all(n.IsChecked for n in self._tree_nodes):
            return u"Uncheck All"
        return u"Check All"

    # ------------------------------------------------------------------
    # KPI Card Properties
    # ------------------------------------------------------------------

    @property
    def SummaryElementsCount(self):
        return self._summary_elements_count

    @property
    def SummaryCategoriesSubtitle(self):
        return self._summary_categories_subtitle

    @property
    def SummaryLengthText(self):
        return self._summary_length_text

    @property
    def SummaryLengthSub(self):
        return self._summary_length_sub

    @property
    def SummaryAreaText(self):
        return self._summary_area_text

    @property
    def SummaryAreaSub(self):
        return self._summary_area_sub

    @property
    def SummaryVolumeText(self):
        return self._summary_volume_text

    @property
    def SummaryVolumeSub(self):
        return self._summary_volume_sub

    @property
    def SummaryEstimateText(self):
        return self._summary_estimate_text

    @property
    def SummaryEstimateSub(self):
        return self._summary_estimate_sub

    # ------------------------------------------------------------------
    # Header, Preset Selector & DataGrid Properties
    # ------------------------------------------------------------------

    @property
    def HeaderTitle(self):
        return self._header_title

    @property
    def HeaderTypeLabel(self):
        return self._header_type_label

    @property
    def HeaderBreadcrumb(self):
        return self._header_breadcrumb

    @property
    def HeaderCountText(self):
        return self._header_count_text

    @property
    def HeaderTotalText(self):
        return self._header_total_text

    @property
    def HasSelectedGridSubtotal(self):
        return self._has_selected_grid_subtotal

    @property
    def SelectedGridSubtotalText(self):
        return self._selected_grid_subtotal_text

    @property
    def SelectedGridTotalValue(self):
        return self._selected_grid_total_value

    @property
    def ShowPresetSelector(self):
        return self._show_preset_selector

    @property
    def AvailablePresets(self):
        return self._available_presets

    @property
    def SelectedPreset(self):
        return self._selected_preset

    @SelectedPreset.setter
    def SelectedPreset(self, value):
        sval = _to_str(value) or u"(None)"
        if sval == self._selected_preset:
            return
        self._selected_preset = sval
        self.OnPropertyChanged("SelectedPreset")
        if self._selected_tree_node is not None and self._selected_tree_node.CategoryName:
            cat_name = self._selected_tree_node.CategoryName
            self.category_presets[cat_name] = sval
            self._recalculate_estimates_only()
            self._update_kpis()
            self._update_header_and_preset()

    @property
    def GridRows(self):
        return self._grid_rows

    @property
    def SelectedGridItems(self):
        return self._selected_grid_items

    @property
    def ShowEmptyState(self):
        return len(self._grid_rows) == 0

    @property
    def EmptyStateTitle(self):
        if self.HasSearchText and self.HasData:
            return u"No Matching Elements"
        if self.ScopeIsSelection:
            return u"Select Elements in Revit"
        return u"No Quantifiable Elements in View"

    @property
    def EmptyStateSubtitle(self):
        if self.HasSearchText and self.HasData:
            return u"Clear or refine the search filter to view quantified elements."
        if self.ScopeIsSelection:
            return u"Select elements in the active Revit model or switch Scope to Active View."
        return u"Click Refresh to scan visible elements in the active view."

    # ------------------------------------------------------------------
    # Color & Action Enable Flags & Footer Status
    # ------------------------------------------------------------------

    @property
    def ColorOptions(self):
        return self._color_options

    @property
    def SelectedColorOption(self):
        return self._selected_color_option

    @SelectedColorOption.setter
    def SelectedColorOption(self, value):
        if value == self._selected_color_option:
            return
        self._selected_color_option = value
        self.OnPropertyChanged("SelectedColorOption")

    @property
    def HasData(self):
        return len(self._raw_harvest.get("elements", [])) > 0

    @property
    def CanExport(self):
        return len(self._all_type_nodes) > 0

    @property
    def CanColorize(self):
        return len(self.get_target_element_ids()) > 0

    @property
    def CanAutoColor(self):
        return len(self.get_target_element_ids()) > 0 or len(self._all_type_nodes) > 0

    @property
    def CanResetColors(self):
        return len(self.persistent_rgb_map) > 0

    @property
    def HasSelectedNodeOrGrid(self):
        return self._selected_tree_node is not None or len(self._selected_grid_items) > 0

    @property
    def ModeBadgeText(self):
        if self.ScopeIsView:
            return u"VIEW"
        if self._is_selection_locked:
            return u"LOCKED"
        return u"LIVE"

    @property
    def ModeBadgeStatus(self):
        return self.ModeBadgeText

    @property
    def StatusMessage(self):
        return self._status_message

    @StatusMessage.setter
    def StatusMessage(self, value):
        sval = _to_str(value)
        if sval == self._status_message:
            return
        self._status_message = sval
        self.OnPropertyChanged("StatusMessage")

    @property
    def SelectionStatusText(self):
        return self._selection_status_text

    # ------------------------------------------------------------------
    # Core Data Operations
    # ------------------------------------------------------------------

    def load_harvest(self, harvest_dict, preserve_checks=False):
        """Load read-only element harvest from revit_io and rebuild tree & KPIs."""
        checked_keys = set()
        if preserve_checks:
            checked_keys = self._capture_checked_keys()

        self._raw_harvest = harvest_dict if isinstance(harvest_dict, dict) else _empty_harvest()
        elements = self._raw_harvest.get("elements") or []

        if not preserve_checks:
            self.persistent_rgb_map = {}

        for el in elements:
            eid = int(el.get("id", -1))
            if eid < 0:
                continue
            revit_rgb = _normalize_rgb(el.get("color_rgb"))
            if preserve_checks:
                if eid not in self.persistent_rgb_map and revit_rgb is not None:
                    self.persistent_rgb_map[eid] = revit_rgb
            else:
                if revit_rgb is not None:
                    self.persistent_rgb_map[eid] = revit_rgb

        self.OnPropertyChanged("DocumentContextText")
        self.rebuild_view()

        if preserve_checks and checked_keys:
            self._restore_checked_keys(checked_keys)
            self._notify_action_flags()

        el_count = len(elements)
        self.StatusMessage = u"Loaded {} element(s).".format(el_count)

    def clear_data(self):
        """Clear harvested data, tree, grid, and KPIs cleanly."""
        self._raw_harvest = _empty_harvest()
        self.persistent_rgb_map = {}
        self._filtered_elements = []
        self._all_type_nodes = []
        self._tree_nodes = _new_obs(NodeBase)
        self._grid_rows = _new_obs(object)
        self._selected_tree_node = None
        self._selected_grid_items = []
        self._has_selected_grid_subtotal = False
        self._selected_grid_subtotal_text = u""
        self._selected_grid_total_value = 0.0

        self.OnPropertyChanged("DocumentContextText")
        self.OnPropertyChanged("TreeNodes")
        self.OnPropertyChanged("GridRows")
        self.OnPropertyChanged("SelectedTreeNode")
        self.OnPropertyChanged("TreeSummaryText")
        self.OnPropertyChanged("HasSelectedGridSubtotal")
        self.OnPropertyChanged("SelectedGridSubtotalText")
        self.OnPropertyChanged("SelectedGridTotalValue")
        self._update_kpis()
        self._update_header_and_preset()
        self._notify_action_flags()
        self.StatusMessage = u"Cleared."

    def rebuild_view(self):
        """Filter raw harvest by SearchText, rebuild tree hierarchy, KPIs, and GridRows."""
        raw_elements = self._raw_harvest.get("elements") or []
        query = (self._search_text or u"").strip().lower()

        if query:
            filtered = []
            for el in raw_elements:
                haystack = u" ".join([
                    _to_str(el.get("category_name", u"")),
                    _to_str(el.get("family_name", u"")),
                    _to_str(el.get("name", u"")),
                    _to_str(el.get("level_name", u"")),
                    _to_str(el.get("id", u"")),
                ]).lower()
                if query in haystack:
                    filtered.append(el)
            self._filtered_elements = filtered
        else:
            self._filtered_elements = list(raw_elements)

        self._selected_tree_node = None
        self._selected_grid_items = []
        self._has_selected_grid_subtotal = False
        self._selected_grid_subtotal_text = u""
        self._selected_grid_total_value = 0.0

        if self._selected_group_by == u"By Category":
            tree_nodes, type_nodes = self._build_tree_by_category(self._filtered_elements)
        else:
            tree_nodes, type_nodes = self._build_tree_by_measurement(self._filtered_elements)

        self._tree_nodes = tree_nodes
        self._all_type_nodes = type_nodes

        self.OnPropertyChanged("TreeNodes")
        self.OnPropertyChanged("SelectedTreeNode")
        self.OnPropertyChanged("TreeSummaryText")
        self.OnPropertyChanged("HasSelectedGridSubtotal")
        self.OnPropertyChanged("SelectedGridSubtotalText")
        self.OnPropertyChanged("SelectedGridTotalValue")

        self._refresh_grid_rows()
        self._update_kpis()
        self._update_header_and_preset()
        self._notify_action_flags()

    def _on_node_check_changed(self):
        self.OnPropertyChanged("CheckAllButtonText")
        self._notify_action_flags()

    def _get_or_init_preset(self, cat_name):
        if not cat_name:
            return u"(None)"
        presets = self.calculator.get_presets_for_category(cat_name)
        current = self.category_presets.get(cat_name)
        if current and current in presets:
            return current
        default_preset = self.calculator.get_default_preset(cat_name)
        if default_preset and default_preset != u"(None)":
            self.category_presets[cat_name] = default_preset
            return default_preset
        return u"(None)"

    def _build_tree_by_measurement(self, elements):
        meas_buckets = {}
        for el in elements:
            meas_dict = el.get("measurements") or {}
            if not meas_dict:
                items = [(u"Count", 1.0, u"ea")]
            else:
                items = [
                    (_to_str(m_name), float(m_data.get("value", 0.0)), _to_str(m_data.get("unit", u"")))
                    for m_name, m_data in meas_dict.items()
                ]

            cat_name = _to_str(el.get("category_name") or u"Uncategorized")
            type_name = _build_type_display_name(el)
            for meas_name, val, unit_label in items:
                cat_map = meas_buckets.setdefault(meas_name, {})
                type_map = cat_map.setdefault(cat_name, {})
                type_map.setdefault(type_name, []).append((el, val, unit_label))

        order_map = dict([(name, idx) for idx, name in enumerate(_PRIMARY_MEASUREMENT_ORDER)])
        sorted_meas = sorted(
            meas_buckets.keys(),
            key=lambda m: (order_map.get(m, 999), m.lower()),
        )

        root_obs = _new_obs(NodeBase)
        all_type_nodes = []

        for meas_name in sorted_meas:
            m_node = MeasurementNode(meas_name, on_check_changed=self._on_node_check_changed)
            cat_map = meas_buckets[meas_name]
            m_elements = []

            for cat_name in sorted(cat_map.keys(), key=lambda s: s.lower()):
                c_breadcrumb = u"{} > {}".format(meas_name, cat_name)
                c_node = CategoryNode(
                    cat_name,
                    breadcrumb=c_breadcrumb,
                    is_expanded=False,
                    on_check_changed=self._on_node_check_changed,
                )
                type_map = cat_map[cat_name]
                c_elements = []
                preset = self._get_or_init_preset(cat_name)

                for type_name in sorted(type_map.keys(), key=lambda s: s.lower()):
                    t_breadcrumb = u"{} > {}".format(c_breadcrumb, type_name)
                    t_node = FamilyTypeNode(
                        type_name,
                        category_name=cat_name,
                        measurement_name=meas_name,
                        breadcrumb=t_breadcrumb,
                        on_check_changed=self._on_node_check_changed,
                    )
                    for el, val, unit_label in type_map[type_name]:
                        eid = int(el.get("id", -1))
                        color_rgb = self.persistent_rgb_map.get(eid, el.get("color_rgb"))
                        raw_metrics = el.get("raw_metrics") or {}
                        _, _, inst_calc_str = self.calculator.calculate(cat_name, preset, raw_metrics)
                        inst = InstanceItem(
                            element_id=eid,
                            name=_to_str(el.get("name") or type_name),
                            category_name=cat_name,
                            family_name=_to_str(el.get("family_name") or cat_name),
                            level_name=_to_str(el.get("level_name") or u"-"),
                            value=val,
                            unit_label=unit_label,
                            measurement_name=meas_name,
                            raw_metrics=raw_metrics,
                            color_rgb=color_rgb,
                            calculated_value=inst_calc_str,
                            breadcrumb=t_breadcrumb,
                        )
                        t_node.Instances.Add(inst)
                        t_node._all_elements.append(inst)
                        c_elements.append(inst)
                        m_elements.append(inst)

                    self._aggregate_type_node(t_node, preset)
                    c_node.Children.Add(t_node)
                    all_type_nodes.append(t_node)

                c_node._all_elements = c_elements
                self._aggregate_parent_node(c_node)
                m_node.Children.Add(c_node)

            m_node._all_elements = m_elements
            self._aggregate_parent_node(m_node)
            root_obs.Add(m_node)

        return root_obs, all_type_nodes

    def _build_tree_by_category(self, elements):
        cat_buckets = {}
        for el in elements:
            cat_name = _to_str(el.get("category_name") or u"Uncategorized")
            type_name = _build_type_display_name(el)
            meas_name, val, unit_label = _pick_primary_measurement(el)
            type_map = cat_buckets.setdefault(cat_name, {})
            type_map.setdefault(type_name, []).append((el, meas_name, val, unit_label))

        root_obs = _new_obs(NodeBase)
        all_type_nodes = []

        for cat_name in sorted(cat_buckets.keys(), key=lambda s: s.lower()):
            c_node = CategoryNode(
                cat_name,
                breadcrumb=cat_name,
                is_expanded=True,
                on_check_changed=self._on_node_check_changed,
            )
            type_map = cat_buckets[cat_name]
            c_elements = []
            preset = self._get_or_init_preset(cat_name)

            for type_name in sorted(type_map.keys(), key=lambda s: s.lower()):
                t_breadcrumb = u"{} > {}".format(cat_name, type_name)
                t_node = FamilyTypeNode(
                    type_name,
                    category_name=cat_name,
                    measurement_name=u"",
                    breadcrumb=t_breadcrumb,
                    on_check_changed=self._on_node_check_changed,
                )
                for el, meas_name, val, unit_label in type_map[type_name]:
                    eid = int(el.get("id", -1))
                    color_rgb = self.persistent_rgb_map.get(eid, el.get("color_rgb"))
                    raw_metrics = el.get("raw_metrics") or {}
                    _, _, inst_calc_str = self.calculator.calculate(cat_name, preset, raw_metrics)
                    inst = InstanceItem(
                        element_id=eid,
                        name=_to_str(el.get("name") or type_name),
                        category_name=cat_name,
                        family_name=_to_str(el.get("family_name") or cat_name),
                        level_name=_to_str(el.get("level_name") or u"-"),
                        value=val,
                        unit_label=unit_label,
                        measurement_name=meas_name,
                        raw_metrics=raw_metrics,
                        color_rgb=color_rgb,
                        calculated_value=inst_calc_str,
                        breadcrumb=t_breadcrumb,
                    )
                    t_node.Instances.Add(inst)
                    t_node._all_elements.append(inst)
                    c_elements.append(inst)

                self._aggregate_type_node(t_node, preset)
                c_node.Children.Add(t_node)
                all_type_nodes.append(t_node)

            c_node._all_elements = c_elements
            self._aggregate_parent_node(c_node)
            root_obs.Add(c_node)

        return root_obs, all_type_nodes

    def _sum_raw_metrics(self, instances):
        totals = {
            "area_sf": 0.0,
            "length_ft": 0.0,
            "perimeter_ft": 0.0,
            "volume_cf": 0.0,
        }
        seen = set()
        for inst in instances:
            if inst.Id in seen:
                continue
            seen.add(inst.Id)
            rm = inst.RawMetrics or {}
            totals["area_sf"] += float(rm.get("area_sf", 0.0) or 0.0)
            totals["length_ft"] += float(rm.get("length_ft", 0.0) or 0.0)
            totals["perimeter_ft"] += float(rm.get("perimeter_ft", 0.0) or 0.0)
            totals["volume_cf"] += float(rm.get("volume_cf", 0.0) or 0.0)
        return totals

    def _aggregate_type_node(self, t_node, preset):
        instances = list(t_node.Instances)
        t_node.Count = len(instances)
        t_node.Value = sum((inst.Value for inst in instances), 0.0)

        units = [inst.UnitLabel for inst in instances if inst.UnitLabel]
        unique_units = set(units)
        if len(unique_units) == 1:
            t_node.UnitLabel = units[0]
        elif len(unique_units) > 1:
            t_node.UnitLabel = units[0]
        else:
            t_node.UnitLabel = u""

        t_node.ColorRgb = aggregate_rgb_colors([inst.ColorRgb for inst in instances])

        summed = self._sum_raw_metrics(instances)
        qty, unit_str, calc_str = self.calculator.calculate(t_node.CategoryName, preset, summed)
        t_node._calculated_qty = qty
        t_node._calculated_unit = _to_str(unit_str)
        t_node.CalculatedValue = calc_str

        for inst in instances:
            _, _, inst_calc_str = self.calculator.calculate(t_node.CategoryName, preset, inst.RawMetrics)
            inst.CalculatedValue = inst_calc_str

    def _aggregate_parent_node(self, node):
        children = list(node.Children)
        node.Count = sum(c.Count for c in children)
        node.Value = sum((c.Value for c in children), 0.0)

        units = [c.UnitLabel for c in children if c.UnitLabel]
        unique_units = set(units)
        if len(unique_units) == 1:
            node.UnitLabel = units[0]
        elif len(unique_units) > 1:
            node.UnitLabel = u""
        else:
            node.UnitLabel = u""

        node.ColorRgb = aggregate_rgb_colors([c.ColorRgb for c in children])

        calc_qtys = [c._calculated_qty for c in children if c._calculated_qty is not None]
        calc_units = set([c._calculated_unit for c in children if c._calculated_qty is not None and c._calculated_unit])
        if calc_qtys and len(calc_units) == 1:
            total_qty = sum(calc_qtys, 0.0)
            unit_str = next(iter(calc_units))
            node._calculated_qty = total_qty
            node._calculated_unit = unit_str
            node.CalculatedValue = u"{} {}".format(format_value(total_qty), unit_str)
        elif calc_qtys and not calc_units:
            total_qty = sum(calc_qtys, 0.0)
            node._calculated_qty = total_qty
            node._calculated_unit = u""
            node.CalculatedValue = format_value(total_qty)
        elif calc_qtys:
            node._calculated_qty = None
            node._calculated_unit = u""
            node.CalculatedValue = u"Mixed"
        else:
            node._calculated_qty = None
            node._calculated_unit = u""
            node.CalculatedValue = u"-"

    def _recalculate_estimates_only(self):
        for node in self._tree_nodes:
            self._recalculate_node_recursive(node)

    def _recalculate_node_recursive(self, node):
        if isinstance(node, FamilyTypeNode):
            preset = self._get_or_init_preset(node.CategoryName)
            self._aggregate_type_node(node, preset)
        else:
            for child in node.Children:
                self._recalculate_node_recursive(child)
            self._aggregate_parent_node(node)

    def _refresh_grid_rows(self):
        new_rows = _new_obs(object)
        if self._selected_tree_node is not None:
            for item in self._selected_tree_node.GridRows:
                new_rows.Add(item)
        else:
            for node in self._tree_nodes:
                new_rows.Add(node)
        self._grid_rows = new_rows
        self.OnPropertyChanged("GridRows")
        self.OnPropertyChanged("ShowEmptyState")
        self.OnPropertyChanged("EmptyStateTitle")
        self.OnPropertyChanged("EmptyStateSubtitle")

    def _get_scoped_raw_elements(self):
        """Return unique raw element dicts matching current SelectedTreeNode or filtered scope."""
        if self._selected_tree_node is None:
            return self._filtered_elements

        target_ids = set([inst.Id for inst in self._selected_tree_node.AllElements])
        return [el for el in self._filtered_elements if int(el.get("id", -1)) in target_ids]

    def _sum_measurement_kpi(self, raw_elements, param_names, raw_metric_key, fallback_unit):
        total = 0.0
        units = set()
        found_param = False

        for el in raw_elements:
            meas = el.get("measurements") or {}
            matched_val = None
            matched_unit = u""
            for pname in param_names:
                if pname in meas:
                    matched_val = float(meas[pname].get("value", 0.0) or 0.0)
                    matched_unit = _to_str(meas[pname].get("unit", u""))
                    found_param = True
                    break
            if matched_val is not None:
                total += matched_val
                if matched_unit:
                    units.add(matched_unit)

        if not found_param:
            for el in raw_elements:
                rm = el.get("raw_metrics") or {}
                val = float(rm.get(raw_metric_key, 0.0) or 0.0)
                if val > 0.0:
                    total += val
                    units.add(fallback_unit)

        if total <= 0.0:
            return u"0", u"-"
        unit_text = next(iter(units)) if len(units) == 1 else (u"mixed" if len(units) > 1 else fallback_unit)
        return format_value(total), unit_text

    def _update_kpis(self):
        scoped = self._get_scoped_raw_elements()
        el_count = len(scoped)
        cats = set([_to_str(el.get("category_name") or u"Uncategorized") for el in scoped])

        self._summary_elements_count = u"{:,}".format(el_count)
        if len(cats) == 1:
            self._summary_categories_subtitle = u"1 category"
        else:
            self._summary_categories_subtitle = u"{} categories".format(len(cats))

        len_txt, len_sub = self._sum_measurement_kpi(
            scoped, (u"Length", u"Cut Length"), "length_ft", u"ft"
        )
        area_txt, area_sub = self._sum_measurement_kpi(
            scoped, (u"Area",), "area_sf", u"SF"
        )
        vol_txt, vol_sub = self._sum_measurement_kpi(
            scoped, (u"Volume",), "volume_cf", u"CF"
        )

        self._summary_length_text = len_txt
        self._summary_length_sub = len_sub
        self._summary_area_text = area_txt
        self._summary_area_sub = area_sub
        self._summary_volume_text = vol_txt
        self._summary_volume_sub = vol_sub

        # Estimate KPI across scoped elements grouped by category
        by_cat = {}
        for el in scoped:
            cname = _to_str(el.get("category_name") or u"Uncategorized")
            bucket = by_cat.setdefault(
                cname,
                {"area_sf": 0.0, "length_ft": 0.0, "perimeter_ft": 0.0, "volume_cf": 0.0},
            )
            rm = el.get("raw_metrics") or {}
            bucket["area_sf"] += float(rm.get("area_sf", 0.0) or 0.0)
            bucket["length_ft"] += float(rm.get("length_ft", 0.0) or 0.0)
            bucket["perimeter_ft"] += float(rm.get("perimeter_ft", 0.0) or 0.0)
            bucket["volume_cf"] += float(rm.get("volume_cf", 0.0) or 0.0)

        est_results = []
        for cname, metrics in by_cat.items():
            preset = self._get_or_init_preset(cname)
            qty, unit_str, _ = self.calculator.calculate(cname, preset, metrics)
            if qty is not None:
                est_results.append((qty, _to_str(unit_str), preset))

        if not est_results:
            self._summary_estimate_text = u"-"
            self._summary_estimate_sub = u"No preset"
        else:
            est_units = set([u for _, u, _ in est_results if u])
            if len(est_units) <= 1:
                total_est = sum((q for q, _, _ in est_results), 0.0)
                self._summary_estimate_text = format_value(total_est)
                if len(est_results) == 1:
                    self._summary_estimate_sub = est_results[0][2]
                else:
                    self._summary_estimate_sub = next(iter(est_units)) if est_units else u"units"
            else:
                self._summary_estimate_text = u"{} items".format(len(est_results))
                self._summary_estimate_sub = u"Mixed units"

        for prop in (
            "SummaryElementsCount",
            "SummaryCategoriesSubtitle",
            "SummaryLengthText",
            "SummaryLengthSub",
            "SummaryAreaText",
            "SummaryAreaSub",
            "SummaryVolumeText",
            "SummaryVolumeSub",
            "SummaryEstimateText",
            "SummaryEstimateSub",
        ):
            self.OnPropertyChanged(prop)

    def _update_header_and_preset(self):
        node = self._selected_tree_node
        if node is None:
            el_count = len(self._filtered_elements)
            self._header_title = u"All Quantified Elements" if el_count > 0 else u"No Elements Loaded"
            self._header_type_label = u"SCOPE"
            self._header_breadcrumb = u"Active View" if self.ScopeIsView else u"Selection"
            self._header_count_text = u"{} items".format(el_count)
            self._header_total_text = u""
            self._show_preset_selector = False
            self._available_presets = [u"(None)"]
            self._selected_preset = u"(None)"
        else:
            self._header_title = node.Name
            self._header_type_label = node.Type.upper()
            self._header_breadcrumb = node.Breadcrumb
            self._header_count_text = node.CountText
            self._header_total_text = node.DisplayValue

            cat_name = node.CategoryName
            presets = self.calculator.get_presets_for_category(cat_name) if cat_name else [u"(None)"]
            if cat_name and len(presets) > 1:
                self._show_preset_selector = True
                self._available_presets = presets
                self._selected_preset = self._get_or_init_preset(cat_name)
            else:
                self._show_preset_selector = False
                self._available_presets = [u"(None)"]
                self._selected_preset = u"(None)"

        for prop in (
            "HeaderTitle",
            "HeaderTypeLabel",
            "HeaderBreadcrumb",
            "HeaderCountText",
            "HeaderTotalText",
            "ShowPresetSelector",
            "AvailablePresets",
            "SelectedPreset",
        ):
            self.OnPropertyChanged(prop)

    def _notify_action_flags(self):
        for prop in (
            "HasData",
            "CanExport",
            "CanColorize",
            "CanAutoColor",
            "CanResetColors",
            "CanIsolate",
            "HasSelectedNodeOrGrid",
            "CheckAllButtonText",
        ):
            self.OnPropertyChanged(prop)

    # ------------------------------------------------------------------
    # Selection, Tree Navigation & Color Updates
    # ------------------------------------------------------------------

    def set_selected_tree_node(self, node):
        """Set active TreeView node and update header, preset selector, KPIs, and GridRows."""
        if node is self._selected_tree_node:
            return
        self._selected_tree_node = node
        self._selected_grid_items = []
        self._has_selected_grid_subtotal = False
        self._selected_grid_subtotal_text = u""
        self._selected_grid_total_value = 0.0

        self.OnPropertyChanged("SelectedTreeNode")
        self.OnPropertyChanged("HasSelectedGridSubtotal")
        self.OnPropertyChanged("SelectedGridSubtotalText")
        self.OnPropertyChanged("SelectedGridTotalValue")

        self._refresh_grid_rows()
        self._update_kpis()
        self._update_header_and_preset()
        self._notify_action_flags()

    def set_selected_grid_items(self, items):
        """Update selected DataGrid rows and compute live selection subtotal."""
        sel = list(items or [])
        self._selected_grid_items = sel
        self.OnPropertyChanged("SelectedGridItems")

        if not sel:
            self._has_selected_grid_subtotal = False
            self._selected_grid_subtotal_text = u""
            self._selected_grid_total_value = 0.0
            self._selection_status_text = u"{} element(s) loaded".format(len(self._filtered_elements))
        else:
            total = 0.0
            units = set()
            for item in sel:
                val = getattr(item, "Value", None)
                if val is not None:
                    total += float(val)
                u = _to_str(getattr(item, "UnitLabel", u""))
                if u:
                    units.add(u)
            unit_suffix = next(iter(units)) if len(units) == 1 else u""
            self._has_selected_grid_subtotal = True
            self._selected_grid_total_value = total
            if unit_suffix:
                self._selected_grid_subtotal_text = u"{} selected | Total: {} {}".format(
                    len(sel), format_value(total), unit_suffix
                )
            else:
                self._selected_grid_subtotal_text = u"{} selected | Total: {}".format(
                    len(sel), format_value(total)
                )
            self._selection_status_text = self._selected_grid_subtotal_text

        self.OnPropertyChanged("HasSelectedGridSubtotal")
        self.OnPropertyChanged("SelectedGridSubtotalText")
        self.OnPropertyChanged("SelectedGridTotalValue")
        self.OnPropertyChanged("SelectionStatusText")
        self._notify_action_flags()

    def toggle_check_all(self):
        """Toggle check state across all top-level tree nodes."""
        if len(self._tree_nodes) == 0:
            return
        all_checked = all(n.IsChecked for n in self._tree_nodes)
        target_state = not all_checked
        for node in self._tree_nodes:
            node._set_checked_internal(target_state)
        self._on_node_check_changed()

    def set_all_expanded(self, expanded):
        """Expand or collapse all tree nodes recursively."""
        bval = bool(expanded)
        for node in self._tree_nodes:
            self._set_expanded_recursive(node, bval)

    def _set_expanded_recursive(self, node, expanded):
        node.IsExpanded = expanded
        for child in node.Children:
            self._set_expanded_recursive(child, expanded)

    def get_checked_type_nodes(self):
        """Return checked FamilyTypeNodes in tree order (deduplicated)."""
        checked = []
        seen_ids = set()

        def _walk(node):
            if isinstance(node, FamilyTypeNode):
                if node.IsChecked and id(node) not in seen_ids:
                    seen_ids.add(id(node))
                    checked.append(node)
                return
            for child in node.Children:
                _walk(child)

        for top in self._tree_nodes:
            _walk(top)
        return checked

    def _collect_ids_from_items(self, items):
        ids = []
        seen = set()
        for item in (items or []):
            if isinstance(item, InstanceItem):
                if item.Id >= 0 and item.Id not in seen:
                    seen.add(item.Id)
                    ids.append(item.Id)
            elif isinstance(item, NodeBase):
                for inst in item.AllElements:
                    if inst.Id >= 0 and inst.Id not in seen:
                        seen.add(inst.Id)
                        ids.append(inst.Id)
        return ids

    def get_target_element_ids(self, grid_selected_items=None, tree_selected_node=None):
        """Resolve target element IDs with priority: Grid Selection > Tree Selection > Checked Type Nodes."""
        grid_items = self._selected_grid_items if grid_selected_items is None else grid_selected_items
        if grid_items:
            ids = self._collect_ids_from_items(grid_items)
            if ids:
                return ids

        tree_node = self._selected_tree_node if tree_selected_node is None else tree_selected_node
        if tree_node is not None:
            ids = self._collect_ids_from_items([tree_node])
            if ids:
                return ids

        checked_nodes = self.get_checked_type_nodes()
        if checked_nodes:
            return self._collect_ids_from_items(checked_nodes)

        return []

    def apply_color_map_updates(self, rgb_by_id):
        """Update persistent_rgb_map, propagate ColorRgb to InstanceItems, and re-aggregate."""
        if not rgb_by_id:
            return
        for raw_id, rgb in rgb_by_id.items():
            eid = int(raw_id)
            norm = _normalize_rgb(rgb)
            if norm is not None:
                self.persistent_rgb_map[eid] = norm

        self._sync_colors_from_map()
        self._notify_action_flags()

    def clear_color_map_updates(self, cleared_ids):
        """Remove cleared_ids from persistent_rgb_map and re-aggregate node colors."""
        if not cleared_ids:
            return
        cleared_set = set([int(i) for i in cleared_ids])
        for eid in cleared_set:
            self.persistent_rgb_map.pop(eid, None)

        self._sync_colors_from_map(cleared_set=cleared_set)
        self._notify_action_flags()

    def _sync_colors_from_map(self, cleared_set=None):
        for t_node in self._all_type_nodes:
            for inst in t_node.Instances:
                if cleared_set is not None and inst.Id in cleared_set:
                    inst.ColorRgb = None
                elif inst.Id in self.persistent_rgb_map:
                    inst.ColorRgb = self.persistent_rgb_map[inst.Id]
            t_node.ColorRgb = aggregate_rgb_colors([inst.ColorRgb for inst in t_node.Instances])

        for top in self._tree_nodes:
            self._reaggregate_node_color_recursive(top)

    def _reaggregate_node_color_recursive(self, node):
        if isinstance(node, FamilyTypeNode):
            node.ColorRgb = aggregate_rgb_colors([inst.ColorRgb for inst in node.Instances])
            return node.ColorRgb
        child_colors = [self._reaggregate_node_color_recursive(c) for c in node.Children]
        node.ColorRgb = aggregate_rgb_colors(child_colors)
        return node.ColorRgb

    def recalculate_all(self):
        """Reload MaterialCalculator settings and recalculate all estimates and KPIs."""
        self.calculator.reload()
        self._recalculate_estimates_only()
        self._update_kpis()
        self._update_header_and_preset()
        self.StatusMessage = u"Recalculated material estimates."

    # ------------------------------------------------------------------
    # Export, Summary & Preferences
    # ------------------------------------------------------------------

    def build_csv_rows(self):
        """Build CSV header + rows for checked FamilyTypeNodes (or all leaf nodes if none checked)."""
        header = [
            u"Measurement",
            u"Category",
            u"Type",
            u"Count",
            u"Value",
            u"Unit",
            u"Calculated Qty",
        ]
        rows = [header]
        target_nodes = self.get_checked_type_nodes()
        if not target_nodes:
            target_nodes = list(self._all_type_nodes)

        for t_node in target_nodes:
            meas_label = t_node.MeasurementName
            if not meas_label:
                meas_label = t_node.Instances[0].MeasurementName if len(t_node.Instances) > 0 else u"-"
            rows.append([
                meas_label,
                t_node.CategoryName,
                t_node.Name,
                t_node.Count,
                format_value(t_node.Value),
                t_node.UnitLabel,
                t_node.CalculatedValue,
            ])
        return rows

    def build_clipboard_summary(self):
        """Format a multi-line summary of scope, KPIs, and category/type breakdown."""
        lines = [
            u"Quantify & Measure Summary",
            u"Document: {}".format(self.DocumentContextText),
            u"Scope: {} | Grouping: {}".format(self.ModeBadgeText, self.SelectedGroupBy),
            u"Elements: {} ({})".format(self.SummaryElementsCount, self.SummaryCategoriesSubtitle),
            u"Length: {} {} | Area: {} {} | Volume: {} {}".format(
                self.SummaryLengthText,
                self.SummaryLengthSub,
                self.SummaryAreaText,
                self.SummaryAreaSub,
                self.SummaryVolumeText,
                self.SummaryVolumeSub,
            ),
            u"Material Estimate: {} ({})".format(self.SummaryEstimateText, self.SummaryEstimateSub),
            u"",
            u"Breakdown:",
        ]

        target_nodes = self.get_checked_type_nodes()
        if not target_nodes:
            target_nodes = list(self._all_type_nodes)

        for t_node in target_nodes:
            lines.append(
                u"  - {} > {}: {} | {} | Calc: {}".format(
                    t_node.CategoryName,
                    t_node.Name,
                    t_node.CountText,
                    t_node.DisplayValue,
                    t_node.CalculatedValue,
                )
            )
        return u"\n".join(lines)

    def cycle_theme_mode(self):
        """Cycle ThemeMode: Auto -> Light -> Dark -> Auto and return the new mode."""
        order = (u"Auto", u"Light", u"Dark")
        try:
            idx = order.index(self._theme_mode)
        except ValueError:
            idx = 0
        new_mode = order[(idx + 1) % len(order)]
        self.ThemeMode = new_mode
        return new_mode

    def export_preferences(self):
        """Export user workbench preferences as a JSON-serializable dict."""
        return {
            "theme_mode": self._theme_mode,
            "group_by": self._selected_group_by,
            "auto_zoom": bool(self._auto_zoom_enabled),
            "dim_others": bool(self._dim_background_enabled),
            "dim_transparency": int(self._dim_transparency),
            "category_presets": dict(self.category_presets),
        }

    def apply_preferences(self, prefs):
        """Apply persisted user workbench preferences safely."""
        if not isinstance(prefs, dict):
            return
        if "theme_mode" in prefs:
            self.ThemeMode = prefs["theme_mode"]
        if "auto_zoom" in prefs:
            self.AutoZoomEnabled = prefs["auto_zoom"]
        if "dim_others" in prefs:
            self.DimBackgroundEnabled = prefs["dim_others"]
        if "dim_transparency" in prefs:
            self.DimTransparency = prefs["dim_transparency"]
        if isinstance(prefs.get("category_presets"), dict):
            self.category_presets = dict(prefs["category_presets"])
        if "group_by" in prefs and prefs["group_by"] in self._group_by_options:
            self._selected_group_by = _to_str(prefs["group_by"])
            self.OnPropertyChanged("SelectedGroupBy")

    def _capture_checked_keys(self):
        keys = set()

        def _walk(node):
            if node.IsChecked:
                keys.add((node.Type, node.Breadcrumb))
            for child in node.Children:
                _walk(child)

        for top in self._tree_nodes:
            _walk(top)
        return keys

    def _restore_checked_keys(self, checked_keys):
        def _walk(node):
            if (node.Type, node.Breadcrumb) in checked_keys:
                node._set_checked_internal(True)
                return
            for child in node.Children:
                _walk(child)

        for top in self._tree_nodes:
            _walk(top)
