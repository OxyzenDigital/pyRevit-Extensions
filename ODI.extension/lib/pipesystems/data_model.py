# -*- coding: utf-8 -*-
"""
ViewModels, BFS Island Solver, and Reactive State for Manage Pipe Systems v2.0.

Strict MVVM ViewModel layer. IronPython 2.7 + CPython 3 compatible.
Zero Revit API calls and zero hardcoded hex colors or WPF system color constants.
"""

import colorsys
import math
from collections import deque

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


def _to_str(val):
    """Safely convert any value to unicode/str."""
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def _new_obs(item_type=object):
    """Create an ObservableCollection[T] or CPython fallback list."""
    try:
        return ObservableCollection[item_type]()
    except Exception:
        return ObservableCollection[object]()


def _normalize_rgb(rgb):
    """Normalize an RGB sequence to a 3-tuple of ints or None."""
    if rgb is None:
        return None
    try:
        return (int(rgb[0]), int(rgb[1]), int(rgb[2]))
    except Exception:
        return None


def _normalize_dim_transparency(value, default=90):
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


def _make_brush(rgb):
    """Create a frozen WPF SolidColorBrush from an (r, g, b) tuple when CLR is available."""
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


def aggregate_rgb_colors(rgb_list):
    """Aggregate child RGB tuples: None if empty/all None, (r,g,b) if uniform, (0,0,0) if mixed."""
    if not rgb_list:
        return None
    unique = set()
    for color in rgb_list:
        unique.add(_normalize_rgb(color))
    if len(unique) == 1:
        return next(iter(unique))
    return (0, 0, 0)


def generate_distinct_rgb(index):
    """Generate a visually distinct (r, g, b) tuple using golden-ratio HSV spacing."""
    golden_ratio = 0.618033988749895
    h = (float(index) * golden_ratio) % 1.0
    s = 0.72
    v = 0.92
    r_f, g_f, b_f = colorsys.hsv_to_rgb(h, s, v)
    r = max(0, min(255, int(round(r_f * 255.0))))
    g = max(0, min(255, int(round(g_f * 255.0))))
    b = max(0, min(255, int(round(b_f * 255.0))))
    return (r, g, b)


def _dedupe_ints(int_items):
    """Deduplicate integer IDs while preserving insertion order."""
    result = []
    seen = set()
    for val in int_items:
        ival = int(val)
        if ival not in seen:
            seen.add(ival)
            result.append(ival)
    return result


# ---------------------------------------------------------------------------
# Pure BFS Connected-Island Solver
# ---------------------------------------------------------------------------

def find_connected_islands(elements_by_id):
    """Group connected elements via BFS, filter 1-element stray noise, and sort largest-first.

    Args:
        elements_by_id: dict {eid_int: el_dict} where el_dict contains:
            - "neighbors": list of connected neighbor int IDs
            - "is_stray_noise_cat": bool (True for pipe/fitting/accessory)
            - "volume_cf": float

    Returns:
        list of sorted eid_int lists, sorted largest-first by total volume then element count.
    """
    if not elements_by_id:
        return []

    valid_ids = sorted([int(k) for k in elements_by_id.keys()])
    valid_set = set(valid_ids)

    # Build symmetric adjacency within the system bucket for order-independent islands
    adj = dict([(eid, set()) for eid in valid_ids])
    for eid in valid_ids:
        el = elements_by_id.get(eid) or {}
        for raw_nid in (el.get("neighbors") or []):
            nid = int(raw_nid)
            if nid in valid_set and nid != eid:
                adj[eid].add(nid)
                adj[nid].add(eid)

    visited = set()
    islands = []

    for start_id in valid_ids:
        if start_id in visited:
            continue
        visited.add(start_id)
        queue = deque([start_id])
        island = []

        while queue:
            curr = queue.popleft()
            island.append(curr)
            for nid in sorted(adj[curr]):
                if nid not in visited:
                    visited.add(nid)
                    queue.append(nid)

        if len(island) == 1:
            el = elements_by_id.get(island[0]) or {}
            if bool(el.get("is_stray_noise_cat")):
                continue

        islands.append(sorted(island))

    def _island_sort_key(isl):
        total_vol = sum(
            (
                float((elements_by_id.get(eid) or {}).get("volume_cf", 0.0) or 0.0)
                for eid in isl
            ),
            0.0,
        )
        return (-total_vol, -len(isl), isl[0])

    islands.sort(key=_island_sort_key)
    return islands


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

    def __repr__(self):
        return self._name

    def ToString(self):
        return self._name


# ---------------------------------------------------------------------------
# Hierarchical Tree & DataGrid Node Models
# ---------------------------------------------------------------------------

class NodeBase(ViewModelBase):
    """Base hierarchical node for SystemsTree and ItemsGrid."""

    def __init__(
        self,
        name,
        node_type,
        abbreviation=u"",
        breadcrumb=u"",
        font_weight=u"Normal",
        system_name=u"",
        mep_system_id=-1,
        is_expanded=True,
        on_check_changed=None,
    ):
        ViewModelBase.__init__(self)
        self._name = _to_str(name)
        self._node_type = _to_str(node_type)
        self._abbreviation = _to_str(abbreviation)
        self._breadcrumb = _to_str(breadcrumb) or self._name
        self._font_weight = _to_str(font_weight)
        self._system_name = _to_str(system_name)
        self._mep_system_id = int(mep_system_id) if mep_system_id is not None else -1
        self._on_check_changed = on_check_changed

        self._children = _new_obs(NodeBase)
        self._all_elements = []

        self._is_checked = False
        self._is_selected = False
        self._is_expanded = bool(is_expanded)

        self._raw_fu = 0.0
        self._raw_length = 0.0
        self._raw_volume = 0.0

        self._fixture_units = u"0.0"
        self._length = u"0.00"
        self._volume = u"0.00"
        self._count = u"-"
        self._count_badge = u"-"
        self._is_split = False
        self._status_code = u"OK"
        self._status_text = u"\u2713 Connected"

        self._color_rgb = None
        self._assigned_color_brush = None

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, value):
        sval = _to_str(value)
        if sval == self._name:
            return
        self._name = sval
        self.OnPropertyChanged("Name")

    @property
    def Type(self):
        return self._node_type

    @property
    def Abbreviation(self):
        return self._abbreviation

    @property
    def FixtureUnits(self):
        return self._fixture_units

    @property
    def Length(self):
        return self._length

    @property
    def Volume(self):
        return self._volume

    @property
    def Count(self):
        return self._count

    @property
    def CountBadge(self):
        return self._count_badge

    @property
    def IsSplit(self):
        return self._is_split

    @property
    def StatusText(self):
        return self._status_text

    @property
    def StatusCode(self):
        return self._status_code

    @property
    def FontWeight(self):
        return self._font_weight

    @property
    def Children(self):
        return self._children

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
    def Breadcrumb(self):
        return self._breadcrumb

    @property
    def SystemName(self):
        return self._system_name

    @property
    def MepSystemId(self):
        return self._mep_system_id

    @property
    def GridRows(self):
        return self._children


class ElementNode(NodeBase):
    """Leaf node representing a Revit MEP element (fixture, equipment, or pipe)."""

    def __init__(self, el_dict, system_name=u"", mep_system_id=-1, breadcrumb=u"", on_check_changed=None):
        el_id = int(el_dict.get("id", -1))
        raw_name = _to_str(el_dict.get("name") or u"Element")
        family_name = _to_str(el_dict.get("family_name") or u"")
        cat_name = _to_str(el_dict.get("category_name") or u"Element")

        if family_name and family_name != cat_name and family_name != raw_name and u":" not in raw_name:
            display_name = u"{} : {}".format(family_name, raw_name)
        else:
            display_name = raw_name

        bc = breadcrumb or (u"{} > {}".format(system_name, display_name) if system_name else display_name)
        NodeBase.__init__(
            self,
            name=display_name,
            node_type=cat_name or u"Element",
            abbreviation=u"",
            breadcrumb=bc,
            font_weight=u"Normal",
            system_name=system_name,
            mep_system_id=mep_system_id,
            is_expanded=False,
            on_check_changed=on_check_changed,
        )
        self._element_id = el_id
        self._all_elements = [el_id] if el_id >= 0 else []

        fu = float(el_dict.get("fixture_units", 0.0) or 0.0)
        length = float(el_dict.get("length_ft", 0.0) or 0.0)
        vol = float(el_dict.get("volume_cf", 0.0) or 0.0)

        self._raw_fu = fu
        self._raw_length = length
        self._raw_volume = vol

        self._fixture_units = u"{:.1f}".format(float(fu)) if fu > 0.0 else u"-"
        self._length = u"{:.2f}".format(float(length)) if length > 0.0 else u"-"
        self._volume = u"{:.3f}".format(float(vol)) if vol > 0.0 else u"-"
        self._count = u"1"
        self._count_badge = u"1 Elem"
        self._is_split = False
        self._status_code = u"OK"
        self._status_text = u"\u2713 Connected"


class NetworkNode(NodeBase):
    """Represents a single connected network island within a split MEP pipe system."""

    def __init__(
        self,
        name,
        island_ids,
        elements_by_id,
        system_name=u"",
        mep_system_id=-1,
        breadcrumb=u"",
        on_check_changed=None,
    ):
        bc = breadcrumb or (u"{} > {}".format(system_name, name) if system_name else name)
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"Network",
            abbreviation=u"",
            breadcrumb=bc,
            font_weight=u"Normal",
            system_name=system_name,
            mep_system_id=mep_system_id,
            is_expanded=True,
            on_check_changed=on_check_changed,
        )
        self._all_elements = _dedupe_ints(island_ids)

        total_vol = 0.0
        total_len = 0.0
        total_fu = 0.0
        terminals = []
        all_els = []

        for eid in self._all_elements:
            el = elements_by_id.get(eid) or {}
            total_vol += float(el.get("volume_cf", 0.0) or 0.0)
            total_len += float(el.get("length_ft", 0.0) or 0.0)
            total_fu += float(el.get("fixture_units", 0.0) or 0.0)
            all_els.append(el)
            is_term = el.get("is_terminal")
            if is_term is None:
                is_term = not bool(el.get("is_stray_noise_cat"))
            if is_term:
                terminals.append(el)

        self._raw_volume = total_vol
        self._raw_length = total_len
        self._raw_fu = total_fu

        self._volume = u"{:.2f}".format(float(total_vol))
        self._length = u"{:.2f}".format(float(total_len))
        self._fixture_units = u"{:.1f}".format(float(total_fu))
        self._count = u"{} Elem".format(len(self._all_elements))
        self._count_badge = self._count
        self._is_split = False
        self._status_code = u"OK"
        self._status_text = u"\u2713 Connected"

        child_source = terminals if terminals else all_els
        child_source = sorted(
            child_source,
            key=lambda e: (
                _to_str(e.get("category_name") or u"").lower(),
                _to_str(e.get("name") or u"").lower(),
                int(e.get("id", -1)),
            ),
        )
        for el in child_source:
            self._children.Add(
                ElementNode(
                    el,
                    system_name=system_name,
                    mep_system_id=mep_system_id,
                    breadcrumb=u"{} > {}".format(bc, _to_str(el.get("name") or u"Element")),
                    on_check_changed=on_check_changed,
                )
            )


class SystemNode(NodeBase):
    """Represents a Revit PipingSystem containing 1 or more connected islands."""

    def __init__(
        self,
        name,
        sys_type,
        sys_abbr,
        sys_fu,
        islands,
        elements_by_id,
        mep_system_id=-1,
        breadcrumb=u"",
        on_check_changed=None,
    ):
        bc = breadcrumb or _to_str(name)
        NodeBase.__init__(
            self,
            name=name,
            node_type=_to_str(sys_type) or u"System",
            abbreviation=sys_abbr,
            breadcrumb=bc,
            font_weight=u"SemiBold",
            system_name=name,
            mep_system_id=mep_system_id,
            is_expanded=True,
            on_check_changed=on_check_changed,
        )

        # Build NetworkNodes temporarily or permanently depending on island count
        net_nodes = []
        for idx, island_ids in enumerate(islands):
            net_name = u"Network {} (Island)".format(idx + 1)
            net_node = NetworkNode(
                name=net_name,
                island_ids=island_ids,
                elements_by_id=elements_by_id,
                system_name=name,
                mep_system_id=mep_system_id,
                breadcrumb=u"{} > {}".format(bc, net_name),
                on_check_changed=on_check_changed,
            )
            net_nodes.append(net_node)

        all_ids = []
        for net in net_nodes:
            all_ids.extend(net.AllElements)
        self._all_elements = _dedupe_ints(all_ids)

        total_vol = sum((net._raw_volume for net in net_nodes), 0.0)
        total_len = sum((net._raw_length for net in net_nodes), 0.0)
        if sys_fu is None:
            resolved_fu = sum((net._raw_fu for net in net_nodes), 0.0)
        else:
            resolved_fu = float(sys_fu)

        self._raw_volume = total_vol
        self._raw_length = total_len
        self._raw_fu = resolved_fu

        self._volume = u"{:.2f}".format(float(total_vol))
        self._length = u"{:.2f}".format(float(total_len))

        net_count = len(net_nodes)
        self._count = u"{} Network".format(net_count) if net_count == 1 else u"{} Networks".format(net_count)

        if net_count > 1:
            self._is_split = True
            self._status_code = u"SPLIT"
            self._status_text = u"! Split ({})".format(net_count)
            self._fixture_units = u"{:.1f} (Split)".format(float(resolved_fu))
            self._count_badge = u"{} Networks".format(net_count)
            for net in net_nodes:
                self._children.Add(net)
        else:
            self._is_split = False
            self._status_code = u"OK"
            self._status_text = u"\u2713 Connected"
            self._fixture_units = u"{:.1f}".format(float(resolved_fu))
            self._count_badge = u"{} Elem".format(len(self._all_elements))
            if net_nodes:
                for child_el in net_nodes[0].Children:
                    # Re-parent breadcrumb directly under system node
                    child_el._breadcrumb = u"{} > {}".format(bc, child_el.Name)
                    self._children.Add(child_el)


class TypeNode(NodeBase):
    """Represents a PipingSystemType grouping node containing SystemNodes."""

    def __init__(self, name, breadcrumb=u"", on_check_changed=None):
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"System Type",
            abbreviation=u"",
            breadcrumb=breadcrumb or name,
            font_weight=u"Bold",
            system_name=u"",
            mep_system_id=-1,
            is_expanded=True,
            on_check_changed=on_check_changed,
        )

    def aggregate_stats(self):
        """Aggregate metrics, element IDs, and split status from child SystemNodes."""
        children = list(self._children)
        self._raw_volume = sum((c._raw_volume for c in children), 0.0)
        self._raw_length = sum((c._raw_length for c in children), 0.0)
        self._raw_fu = sum((c._raw_fu for c in children), 0.0)

        all_ids = []
        split_count = 0
        for c in children:
            all_ids.extend(c.AllElements)
            if c.IsSplit:
                split_count += 1
        self._all_elements = _dedupe_ints(all_ids)

        self._volume = u"{:.2f}".format(float(self._raw_volume))
        self._length = u"{:.2f}".format(float(self._raw_length))
        self._fixture_units = u"{:.1f}".format(float(self._raw_fu))
        self._count = u"{} Systems".format(len(children))
        self._count_badge = u"{} Sys".format(len(children))
        self._is_split = split_count > 0
        if self._is_split:
            self._status_code = u"SPLIT"
            self._status_text = u"! Split ({})".format(split_count)
        else:
            self._status_code = u"OK"
            self._status_text = u"\u2713 Connected"


class ClassificationNode(NodeBase):
    """Top-level System Classification grouping node containing TypeNodes."""

    def __init__(self, name, on_check_changed=None):
        NodeBase.__init__(
            self,
            name=name,
            node_type=u"Classification",
            abbreviation=u"",
            breadcrumb=name,
            font_weight=u"Bold",
            system_name=u"",
            mep_system_id=-1,
            is_expanded=True,
            on_check_changed=on_check_changed,
        )

    def aggregate_stats(self):
        """Aggregate metrics, element IDs, and split status from child TypeNodes."""
        children = list(self._children)
        self._raw_volume = sum((c._raw_volume for c in children), 0.0)
        self._raw_length = sum((c._raw_length for c in children), 0.0)
        self._raw_fu = sum((c._raw_fu for c in children), 0.0)

        all_ids = []
        split_sys_count = 0
        for t_node in children:
            all_ids.extend(t_node.AllElements)
            for sys_node in t_node.Children:
                if sys_node.IsSplit:
                    split_sys_count += 1
        self._all_elements = _dedupe_ints(all_ids)

        self._volume = u"{:.2f}".format(float(self._raw_volume))
        self._length = u"{:.2f}".format(float(self._raw_length))
        self._fixture_units = u"{:.1f}".format(float(self._raw_fu))
        self._count = u"{} Types".format(len(children))
        self._count_badge = u"{} Types".format(len(children))
        self._is_split = split_sys_count > 0
        if self._is_split:
            self._status_code = u"SPLIT"
            self._status_text = u"! Split ({})".format(split_sys_count)
        else:
            self._status_code = u"OK"
            self._status_text = u"\u2713 Connected"


# ---------------------------------------------------------------------------
# Main Workbench ViewModel
# ---------------------------------------------------------------------------

def _empty_harvest():
    return {
        "doc_title": u"",
        "doc_key": "",
        "view_name": u"",
        "view_id_int": -1,
        "source_mode": "view",
        "selected_ids_int": [],
        "elements": [],
    }


def _is_valid_label(val):
    s = _to_str(val).strip()
    return bool(s and s != u"Undefined" and s != u"Unassigned")


class ManagePipeSystemsViewModel(ViewModelBase):
    """Main ViewModel for the Manage Pipe Systems modeless WPF workbench."""

    def __init__(self):
        ViewModelBase.__init__(self)
        self._raw_harvest = _empty_harvest()
        self.persistent_rgb_map = {}
        self.disabled_filter_ids = []
        self.dimmed_ids = []

        self._theme_mode = u"Auto"
        self._scope_mode = u"view"
        self._is_selection_locked = False
        self._search_text = u""
        self._show_split_only = False
        self._dim_background_enabled = True
        self._dim_transparency = 90
        self._auto_zoom_enabled = True
        self._is_isolated = False
        self._banner_visible = False
        self._banner_message = u""

        self._tree_nodes = _new_obs(NodeBase)
        self._grid_rows = _new_obs(object)
        self._all_system_nodes = []
        self._total_systems_count = 0
        self._total_split_count = 0
        self._visible_element_count = 0

        self._selected_tree_node = None
        self._selected_grid_items = []
        self._new_system_name = u""

        self._header_title = u"No systems loaded"
        self._header_type_label = u"Scope"
        self._header_breadcrumb = u"Active view"
        self._header_abbreviation = u""
        self._header_fixture_units = u"0.0"
        self._header_length_text = u"0.00"
        self._header_volume_text = u"0.00"
        self._header_count_text = u"0 Systems"
        self._header_split_summary = u"Click Refresh to scan the active view or switch to Live Selection."
        self._header_is_split = False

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
        return u"Manage Pipe Systems"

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
        return u"No active model"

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

    def _notify_scope_changed(self):
        for prop in (
            "ScopeIsView",
            "ScopeIsSelection",
            "IsSelectionLocked",
            "LockButtonText",
            "CanLockSelection",
            "ModeBadgeText",
            "ModeBadgeStatus",
            "EmptyStateTitle",
            "EmptyStateSubtitle",
        ):
            self.OnPropertyChanged(prop)
        self._update_header_and_kpis()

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
        return u"Locked" if self._is_selection_locked else u"Lock selection"

    @property
    def CanLockSelection(self):
        return self.ScopeIsSelection

    # ------------------------------------------------------------------
    # Filter / View Options / Banner Properties
    # ------------------------------------------------------------------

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
    def ShowSplitOnly(self):
        return self._show_split_only

    @ShowSplitOnly.setter
    def ShowSplitOnly(self, value):
        bval = bool(value)
        if bval == self._show_split_only:
            return
        self._show_split_only = bval
        self.OnPropertyChanged("ShowSplitOnly")
        self.rebuild_view()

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
        norm = _normalize_dim_transparency(value, default=90)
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
    def HasData(self):
        return len(self._raw_harvest.get("elements") or []) > 0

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
    # Tree, Header, Rename & DataGrid Properties
    # ------------------------------------------------------------------

    @property
    def TreeNodes(self):
        return self._tree_nodes

    @property
    def TreeSummaryText(self):
        if self._total_systems_count == 0:
            return u"No systems"
        return u"{} systems ({} split) \u2022 {} elem".format(
            self._total_systems_count,
            self._total_split_count,
            self._visible_element_count,
        )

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
    def HeaderAbbreviation(self):
        return self._header_abbreviation

    @property
    def HeaderAbbreviationSub(self):
        abbr = (self.HeaderAbbreviation or u"").strip()
        if abbr:
            return u"Abbr: {}".format(abbr)
        return u"System load"

    @property
    def HeaderFixtureUnits(self):
        return self._header_fixture_units

    @property
    def HeaderLengthText(self):
        return self._header_length_text

    @property
    def HeaderVolumeText(self):
        return self._header_volume_text

    @property
    def HeaderVolumeSub(self):
        return u"Pipe internal volume"

    @property
    def HeaderCountText(self):
        return self._header_count_text

    @property
    def HeaderSplitSummary(self):
        return self._header_split_summary

    @property
    def HeaderIsSplit(self):
        return self._header_is_split

    @property
    def NewSystemName(self):
        return self._new_system_name

    @NewSystemName.setter
    def NewSystemName(self, value):
        sval = _to_str(value)
        if sval == self._new_system_name:
            return
        self._new_system_name = sval
        self.OnPropertyChanged("NewSystemName")
        self.OnPropertyChanged("CanRename")

    @property
    def CanRename(self):
        if not isinstance(self._selected_tree_node, SystemNode):
            return False
        if not (self._new_system_name and self._new_system_name.strip()):
            return False
        if self._selected_tree_node.MepSystemId < 0 and self._selected_tree_node.Name == u"Unassigned":
            return False
        return True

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
        if self.HasData and (self.HasSearchText or self._show_split_only):
            return u"No matching pipe systems"
        if self._selected_tree_node is not None:
            return u"No rows under this item"
        if self.ScopeIsSelection:
            return u"Select pipe elements in Revit"
        return u"No pipe systems loaded"

    @property
    def EmptyStateSubtitle(self):
        if self.HasData and (self.HasSearchText or self._show_split_only):
            return u"Clear the search or Split only to see every system."
        if self._selected_tree_node is not None:
            return u"This node has no nested rows to display."
        if self.ScopeIsSelection:
            return u"Select pipes, fittings, accessories or fixtures in Revit, or switch to Active view."
        return u"Click Scan to read the pipes, fittings and fixtures in the active view."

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
    def CanColorize(self):
        return len(self.get_target_element_ids()) > 0

    @property
    def CanResetColors(self):
        return len(self.persistent_rgb_map) > 0 or len(self.disabled_filter_ids) > 0

    @property
    def CanDisconnect(self):
        return len(self.get_target_element_ids()) > 0

    @property
    def CanWriteParam(self):
        return len(self.get_checked_systems()) > 0

    @property
    def ModeBadgeText(self):
        if self.ScopeIsView:
            return u"Scope: active view"
        if self._is_selection_locked:
            return u"Scope: locked selection"
        return u"Scope: live selection"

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
        """Load read-only element harvest from revit_io, solve islands, and rebuild tree."""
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
            self._on_node_check_changed()

        self.StatusMessage = u"Found {} system(s) across {} element(s).".format(
            self._total_systems_count,
            len(elements),
        )

    def clear_data(self):
        """Clear harvested data, tree, grid, and selection cleanly."""
        self._raw_harvest = _empty_harvest()
        self.persistent_rgb_map = {}
        self._tree_nodes = _new_obs(NodeBase)
        self._grid_rows = _new_obs(object)
        self._all_system_nodes = []
        self._total_systems_count = 0
        self._total_split_count = 0
        self._visible_element_count = 0
        self._selected_tree_node = None
        self._selected_grid_items = []
        self._new_system_name = u""
        self._selection_status_text = u"0 elements"

        for prop in (
            "DocumentContextText",
            "TreeNodes",
            "GridRows",
            "SelectedTreeNode",
            "TreeSummaryText",
            "NewSystemName",
            "SelectionStatusText",
        ):
            self.OnPropertyChanged(prop)

        self._refresh_grid_rows()
        self._update_header_and_kpis()
        self._notify_action_flags()
        self.StatusMessage = u"List cleared."

    def rebuild_view(self):
        """Solve connected islands per system, apply SearchText/ShowSplitOnly filters, and build tree."""
        raw_elements = self._raw_harvest.get("elements") or []
        systems_meta = self._raw_harvest.get("systems") or {}
        query = (self._search_text or u"").strip().lower()

        self._selected_tree_node = None
        self._selected_grid_items = []
        self._new_system_name = u""

        # 1. Group all elements by (sys_class, sys_type, sys_name) BEFORE filtering
        #    so BFS connectivity is never severed by search filters.
        buckets = {}
        for el in raw_elements:
            eid = int(el.get("id", -1))
            if eid < 0:
                continue
            sys_class = _to_str(el.get("sys_class")) if _is_valid_label(el.get("sys_class")) else u"Unassigned"
            sys_type = _to_str(el.get("sys_type")) if _is_valid_label(el.get("sys_type")) else u"Unassigned"
            sys_name = _to_str(el.get("sys_name")) if _is_valid_label(el.get("sys_name")) else u"Unassigned"
            sys_abbr = _to_str(el.get("sys_abbr")) if _is_valid_label(el.get("sys_abbr")) else u""
            mep_id = int(el.get("mep_system_id", -1) if el.get("mep_system_id") is not None else -1)

            key = (sys_class, sys_type, sys_name)
            if key not in buckets:
                buckets[key] = {
                    "class": sys_class,
                    "type": sys_type,
                    "name": sys_name,
                    "abbr": sys_abbr,
                    "mep_id": mep_id,
                    "sys_fu": el.get("sys_fu"),
                    "elements_by_id": {},
                }
            bucket = buckets[key]
            bucket["elements_by_id"][eid] = el
            if bucket["mep_id"] < 0 and mep_id >= 0:
                bucket["mep_id"] = mep_id
            if not bucket["abbr"] and sys_abbr:
                bucket["abbr"] = sys_abbr
            if bucket["sys_fu"] is None and el.get("sys_fu") is not None:
                bucket["sys_fu"] = el.get("sys_fu")

        # 2. Solve BFS islands per system and apply Split Only / Search filters
        hierarchy = {}
        all_sys_nodes = []
        visible_el_ids = set()

        for key, bdata in buckets.items():
            cls_name = bdata["class"]
            typ_name = bdata["type"]
            sys_name = bdata["name"]
            sys_abbr = bdata["abbr"]
            mep_id = bdata["mep_id"]
            els_by_id = bdata["elements_by_id"]

            sys_fu = bdata["sys_fu"]
            if sys_fu is None and mep_id >= 0 and mep_id in systems_meta:
                sys_fu = (systems_meta.get(mep_id) or {}).get("sys_fu")

            islands = find_connected_islands(els_by_id)
            if not islands:
                continue

            is_split = len(islands) > 1
            if self._show_split_only and not is_split:
                continue

            if query:
                matched = (
                    query in cls_name.lower()
                    or query in typ_name.lower()
                    or query in sys_name.lower()
                    or query in sys_abbr.lower()
                )
                if not matched:
                    for eid in els_by_id:
                        el = els_by_id[eid]
                        hay = u" ".join([
                            _to_str(el.get("name", u"")),
                            _to_str(el.get("family_name", u"")),
                            _to_str(el.get("category_name", u"")),
                            _to_str(eid),
                        ]).lower()
                        if query in hay:
                            matched = True
                            break
                if not matched:
                    continue

            sys_breadcrumb = u"{} > {} > {}".format(cls_name, typ_name, sys_name)
            sys_node = SystemNode(
                name=sys_name,
                sys_type=typ_name,
                sys_abbr=sys_abbr,
                sys_fu=sys_fu,
                islands=islands,
                elements_by_id=els_by_id,
                mep_system_id=mep_id,
                breadcrumb=sys_breadcrumb,
                on_check_changed=self._on_node_check_changed,
            )
            hierarchy.setdefault(cls_name, {}).setdefault(typ_name, []).append(sys_node)
            all_sys_nodes.append(sys_node)
            visible_el_ids.update(sys_node.AllElements)

        # 3. Assemble ClassificationNode -> TypeNode -> SystemNode
        root_obs = _new_obs(NodeBase)
        for cls_name in sorted(hierarchy.keys(), key=lambda s: s.lower()):
            c_node = ClassificationNode(cls_name, on_check_changed=self._on_node_check_changed)
            type_dict = hierarchy[cls_name]
            for typ_name in sorted(type_dict.keys(), key=lambda s: s.lower()):
                t_breadcrumb = u"{} > {}".format(cls_name, typ_name)
                t_node = TypeNode(
                    typ_name,
                    breadcrumb=t_breadcrumb,
                    on_check_changed=self._on_node_check_changed,
                )
                for s_node in sorted(type_dict[typ_name], key=lambda n: n.Name.lower()):
                    t_node.Children.Add(s_node)
                t_node.aggregate_stats()
                c_node.Children.Add(t_node)
            c_node.aggregate_stats()
            root_obs.Add(c_node)

        self._tree_nodes = root_obs
        self._all_system_nodes = all_sys_nodes
        self._total_systems_count = len(all_sys_nodes)
        self._total_split_count = sum(1 for s in all_sys_nodes if s.IsSplit)
        self._visible_element_count = len(visible_el_ids)
        self._selection_status_text = u"{} element(s)".format(self._visible_element_count)

        self._sync_colors_from_map()

        for prop in (
            "TreeNodes",
            "SelectedTreeNode",
            "TreeSummaryText",
            "NewSystemName",
            "SelectionStatusText",
        ):
            self.OnPropertyChanged(prop)

        self._refresh_grid_rows()
        self._update_header_and_kpis()
        self._notify_action_flags()

    def _on_node_check_changed(self):
        self.OnPropertyChanged("CheckAllButtonText")
        self._notify_action_flags()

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

    def _update_header_and_kpis(self):
        node = self._selected_tree_node
        if node is None:
            if self._total_systems_count > 0:
                self._header_title = u"All pipe systems"
                self._header_count_text = u"{} Systems".format(self._total_systems_count)
                if self._total_split_count > 0:
                    self._header_split_summary = u"{} split / {} total systems".format(
                        self._total_split_count,
                        self._total_systems_count,
                    )
                else:
                    self._header_split_summary = u"All {} systems connected".format(
                        self._total_systems_count
                    )
            else:
                self._header_title = u"No systems loaded"
                self._header_count_text = u"0 Systems"
                self._header_split_summary = (
                    u"Click Scan to read the active view."
                    if self.ScopeIsView
                    else u"Select pipe elements in Revit."
                )

            self._header_type_label = u"Scope"
            self._header_breadcrumb = u"Active view" if self.ScopeIsView else u"Live selection"
            self._header_abbreviation = u""
            total_fu = sum((n._raw_fu for n in self._tree_nodes), 0.0)
            total_len = sum((n._raw_length for n in self._tree_nodes), 0.0)
            total_vol = sum((n._raw_volume for n in self._tree_nodes), 0.0)
            self._header_fixture_units = u"{:.1f}".format(float(total_fu))
            self._header_length_text = u"{:.2f}".format(float(total_len))
            self._header_volume_text = u"{:.2f}".format(float(total_vol))
            self._header_is_split = self._total_split_count > 0
        else:
            self._header_title = node.Name
            self._header_type_label = node.Type
            self._header_breadcrumb = node.Breadcrumb
            self._header_abbreviation = node.Abbreviation
            self._header_fixture_units = node.FixtureUnits
            self._header_length_text = node.Length
            self._header_volume_text = node.Volume
            self._header_count_text = node.Count
            self._header_is_split = bool(node.IsSplit)

            if isinstance(node, SystemNode):
                if node.IsSplit:
                    self._header_split_summary = u"Split into {} disconnected networks".format(
                        len(node.Children)
                    )
                else:
                    self._header_split_summary = u"1 connected network"
            elif isinstance(node, NetworkNode):
                self._header_split_summary = u"Connected island of {}".format(node.SystemName)
            elif isinstance(node, (ClassificationNode, TypeNode)):
                if node.IsSplit:
                    self._header_split_summary = node.StatusText
                else:
                    self._header_split_summary = u"All systems connected"
            else:
                self._header_split_summary = node.Type

        for prop in (
            "HeaderTitle",
            "HeaderTypeLabel",
            "HeaderBreadcrumb",
            "HeaderAbbreviation",
            "HeaderAbbreviationSub",
            "HeaderFixtureUnits",
            "HeaderLengthText",
            "HeaderVolumeText",
            "HeaderVolumeSub",
            "HeaderCountText",
            "HeaderSplitSummary",
            "HeaderIsSplit",
        ):
            self.OnPropertyChanged(prop)

    def _notify_action_flags(self):
        for prop in (
            "HasData",
            "CanColorize",
            "CanResetColors",
            "CanDisconnect",
            "CanWriteParam",
            "CanIsolate",
            "CanRename",
            "CheckAllButtonText",
        ):
            self.OnPropertyChanged(prop)

    # ------------------------------------------------------------------
    # Selection, Tree Navigation, Colorization & Parameter Map Builders
    # ------------------------------------------------------------------

    def set_selected_tree_node(self, node):
        """Set active TreeView node and update header, rename input, and GridRows."""
        if node is self._selected_tree_node:
            return
        self._selected_tree_node = node
        self._selected_grid_items = []

        if isinstance(node, SystemNode):
            self._new_system_name = node.Name
        else:
            self._new_system_name = u""

        self.OnPropertyChanged("SelectedTreeNode")
        self.OnPropertyChanged("NewSystemName")
        self._refresh_grid_rows()
        self._update_header_and_kpis()
        self._notify_action_flags()

    def set_selected_grid_items(self, items):
        """Update selected DataGrid rows and refresh selection status & action flags."""
        sel = list(items or [])
        self._selected_grid_items = sel
        self.OnPropertyChanged("SelectedGridItems")

        if sel:
            el_ids = self._collect_ids_from_items(sel)
            self._selection_status_text = u"{} row(s) selected ({} elem)".format(len(sel), len(el_ids))
        else:
            self._selection_status_text = u"{} element(s)".format(self._visible_element_count)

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

    def get_checked_systems(self):
        """Return checked SystemNodes (or individual NetworkNodes for split systems)."""
        checked = []
        for class_node in self._tree_nodes:
            for type_node in class_node.Children:
                for sys_node in type_node.Children:
                    if sys_node.IsSplit:
                        for net_node in sys_node.Children:
                            if net_node.IsChecked:
                                checked.append(net_node)
                    else:
                        if sys_node.IsChecked:
                            checked.append(sys_node)
        return checked

    def _collect_ids_from_items(self, items):
        ids = []
        seen = set()
        for item in (items or []):
            if isinstance(item, NodeBase):
                for eid in item.AllElements:
                    ival = int(eid)
                    if ival >= 0 and ival not in seen:
                        seen.add(ival)
                        ids.append(ival)
        return ids

    def get_target_element_ids(self, grid_selected_items=None, tree_selected_node=None):
        """Resolve target element IDs: Grid Selection > Tree Selection > Checked Systems."""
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

        checked = self.get_checked_systems()
        if checked:
            return self._collect_ids_from_items(checked)

        return []

    def _get_colorize_target_nodes(self):
        """Resolve nodes for color assignment (checked systems, else grid/tree selection)."""
        checked = self.get_checked_systems()
        if checked:
            return checked
        if self._selected_grid_items:
            nodes = [n for n in self._selected_grid_items if isinstance(n, NodeBase) and n.AllElements]
            if nodes:
                return nodes
        if self._selected_tree_node is not None:
            if isinstance(self._selected_tree_node, SystemNode) and self._selected_tree_node.IsSplit:
                return list(self._selected_tree_node.Children)
            if self._selected_tree_node.AllElements:
                return [self._selected_tree_node]
        return []

    def build_color_assignments(self, start_color_index=None):
        """Build {eid_int: (r, g, b)} cycling palette colors across target nodes."""
        targets = self._get_colorize_target_nodes()
        if not targets:
            return {}

        if start_color_index is None:
            start_idx = 0
            if self._selected_color_option is not None:
                for idx, opt in enumerate(self._color_options):
                    if opt is self._selected_color_option:
                        start_idx = idx
                        break
        else:
            start_idx = max(0, int(start_color_index))

        rgb_by_id = {}
        use_cycling = len(targets) > 1
        palette_len = len(self._color_options)

        for offset, node in enumerate(targets):
            if use_cycling:
                idx = start_idx + offset
                if idx < palette_len:
                    rgb = self._color_options[idx].RgbTuple
                else:
                    rgb = generate_distinct_rgb(idx)
            else:
                if start_idx < palette_len:
                    rgb = self._color_options[start_idx].RgbTuple
                elif self._selected_color_option is not None:
                    rgb = self._selected_color_option.RgbTuple
                else:
                    rgb = generate_distinct_rgb(start_idx)

            for eid in node.AllElements:
                ival = int(eid)
                if ival >= 0:
                    rgb_by_id[ival] = rgb

        return rgb_by_id

    def build_write_param_map(self):
        """Build {eid_int: network_label_str} for checked systems/networks."""
        checked = self.get_checked_systems()
        if not checked:
            return {}

        param_map = {}
        for node in checked:
            if isinstance(node, NetworkNode) and node.SystemName:
                val = u"{} : {}".format(node.SystemName, node.Name)
            else:
                val = node.Name
            for eid in node.AllElements:
                ival = int(eid)
                if ival >= 0:
                    param_map[ival] = val
        return param_map

    def apply_color_map_updates(self, rgb_by_id):
        """Update persistent_rgb_map and re-aggregate ColorRgb across the tree."""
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
        for raw_id in cleared_ids:
            self.persistent_rgb_map.pop(int(raw_id), None)

        self._sync_colors_from_map()
        self._notify_action_flags()

    def _sync_colors_from_map(self):
        for top in self._tree_nodes:
            self._reaggregate_node_color_recursive(top)

    def _reaggregate_node_color_recursive(self, node):
        if isinstance(node, ElementNode):
            eid = node.AllElements[0] if node.AllElements else -1
            node.ColorRgb = self.persistent_rgb_map.get(eid)
            return node.ColorRgb

        for child in node.Children:
            self._reaggregate_node_color_recursive(child)

        if isinstance(node, NetworkNode):
            node.ColorRgb = aggregate_rgb_colors(
                [self.persistent_rgb_map.get(eid) for eid in node.AllElements]
            )
            return node.ColorRgb

        if isinstance(node, SystemNode) and not node.IsSplit:
            node.ColorRgb = aggregate_rgb_colors(
                [self.persistent_rgb_map.get(eid) for eid in node.AllElements]
            )
            return node.ColorRgb

        node.ColorRgb = aggregate_rgb_colors([c.ColorRgb for c in node.Children])
        return node.ColorRgb

    # ------------------------------------------------------------------
    # Theme & Preferences
    # ------------------------------------------------------------------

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
            "scope_mode": self._scope_mode,
            "auto_zoom": bool(self._auto_zoom_enabled),
            "dim_others": bool(self._dim_background_enabled),
            "dim_transparency": int(self._dim_transparency),
            "show_split_only": bool(self._show_split_only),
        }

    def apply_preferences(self, prefs):
        """Apply persisted user workbench preferences safely."""
        if not isinstance(prefs, dict):
            return
        if "theme_mode" in prefs:
            self.ThemeMode = prefs["theme_mode"]
        if "scope_mode" in prefs and prefs["scope_mode"] in ("view", "selection", u"view", u"selection"):
            self._scope_mode = _to_str(prefs["scope_mode"])
            if self._scope_mode == u"view":
                self._is_selection_locked = False
            self._notify_scope_changed()
        if "auto_zoom" in prefs:
            self.AutoZoomEnabled = prefs["auto_zoom"]
        if "dim_others" in prefs:
            self.DimBackgroundEnabled = prefs["dim_others"]
        if "dim_transparency" in prefs:
            self.DimTransparency = prefs["dim_transparency"]
        if "show_split_only" in prefs:
            self.ShowSplitOnly = prefs["show_split_only"]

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
