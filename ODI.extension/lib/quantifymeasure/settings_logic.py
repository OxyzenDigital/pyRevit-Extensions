# -*- coding: utf-8 -*-
"""Settings ViewModel and WPF dialog controller for Quantify & Measure.

Compatible with both IronPython 2.7 and CPython 3.
CLR and pyRevit imports are guarded so CPython tests can import and exercise
SettingsViewModel without Revit.
"""

import json
import os
import re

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
    import System
    from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
    from System.Collections.ObjectModel import ObservableCollection
    from System.Windows.Input import ICommand
    _HAS_CLR = True
except Exception:
    System = None
    _HAS_CLR = False

    class INotifyPropertyChanged(object):
        """Fallback INotifyPropertyChanged base for non-CLR environments."""
        pass

    class PropertyChangedEventArgs(object):
        """Fallback PropertyChangedEventArgs for non-CLR environments."""

        def __init__(self, name):
            self.PropertyName = name

    class ICommand(object):
        """Fallback ICommand base for non-CLR environments."""
        pass

    class _FallbackList(list):
        """List subclass emulating .NET ObservableCollection methods."""

        def Add(self, item):
            self.append(item)

        def Remove(self, item):
            if item in self:
                self.remove(item)
                return True
            return False

        def Clear(self):
            del self[:]

        @property
        def Count(self):
            return len(self)

    class _FallbackObservableCollection(object):
        """Subscriptable factory returning _FallbackList."""

        def __getitem__(self, _item):
            return _FallbackList

    ObservableCollection = _FallbackObservableCollection()

try:
    from pyrevit import forms, script
    _HAS_PYREVIT = True
except Exception:
    forms = None
    script = None
    _HAS_PYREVIT = False

try:
    from . import calculators
    from . import revit_io
except Exception:
    try:
        from quantifymeasure import calculators
        from quantifymeasure import revit_io
    except Exception:
        import calculators
        import revit_io

try:
    import odi_theme
except Exception:
    try:
        from .. import odi_theme
    except Exception:
        odi_theme = None

try:
    from odishared.ui import theme as ui_theme
except Exception:
    ui_theme = None


_WPFWindowBase = (
    forms.WPFWindow
    if (forms is not None and hasattr(forms, "WPFWindow"))
    else object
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


def _coerce_numeric(val):
    """Convert clean numeric strings to int/float for JSON persistence."""
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val
    text = _to_str(val).strip()
    if not text:
        return 0.0
    try:
        num = float(text)
        if num.is_integer() and "." not in text:
            return int(num)
        return num
    except (TypeError, ValueError):
        return val


class ViewModelBase(INotifyPropertyChanged):
    """Base ViewModel class implementing INotifyPropertyChanged."""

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
            handler(self, args)


class RelayCommand(ICommand):
    """ICommand wrapper compatible with IronPython 2.7 and CPython 3."""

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
            return bool(self.can_execute(parameter))
        return True

    def Execute(self, parameter=None):
        if self.CanExecute(parameter):
            self.action(parameter)


class CalculationItemVM(ViewModelBase):
    """ViewModel representing a single calculation parameter row."""

    def __init__(self, data):
        ViewModelBase.__init__(self)
        data = data if isinstance(data, dict) else {}
        self.ItemId = data.get("itemId", "")
        self._label = data.get("label", "Unknown")
        self.Type = data.get("type", "input")
        self._value = data.get("value", 0)

    @property
    def Label(self):
        return self._label

    @Label.setter
    def Label(self, val):
        self._label = val
        self.OnPropertyChanged("Label")

    @property
    def Value(self):
        return self._value

    @Value.setter
    def Value(self, val):
        self._value = val
        self.OnPropertyChanged("Value")

    def to_dict(self):
        return {
            "itemId": self.ItemId,
            "label": self.Label,
            "type": self.Type,
            "value": _coerce_numeric(self.Value),
        }


class MaterialTypeVM(ViewModelBase):
    """ViewModel representing a material preset under a MaterialGroupVM."""

    def __init__(self, data):
        ViewModelBase.__init__(self)
        data = data if isinstance(data, dict) else {}
        self.MaterialId = data.get("materialId", "")
        self._name = data.get("name", "Unnamed Type")
        self._units = data.get("units", "")

        self.CalculationItems = _new_obs(CalculationItemVM)
        for item in data.get("calculationItems", []):
            self.CalculationItems.Add(CalculationItemVM(item))

        self._is_selected = False

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, val):
        self._name = val
        self.OnPropertyChanged("Name")

    @property
    def Units(self):
        return self._units

    @Units.setter
    def Units(self, val):
        self._units = val
        self.OnPropertyChanged("Units")

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, val):
        self._is_selected = bool(val)
        self.OnPropertyChanged("IsSelected")

    def to_dict(self):
        return {
            "materialId": self.MaterialId,
            "name": self.Name,
            "units": self.Units,
            "calculationItems": [i.to_dict() for i in self.CalculationItems],
        }


class MaterialGroupVM(ViewModelBase):
    """ViewModel representing a material group under a CategoryVM."""

    def __init__(self, data):
        ViewModelBase.__init__(self)
        data = data if isinstance(data, dict) else {}
        self._name = data.get("name", "Unnamed Group")
        self._is_expanded = True
        self._is_selected = False

        self.Types = _new_obs(MaterialTypeVM)
        for typ in data.get("types", []):
            self.Types.Add(MaterialTypeVM(typ))

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, val):
        self._name = val
        self.OnPropertyChanged("Name")

    @property
    def IsExpanded(self):
        return self._is_expanded

    @IsExpanded.setter
    def IsExpanded(self, val):
        self._is_expanded = bool(val)
        self.OnPropertyChanged("IsExpanded")

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, val):
        self._is_selected = bool(val)
        self.OnPropertyChanged("IsSelected")

    def to_dict(self):
        return {
            "name": self.Name,
            "types": [t.to_dict() for t in self.Types],
        }


class CategoryVM(ViewModelBase):
    """ViewModel representing a Revit category node in the settings tree."""

    def __init__(self, data):
        ViewModelBase.__init__(self)
        data = data if isinstance(data, dict) else {}
        self.CategoryId = data.get("categoryId", "")
        self._name = data.get("name", "Unnamed Category")
        self._is_expanded = True
        self._is_selected = False

        self.Groups = _new_obs(MaterialGroupVM)
        for grp in data.get("groups", []):
            self.Groups.Add(MaterialGroupVM(grp))

    @property
    def Name(self):
        return self._name

    @Name.setter
    def Name(self, val):
        self._name = val
        self.OnPropertyChanged("Name")

    @property
    def IsExpanded(self):
        return self._is_expanded

    @IsExpanded.setter
    def IsExpanded(self, val):
        self._is_expanded = bool(val)
        self.OnPropertyChanged("IsExpanded")

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, val):
        self._is_selected = bool(val)
        self.OnPropertyChanged("IsSelected")

    def to_dict(self):
        return {
            "categoryId": self.CategoryId,
            "name": self.Name,
            "groups": [g.to_dict() for g in self.Groups],
        }


class SettingsViewModel(ViewModelBase):
    """Main ViewModel for managing calculation categories, groups, types, and fields."""

    def __init__(self, raw_dict=None, prompt_func=None, confirm_func=None):
        ViewModelBase.__init__(self)
        self.Categories = _new_obs(CategoryVM)
        self._selected_item = None
        self._prompt_func = prompt_func
        self._confirm_func = confirm_func
        self.RemoveFieldCommand = RelayCommand(self.remove_calculation_item)
        self.load_data(raw_dict=raw_dict)

    @property
    def SelectedItem(self):
        return self._selected_item

    @SelectedItem.setter
    def SelectedItem(self, val):
        self._selected_item = val
        self.OnPropertyChanged("SelectedItem")
        self.OnPropertyChanged("SelectedType")

    @property
    def SelectedType(self):
        if isinstance(self._selected_item, MaterialTypeVM):
            return self._selected_item
        return None

    def load_data(self, raw_dict=None):
        """Load settings from raw_dict or calculators.load_settings_dict()."""
        self.Categories.Clear()
        self.SelectedItem = None

        if raw_dict is not None:
            data = calculators.normalize_settings_data(raw_dict)
        else:
            data = calculators.load_settings_dict()

        for cat in data.get("categories", []):
            self.Categories.Add(CategoryVM(cat))

        if raw_dict is None and self.Categories.Count == 0:
            self.populate_defaults()

    def reset_to_defaults(self):
        """Reload bundled default settings from calculators.DEFAULT_SETTINGS_FILE."""
        raw = None
        default_path = calculators.DEFAULT_SETTINGS_FILE
        if default_path and os.path.exists(default_path):
            try:
                with open(default_path, "r") as f:
                    raw = json.load(f)
            except Exception as e:
                print("Error loading default settings: {}".format(e))
                raw = None

        if raw is not None:
            self.load_data(raw_dict=raw)
        else:
            self.Categories.Clear()
            self.SelectedItem = None

        if self.Categories.Count == 0:
            self.populate_defaults()

    def populate_defaults(self):
        """Populate fallback default categories when no JSON file is available."""
        def item(item_id, label, val):
            return {"itemId": item_id, "label": label, "type": "input", "value": val}

        walls = CategoryVM({
            "categoryId": "OST_Walls",
            "name": "Walls",
            "groups": [
                {
                    "name": "Masonry",
                    "types": [
                        {
                            "materialId": "cmu_standard",
                            "name": "CMU - Standard (8x8x16)",
                            "units": "Block",
                            "calculationItems": [
                                item("units_per_sf", "Blocks per SF", 1.125),
                                item("waste_factor", "Waste Factor (%)", 10),
                            ],
                        },
                        {
                            "materialId": "brick_modular",
                            "name": "Brick - Modular",
                            "units": "Brick",
                            "calculationItems": [
                                item("units_per_sf", "Bricks per SF", 6.75),
                                item("waste_factor", "Waste Factor (%)", 5),
                            ],
                        },
                    ],
                },
                {
                    "name": "Finishes",
                    "types": [
                        {
                            "materialId": "paint_acrylic",
                            "name": "Paint - Acrylic Latex",
                            "units": "Gal",
                            "calculationItems": [
                                item("coverage_per_gal", "Coverage (SF/Gal)", 350),
                                item("coats", "Coats", 2),
                                item("waste_factor", "Waste Factor (%)", 10),
                            ],
                        }
                    ],
                },
            ],
        })
        floors = CategoryVM({
            "categoryId": "OST_Floors",
            "name": "Floors",
            "groups": [
                {
                    "name": "Tiling",
                    "types": [
                        {
                            "materialId": "ceramic_12x12",
                            "name": "Ceramic Tile 12x12",
                            "units": "Tile",
                            "calculationItems": [
                                item("tile_area", "Tile Area (SF)", 1.0),
                                item("waste_factor", "Waste Factor (%)", 10),
                            ],
                        }
                    ],
                }
            ],
        })
        ceilings = CategoryVM({
            "categoryId": "OST_Ceilings",
            "name": "Ceilings",
            "groups": [
                {
                    "name": "ACT",
                    "types": [
                        {
                            "materialId": "act_2x2",
                            "name": "2x2 Acoustic Grid",
                            "units": "Tile",
                            "calculationItems": [
                                item("tile_area", "Tile Area (SF)", 4.0),
                                item("waste_factor", "Waste Factor (%)", 10),
                            ],
                        }
                    ],
                }
            ],
        })
        self.Categories.Add(walls)
        self.Categories.Add(floors)
        self.Categories.Add(ceilings)

    def _find_parent_category(self, target):
        for cat in self.Categories:
            if target is cat:
                return cat
            for grp in cat.Groups:
                if target is grp or target in grp.Types:
                    return cat
        return None

    def _find_parent_group(self, target):
        for cat in self.Categories:
            for grp in cat.Groups:
                if target is grp or target in grp.Types:
                    return grp
        return None

    def _select_node(self, node):
        if self._selected_item is not None and hasattr(self._selected_item, "IsSelected"):
            self._selected_item.IsSelected = False
        if node is not None and hasattr(node, "IsSelected"):
            node.IsSelected = True
        self.SelectedItem = node

    def add_group(self):
        """Add a new MaterialGroupVM under the currently selected category."""
        target_cat = None
        if isinstance(self.SelectedItem, CategoryVM):
            target_cat = self.SelectedItem
        elif self.SelectedItem is not None:
            target_cat = self._find_parent_category(self.SelectedItem)

        if target_cat is None:
            return None

        new_group = MaterialGroupVM({"name": "New Group", "types": []})
        target_cat.Groups.Add(new_group)
        target_cat.IsExpanded = True
        self._select_node(new_group)
        return new_group

    def add_type(self):
        """Add a new MaterialTypeVM under the selected group or sibling's group."""
        target_group = None
        if isinstance(self.SelectedItem, MaterialGroupVM):
            target_group = self.SelectedItem
        elif isinstance(self.SelectedItem, MaterialTypeVM):
            target_group = self._find_parent_group(self.SelectedItem)

        if target_group is None:
            return None

        new_type = MaterialTypeVM({
            "materialId": "",
            "name": "New Type",
            "units": "Unit",
            "calculationItems": [
                {
                    "itemId": "factor",
                    "label": "Factor",
                    "type": "input",
                    "value": 1.0,
                }
            ],
        })
        target_group.Types.Add(new_type)
        target_group.IsExpanded = True
        self._select_node(new_type)
        return new_type

    def _confirm(self, message):
        if self._confirm_func is not None:
            return bool(self._confirm_func(message))
        if forms is not None and hasattr(forms, "alert"):
            return bool(forms.alert(message, yes=True, no=True))
        return True

    def delete_item(self):
        """Delete the currently selected MaterialGroupVM or MaterialTypeVM."""
        sel = self.SelectedItem
        if sel is None:
            return False

        for cat in self.Categories:
            if sel in cat.Groups:
                if self._confirm("Delete the group '{}'?".format(sel.Name)):
                    cat.Groups.Remove(sel)
                    self.SelectedItem = None
                    return True
                return False
            for grp in cat.Groups:
                if sel in grp.Types:
                    if self._confirm("Delete the material type '{}'?".format(sel.Name)):
                        grp.Types.Remove(sel)
                        self.SelectedItem = None
                        return True
                    return False
        return False

    def _prompt_field_name(self):
        if self._prompt_func is not None:
            return self._prompt_func()
        if forms is not None and hasattr(forms, "ask_for_string"):
            return forms.ask_for_string(
                prompt="Field name (for example 'Waste factor (%)'):",
                title="Add field",
            )
        return "New Field"

    def add_calculation_item(self, label=None, default_value=0.0):
        """Add a calculation parameter item to the currently selected MaterialTypeVM."""
        if not self.SelectedType:
            return None

        name = self._prompt_field_name() if label is None else label
        if not name or not _to_str(name).strip():
            return None

        clean_name = _to_str(name).strip()
        safe_id = re.sub(r"[^a-zA-Z0-9]+", "_", clean_name).strip("_").lower()
        if not safe_id:
            safe_id = "field"

        new_item = CalculationItemVM({
            "itemId": safe_id,
            "label": clean_name,
            "type": "input",
            "value": default_value,
        })
        self.SelectedType.CalculationItems.Add(new_item)
        return new_item

    def remove_calculation_item(self, item):
        """Remove a calculation parameter item from the currently selected MaterialTypeVM."""
        if self.SelectedType and item in self.SelectedType.CalculationItems:
            self.SelectedType.CalculationItems.Remove(item)
            return True
        return False

    def save_data(self):
        """Persist settings using calculators.save_settings_dict()."""
        data = {
            "categories": [c.to_dict() for c in self.Categories]
        }
        self.SaveError = u""
        try:
            calculators.save_settings_dict(data)
            return True
        except Exception as e:
            self.SaveError = _to_str(e)
            return False


class SettingsWindow(_WPFWindowBase):
    """WPF dialog window for editing calculation settings."""

    def apply_contrast_foregrounds(self):
        """Off: pyRevit would fix black text on our brushes before the dark theme is applied."""

    def __init__(self, is_dark=None, owner=None):
        xaml_file = os.path.join(os.path.dirname(__file__), "settings_ui.xaml")
        if _WPFWindowBase is not object:
            forms.WPFWindow.__init__(
                self, xaml_file, handle_esc=True, set_owner=(owner is None)
            )
            if owner is not None:
                try:
                    self.Owner = owner
                except Exception:
                    pass

        self.Saved = False
        self._resolved_is_dark = None

        self.apply_theme(is_dark)

        self.ViewModel = SettingsViewModel()
        self.DataContext = self.ViewModel

        self._wire_ui_events()

    def _wire_ui_events(self):
        if hasattr(self, "Btn_Cancel") and self.Btn_Cancel is not None:
            self.Btn_Cancel.Click += self._close_click
        if hasattr(self, "Btn_Save") and self.Btn_Save is not None:
            self.Btn_Save.Click += self.save_click
        if hasattr(self, "Btn_AddGroup") and self.Btn_AddGroup is not None:
            self.Btn_AddGroup.Click += self._add_group_click
        if hasattr(self, "Btn_AddType") and self.Btn_AddType is not None:
            self.Btn_AddType.Click += self._add_type_click
        if hasattr(self, "Btn_Delete") and self.Btn_Delete is not None:
            self.Btn_Delete.Click += self._delete_click
        if hasattr(self, "Btn_AddField") and self.Btn_AddField is not None:
            self.Btn_AddField.Click += self._add_field_click
        if hasattr(self, "Btn_ResetDefaults") and self.Btn_ResetDefaults is not None:
            self.Btn_ResetDefaults.Click += self._reset_defaults_click
        if hasattr(self, "tvCategories") and self.tvCategories is not None:
            self.tvCategories.SelectedItemChanged += self.tree_selection_changed

    def _close_click(self, sender, args):
        self.Close()

    def _add_group_click(self, sender, args):
        self.ViewModel.add_group()

    def _add_type_click(self, sender, args):
        self.ViewModel.add_type()

    def _delete_click(self, sender, args):
        self.ViewModel.delete_item()

    def _add_field_click(self, sender, args):
        self.ViewModel.add_calculation_item()

    def _reset_defaults_click(self, sender, args):
        if forms is not None and hasattr(forms, "alert"):
            if not forms.alert(
                "Put back the calculation settings that come with the tool? Your own groups, types and fields are replaced.",
                yes=True,
                no=True,
            ):
                return
        self.ViewModel.reset_to_defaults()

    def tree_selection_changed(self, sender, args):
        self.ViewModel.SelectedItem = self.tvCategories.SelectedItem

    def save_click(self, sender, args):
        if self.ViewModel.save_data():
            self.Saved = True
            self.Close()
        else:
            err = getattr(self.ViewModel, "SaveError", u"")
            self.say(u"Could not save the settings: {}".format(err) if err else u"Could not save the settings.", "fail")

    def say(self, text, sev=None):
        """The status line, coloured by severity ("fail" | "warn" | "ok" | "info"); plain for None."""
        txt = getattr(self, "Txt_Status", None)
        if txt is None:
            return
        txt.Text = _to_str(text)
        if sev is None or ui_theme is None:
            txt.ClearValue(txt.ForegroundProperty)
        else:
            txt.Foreground = ui_theme.sev_brush(sev, ui_theme.is_dark(self))

    def apply_theme(self, is_dark=None):
        """The ODI look (odishared.ui.theme); is_dark None keeps the last theme, else follows Revit."""
        if is_dark is None:
            is_dark = getattr(self, "_resolved_is_dark", None)
        if is_dark is None:
            if odi_theme is not None:
                is_dark = odi_theme.is_revit_dark_theme()
            else:
                is_dark = revit_io.is_dark_theme()
        self._resolved_is_dark = bool(is_dark)
        if ui_theme is not None and _WPFWindowBase is not object:
            ui_theme.apply(self, self._resolved_is_dark)
