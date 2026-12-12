# -*- coding: utf-8 -*-
"""
ViewModels for Manage Sheets v5.0 (NCS / AIA Deterministic Sheet Aligner).

Strict MVVM ViewModel layer. IronPython 2.7 + CPython 3 compatible.
Zero Revit API calls and zero hardcoded hex colors.
"""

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
    _HAS_CLR = True
except Exception:
    _HAS_CLR = False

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
    from . import ncs_engine
except Exception:
    try:
        from managesheets import ncs_engine
    except Exception:
        import ncs_engine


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


# ---------------------------------------------------------------------------
# Base MVVM Infrastructure
# ---------------------------------------------------------------------------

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


# ---------------------------------------------------------------------------
# Collection Filter Tree Node
# ---------------------------------------------------------------------------

class CollectionFilterNode(ViewModelBase):
    """Left-pane hierarchy node: All Sheets -> Sheet Collection -> Discipline."""

    def __init__(self, name, node_type, tag=None, count=0, is_expanded=False, is_selected=False):
        ViewModelBase.__init__(self)
        self._name = _to_str(name)
        self._node_type = _to_str(node_type)
        self._tag = tag
        self._count = int(count or 0)
        self._is_expanded = bool(is_expanded)
        self._is_selected = bool(is_selected)
        self._children = _new_obs(CollectionFilterNode)

    @property
    def Name(self):
        return self._name

    @property
    def NodeType(self):
        return self._node_type

    @property
    def Tag(self):
        return self._tag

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
        self.OnPropertyChanged("ItemCount")
        self.OnPropertyChanged("DisplayCount")

    @property
    def ItemCount(self):
        return self._count

    @property
    def DisplayCount(self):
        return u"({})".format(self._count)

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
    def FontWeight(self):
        if self._node_type in (u"All", u"Collection"):
            return u"Bold"
        return u"Normal"

    @property
    def Children(self):
        return self._children


# ---------------------------------------------------------------------------
# Placed View Item
# ---------------------------------------------------------------------------

class PlacedViewItem(ViewModelBase):
    """Represents a placed Viewport or Schedule on a sheet for inspection and safe renaming."""

    def __init__(self, view_dict, on_change_callback=None, parent_sheet=None):
        ViewModelBase.__init__(self)
        data = view_dict or {}
        self._parent_sheet = parent_sheet
        self._on_change_callback = on_change_callback

        self._view_id_int = int(data.get("view_id_int", -1))
        self._detail_number = _to_str(data.get("detail_number", u"")).strip()
        self._view_type = _to_str(data.get("view_type", u""))
        self._level_name = _to_str(data.get("level_name", u""))
        self._scale_display = _to_str(data.get("scale_str", u"NTS")) or u"NTS"
        self._is_shared = bool(data.get("is_shared", False))
        if not self._is_shared and self._view_type in ncs_engine.SHARED_VIEW_TYPES:
            self._is_shared = True

        self._original_title = _to_str(data.get("title", u""))
        self._original_view_name = _to_str(data.get("name", u""))
        self._proposed_title = self._original_title
        self._proposed_view_name = self._original_view_name

        self._is_title_manual = False
        self._is_view_name_manual = False
        self._warning_text = u""
        self._suppress_recalc = False

        self._revert_command = RelayCommand(self.revert)

    @property
    def ViewIdInt(self):
        return self._view_id_int

    @property
    def DetailNumber(self):
        return self._detail_number

    @property
    def ViewType(self):
        return self._view_type

    @property
    def LevelName(self):
        return self._level_name

    @property
    def ScaleDisplay(self):
        return self._scale_display

    @property
    def IsSharedView(self):
        return self._is_shared

    @property
    def CanEditBrowserName(self):
        return not self._is_shared

    @property
    def BrowserNameTooltip(self):
        if self._is_shared:
            return u"Shared view ({}): browser name is locked to prevent cross-sheet collisions.".format(
                self._view_type or u"Shared"
            )
        return u"Unique browser name in the Project Browser"

    @property
    def OriginalTitle(self):
        return self._original_title

    @property
    def OriginalViewName(self):
        return self._original_view_name

    @property
    def ProposedTitle(self):
        return self._proposed_title

    @ProposedTitle.setter
    def ProposedTitle(self, value):
        val_str = _to_str(value)
        if val_str == self._proposed_title:
            return
        self._proposed_title = val_str
        if not self._suppress_recalc:
            self._is_title_manual = True
        self._notify_title_props()
        if not self._suppress_recalc and self._on_change_callback is not None:
            self._on_change_callback(self, is_revert=False)

    @property
    def ProposedViewName(self):
        return self._proposed_view_name

    @ProposedViewName.setter
    def ProposedViewName(self, value):
        if self._is_shared:
            return
        val_str = _to_str(value)
        if val_str == self._proposed_view_name:
            return
        self._proposed_view_name = val_str
        if not self._suppress_recalc:
            self._is_view_name_manual = True
        self._notify_view_name_props()
        if not self._suppress_recalc and self._on_change_callback is not None:
            self._on_change_callback(self, is_revert=False)

    @property
    def IsTitleManual(self):
        return self._is_title_manual

    @property
    def IsViewNameManual(self):
        return self._is_view_name_manual

    @property
    def HasTitleChange(self):
        return self._proposed_title != self._original_title

    @property
    def HasViewNameChange(self):
        if self._is_shared:
            return False
        return self._proposed_view_name.strip() != self._original_view_name.strip()

    @property
    def HasChange(self):
        return self.HasTitleChange or self.HasViewNameChange

    @property
    def StatusCode(self):
        if self._warning_text:
            return u"CONFLICT"
        if self.HasChange:
            return u"CHANGED"
        return u"OK"

    @property
    def WarningText(self):
        return self._warning_text

    @WarningText.setter
    def WarningText(self, value):
        val_str = _to_str(value)
        if val_str == self._warning_text:
            return
        self._warning_text = val_str
        self.OnPropertyChanged("WarningText")
        self.OnPropertyChanged("HasWarning")
        self.OnPropertyChanged("StatusCode")

    @property
    def HasWarning(self):
        return bool(self._warning_text)

    @property
    def RevertCommand(self):
        return self._revert_command

    def _notify_title_props(self):
        self.OnPropertyChanged("ProposedTitle")
        self.OnPropertyChanged("IsTitleManual")
        self.OnPropertyChanged("HasTitleChange")
        self.OnPropertyChanged("HasChange")
        self.OnPropertyChanged("StatusCode")

    def _notify_view_name_props(self):
        self.OnPropertyChanged("ProposedViewName")
        self.OnPropertyChanged("IsViewNameManual")
        self.OnPropertyChanged("HasViewNameChange")
        self.OnPropertyChanged("HasChange")
        self.OnPropertyChanged("StatusCode")

    def set_proposed_title_auto(self, val):
        val_str = _to_str(val)
        if val_str == self._proposed_title:
            return
        self._proposed_title = val_str
        self._notify_title_props()

    def set_proposed_view_name_auto(self, val):
        if self._is_shared:
            return
        val_str = _to_str(val)
        if val_str == self._proposed_view_name:
            return
        self._proposed_view_name = val_str
        self._notify_view_name_props()

    def reset_manual_flags(self):
        self._is_title_manual = False
        self._is_view_name_manual = False
        self.OnPropertyChanged("IsTitleManual")
        self.OnPropertyChanged("IsViewNameManual")

    def revert(self):
        prev_suppress = self._suppress_recalc
        self._suppress_recalc = True
        try:
            self._is_title_manual = False
            self._is_view_name_manual = False
            self._proposed_title = self._original_title
            self._proposed_view_name = self._original_view_name
            self._warning_text = u""
        finally:
            self._suppress_recalc = prev_suppress

        self._notify_title_props()
        self._notify_view_name_props()
        self.OnPropertyChanged("WarningText")
        self.OnPropertyChanged("HasWarning")
        if self._on_change_callback is not None:
            self._on_change_callback(self, is_revert=True)


# ---------------------------------------------------------------------------
# Sheet Alignment Row Item
# ---------------------------------------------------------------------------

class SheetAlignItem(ViewModelBase):
    """Represents one Revit ViewSheet in the NCS alignment workbench."""

    def __init__(
        self,
        sheet_dict,
        ordered_levels,
        name_order,
        case_mode,
        number_format,
        view_sync_mode,
        has_multi_collections=False,
        on_change_callback=None,
        on_open_callback=None,
        get_case_mode_callback=None,
    ):
        ViewModelBase.__init__(self)
        data = sheet_dict or {}
        self._on_change_callback = on_change_callback
        self._on_open_callback = on_open_callback
        self._get_case_mode_callback = get_case_mode_callback
        self._suppress_recalc = False

        self._element_id_int = int(data.get("sheet_id_int", -1))
        self._sheet_collection = _to_str(data.get("sheet_collection", u"Default")) or u"Default"
        self._original_number = _to_str(data.get("sheet_number", u""))
        self._original_name = _to_str(data.get("sheet_name", u""))
        self._is_placeholder = bool(data.get("is_placeholder", False))

        raw_views = data.get("views") or []
        self._views = _new_obs(PlacedViewItem)
        for v_dict in raw_views:
            self._views.Add(
                PlacedViewItem(
                    v_dict,
                    on_change_callback=self._on_child_view_changed,
                    parent_sheet=self,
                )
            )

        disc_code = ncs_engine.detect_discipline(self._original_number, self._original_name, raw_views)
        stype_code = ncs_engine.detect_sheet_type(self._original_number, self._original_name, raw_views)
        det_level, lvl_rank = ncs_engine.detect_level(self._original_name, raw_views, ordered_levels)
        _p, _t, orig_seq, orig_suf = ncs_engine.parse_sheet_number(self._original_number)

        self._detected_level = _to_str(det_level)
        self._level_rank = int(lvl_rank if lvl_rank is not None else 999)
        self._enlargement_suffix = _to_str(orig_suf).strip().upper()

        self._selected_discipline = ncs_engine.DISCIPLINE_CODE_TO_OPTION.get(
            disc_code, ncs_engine.DISCIPLINE_CODE_TO_OPTION["A"]
        )
        self._selected_sheet_type = ncs_engine.SHEET_TYPE_CODE_TO_OPTION.get(
            stype_code, ncs_engine.SHEET_TYPE_CODE_TO_OPTION["1"]
        )

        self._name_candidates = _new_obs(object)
        best_name, candidates = ncs_engine.build_name_candidates(
            self.DisciplineCode,
            self.SheetTypeCode,
            self._detected_level,
            self._original_name,
            self._views,
            name_order,
            case_mode,
        )
        for cand in candidates:
            self._name_candidates.Add(cand)

        self._proposed_name = best_name or self._original_name
        self._proposed_number = ncs_engine.format_sheet_number(
            self.DisciplineCode,
            self.SheetTypeCode,
            orig_seq if orig_seq > 0 else 1,
            self._enlargement_suffix,
            number_format,
        )

        self._is_number_manual = False
        self._is_name_manual = False
        self._is_checked = bool(self.HasAnyChange)

        self._status_code = u"CHANGED" if self.HasAnyChange else u"OK"
        self._status_text = u"Staged" if self.HasAnyChange else u"Aligned"
        self._validation_warning = u""
        self._warning_text = u""

        self._revert_command = RelayCommand(self.revert)
        self._open_in_revit_command = RelayCommand(self._execute_open_in_revit)
        self._use_view_name_command = RelayCommand(self._execute_use_view_name, self._can_use_view_name)

    @property
    def ElementIdInt(self):
        return self._element_id_int

    @property
    def SheetCollection(self):
        return self._sheet_collection

    @property
    def OriginalNumber(self):
        return self._original_number

    @property
    def OriginalName(self):
        return self._original_name

    @property
    def DetectedLevel(self):
        return self._detected_level

    @property
    def LevelRank(self):
        return self._level_rank

    @property
    def EnlargementSuffix(self):
        return self._enlargement_suffix

    @property
    def DisciplineOptions(self):
        return ncs_engine.DISCIPLINE_OPTIONS

    @property
    def SelectedDiscipline(self):
        return self._selected_discipline

    @SelectedDiscipline.setter
    def SelectedDiscipline(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_discipline:
            return
        self._selected_discipline = val_str
        self.OnPropertyChanged("SelectedDiscipline")
        self.OnPropertyChanged("DisciplineCode")
        self.OnPropertyChanged("DisciplineRank")
        if not self._suppress_recalc:
            if not self._is_checked:
                self._is_checked = True
                self.OnPropertyChanged("IsChecked")
            if self._on_change_callback is not None:
                self._on_change_callback(self, reason="discipline")

    @property
    def DisciplineCode(self):
        if self._selected_discipline in ncs_engine.DISCIPLINE_OPTION_TO_CODE:
            return ncs_engine.DISCIPLINE_OPTION_TO_CODE[self._selected_discipline]
        raw = _to_str(self._selected_discipline).split("-")[0].strip().upper()
        if raw in ncs_engine.DISCIPLINE_ORDER_INDEX:
            return raw
        return u"A"

    @property
    def DisciplineRank(self):
        return ncs_engine.DISCIPLINE_ORDER_INDEX.get(self.DisciplineCode, 999)

    @property
    def SheetTypeOptions(self):
        return ncs_engine.SHEET_TYPE_OPTIONS

    @property
    def SelectedSheetType(self):
        return self._selected_sheet_type

    @SelectedSheetType.setter
    def SelectedSheetType(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_sheet_type:
            return
        self._selected_sheet_type = val_str
        self.OnPropertyChanged("SelectedSheetType")
        self.OnPropertyChanged("SheetTypeCode")
        if not self._suppress_recalc:
            if not self._is_checked:
                self._is_checked = True
                self.OnPropertyChanged("IsChecked")
            if self._on_change_callback is not None:
                self._on_change_callback(self, reason="sheet_type")

    @property
    def SheetTypeCode(self):
        if self._selected_sheet_type in ncs_engine.SHEET_TYPE_OPTION_TO_CODE:
            return ncs_engine.SHEET_TYPE_OPTION_TO_CODE[self._selected_sheet_type]
        raw = _to_str(self._selected_sheet_type).strip()
        if raw and raw[0] in "0123456789":
            return raw[0]
        return u"1"

    @property
    def ProposedNumber(self):
        return self._proposed_number

    @ProposedNumber.setter
    def ProposedNumber(self, value):
        val_str = _to_str(value)
        if val_str == self._proposed_number:
            return
        self._proposed_number = val_str
        if not self._suppress_recalc:
            self._is_number_manual = True
            if not self._is_checked:
                self._is_checked = True
                self.OnPropertyChanged("IsChecked")
        self._notify_number_props()
        if not self._suppress_recalc and self._on_change_callback is not None:
            self._on_change_callback(self, reason="number")

    @property
    def ProposedName(self):
        return self._proposed_name

    @ProposedName.setter
    def ProposedName(self, value):
        val_str = _to_str(value)
        if val_str == self._proposed_name:
            return
        self._proposed_name = val_str
        if not self._suppress_recalc:
            self._is_name_manual = True
            if not self._is_checked:
                self._is_checked = True
                self.OnPropertyChanged("IsChecked")
        self._notify_name_props()
        if not self._suppress_recalc and self._on_change_callback is not None:
            self._on_change_callback(self, reason="name")

    @property
    def NameCandidates(self):
        return self._name_candidates

    @property
    def Views(self):
        return self._views

    @property
    def ViewsCountText(self):
        cnt = len(self._views)
        if cnt == 1:
            return u"1 view"
        return u"{} views".format(cnt)

    @property
    def PrimaryViewSummary(self):
        pv = ncs_engine.get_primary_view(self._views)
        if pv is None:
            return u"No placed views"
        raw = pv.OriginalTitle or pv.OriginalViewName or u"Untitled View"
        disp = ncs_engine.clean_view_title(raw) or raw
        extra = u""
        if len(self._views) > 1:
            extra = u" (+{})".format(len(self._views) - 1)
        return u"{} ({}){}".format(disp, pv.ScaleDisplay, extra)

    @property
    def HasViews(self):
        return len(self._views) > 0

    @property
    def HasMultiViews(self):
        return len(self._views) > 1

    @property
    def HasViewChanges(self):
        for v in self._views:
            if v.HasChange:
                return True
        return False

    @property
    def IsChecked(self):
        return self._is_checked

    @IsChecked.setter
    def IsChecked(self, value):
        bval = bool(value)
        if bval == self._is_checked:
            return
        self._is_checked = bval
        self.OnPropertyChanged("IsChecked")
        if not self._suppress_recalc and self._on_change_callback is not None:
            self._on_change_callback(self, reason="checked")

    @property
    def IsNumberManual(self):
        return self._is_number_manual

    @property
    def IsNameManual(self):
        return self._is_name_manual

    @property
    def HasNumberChange(self):
        return self._proposed_number.strip() != self._original_number.strip()

    @property
    def HasNameChange(self):
        return self._proposed_name.strip() != self._original_name.strip()

    @property
    def HasAnyChange(self):
        return self.HasNumberChange or self.HasNameChange or self.HasViewChanges

    @property
    def StatusCode(self):
        return self._status_code

    @StatusCode.setter
    def StatusCode(self, value):
        val_str = _to_str(value) or u"OK"
        if val_str == self._status_code:
            return
        self._status_code = val_str
        self.OnPropertyChanged("StatusCode")
        self.OnPropertyChanged("HasConflict")

    @property
    def StatusText(self):
        return self._status_text

    @StatusText.setter
    def StatusText(self, value):
        val_str = _to_str(value)
        if val_str == self._status_text:
            return
        self._status_text = val_str
        self.OnPropertyChanged("StatusText")

    @property
    def ValidationWarning(self):
        return self._validation_warning

    @ValidationWarning.setter
    def ValidationWarning(self, value):
        val_str = _to_str(value)
        if val_str == self._validation_warning:
            return
        self._validation_warning = val_str
        self.OnPropertyChanged("ValidationWarning")
        self.OnPropertyChanged("HasWarning")

    @property
    def WarningText(self):
        return self._warning_text

    @WarningText.setter
    def WarningText(self, value):
        val_str = _to_str(value)
        if val_str == self._warning_text:
            return
        self._warning_text = val_str
        self.OnPropertyChanged("WarningText")
        self.OnPropertyChanged("HasWarning")

    @property
    def HasWarning(self):
        return bool(self._validation_warning or self._warning_text)

    @property
    def HasConflict(self):
        return self._status_code == u"CONFLICT"

    @property
    def RevertCommand(self):
        return self._revert_command

    @property
    def OpenInRevitCommand(self):
        return self._open_in_revit_command

    @property
    def UseViewNameCommand(self):
        return self._use_view_name_command

    def _notify_number_props(self):
        self.OnPropertyChanged("ProposedNumber")
        self.OnPropertyChanged("IsNumberManual")
        self.OnPropertyChanged("HasNumberChange")
        self.OnPropertyChanged("HasAnyChange")

    def _notify_name_props(self):
        self.OnPropertyChanged("ProposedName")
        self.OnPropertyChanged("IsNameManual")
        self.OnPropertyChanged("HasNameChange")
        self.OnPropertyChanged("HasAnyChange")

    def _on_child_view_changed(self, view_item, is_revert=False):
        self.OnPropertyChanged("HasViewChanges")
        self.OnPropertyChanged("HasAnyChange")
        self.OnPropertyChanged("PrimaryViewSummary")
        if self._suppress_recalc:
            return
        if not is_revert and not self._is_checked:
            self._is_checked = True
            self.OnPropertyChanged("IsChecked")
        if self._on_change_callback is not None:
            self._on_change_callback(self, reason="view_revert" if is_revert else "view")

    def _can_use_view_name(self):
        return len(self._views) > 0

    def _execute_use_view_name(self):
        case_mode = u"Title"
        if self._get_case_mode_callback is not None:
            case_mode = self._get_case_mode_callback()
        self.use_primary_view_name(case_mode)

    def _execute_open_in_revit(self):
        if self._on_open_callback is not None:
            self._on_open_callback(self)

    def set_proposed_number_auto(self, val):
        val_str = _to_str(val)
        if val_str == self._proposed_number:
            return
        self._proposed_number = val_str
        self._notify_number_props()

    def set_proposed_name_auto(self, val):
        val_str = _to_str(val)
        if val_str == self._proposed_name:
            return
        self._proposed_name = val_str
        self._notify_name_props()

    def refresh_name_candidates(self, name_order, case_mode, preserve_manual=True):
        best_name, candidates = ncs_engine.build_name_candidates(
            self.DisciplineCode,
            self.SheetTypeCode,
            self._detected_level,
            self._original_name,
            self._views,
            name_order,
            case_mode,
        )
        self._name_candidates.Clear()
        for cand in candidates:
            self._name_candidates.Add(cand)
        self.OnPropertyChanged("NameCandidates")
        self.OnPropertyChanged("ProposedName")

        if not (preserve_manual and self._is_name_manual):
            self.set_proposed_name_auto(best_name or self._original_name)

    def use_primary_view_name(self, case_mode):
        pv = ncs_engine.get_primary_view(self._views)
        if pv is None:
            return
        raw = pv.ProposedTitle or pv.OriginalTitle or pv.OriginalViewName
        cleaned = ncs_engine.clean_view_title(raw) or raw
        if not cleaned:
            return
        formatted = ncs_engine.apply_casing(cleaned, case_mode)
        self.ProposedName = formatted

    def reset_manual_flags(self):
        self._is_number_manual = False
        self._is_name_manual = False
        for v in self._views:
            v.reset_manual_flags()
        self.OnPropertyChanged("IsNumberManual")
        self.OnPropertyChanged("IsNameManual")

    def revert(self, notify_parent=True):
        prev_suppress = self._suppress_recalc
        self._suppress_recalc = True
        try:
            self._is_number_manual = False
            self._is_name_manual = False
            self._proposed_number = self._original_number
            self._proposed_name = self._original_name
            for v in self._views:
                v_prev = v._suppress_recalc
                v._suppress_recalc = True
                try:
                    v._is_title_manual = False
                    v._is_view_name_manual = False
                    v._proposed_title = v._original_title
                    v._proposed_view_name = v._original_view_name
                    v._warning_text = u""
                finally:
                    v._suppress_recalc = v_prev
                v._notify_title_props()
                v._notify_view_name_props()
                v.OnPropertyChanged("WarningText")
                v.OnPropertyChanged("HasWarning")
            self._is_checked = False
            self._validation_warning = u""
            self._warning_text = u""
        finally:
            self._suppress_recalc = prev_suppress

        self._notify_number_props()
        self._notify_name_props()
        self.OnPropertyChanged("HasViewChanges")
        self.OnPropertyChanged("IsChecked")
        self.OnPropertyChanged("ValidationWarning")
        self.OnPropertyChanged("WarningText")
        self.OnPropertyChanged("HasWarning")
        if notify_parent and self._on_change_callback is not None:
            self._on_change_callback(self, reason="revert")

    def to_apply_op(self):
        view_ops = []
        for v in self._views:
            view_ops.append({
                "view_id_int": v.ViewIdInt,
                "is_shared": v.IsSharedView,
                "original_title": v.OriginalTitle,
                "target_title": v.ProposedTitle,
                "original_view_name": v.OriginalViewName,
                "target_view_name": v.ProposedViewName.strip(),
            })
        return {
            "sheet_id_int": self._element_id_int,
            "sheet_collection": self._sheet_collection,
            "target_number": self._proposed_number.strip(),
            "target_name": self._proposed_name.strip(),
            "discipline_option": self._selected_discipline,
            "sheet_series_option": self._selected_sheet_type,
            "content_group": u"",
            "view_ops": view_ops,
        }


# ---------------------------------------------------------------------------
# Main Window ViewModel
# ---------------------------------------------------------------------------

class ManageSheetsViewModel(ViewModelBase):
    """Top-level DataContext for Manage Sheets v5.0."""

    def __init__(
        self,
        on_filter_changed=None,
        on_prefs_changed=None,
        on_apply=None,
        on_reload=None,
        on_grab_selection=None,
        on_open_sheet=None,
        on_print_report=None,
        get_visible_sheets=None,
    ):
        ViewModelBase.__init__(self)
        self._on_filter_changed = on_filter_changed
        self._on_prefs_changed = on_prefs_changed
        self._on_apply = on_apply
        self._on_reload = on_reload
        self._on_grab_selection = on_grab_selection
        self._on_open_sheet = on_open_sheet
        self._on_print_report = on_print_report
        self._get_visible_sheets = get_visible_sheets

        self._doc_title = u""
        self._doc_key = ""
        self._ordered_levels = []
        self._all_project_view_names = []
        self._selected_revit_sheet_ids = set()
        self._has_multi_collections = False

        self._collection_tree = _new_obs(CollectionFilterNode)
        self._sheets = _new_obs(SheetAlignItem)
        self._selected_sheet = None

        self._scope_is_selection = False
        self._selected_number_format = ncs_engine.NUMBER_FORMAT_OPTIONS[0]
        self._auto_sequence_enabled = True
        self._selected_name_order = ncs_engine.NAME_ORDER_OPTIONS[0]
        self._selected_case_mode = ncs_engine.CASE_MODE_OPTIONS[0]
        self._selected_view_sync = ncs_engine.VIEW_SYNC_OPTIONS[0]

        self._search_text = u""
        self._show_changed_only = False

        self._status_message = u"Ready."
        self._has_conflicts = False
        self._staged_sheets_count = 0
        self._staged_views_count = 0
        self._is_busy = False
        self._document_stale_visible = False
        self._document_stale_message = u""
        self._dirty = False

        self._auto_align_command = RelayCommand(self.auto_align_all)
        self._revert_all_command = RelayCommand(self.revert_all)
        self._check_visible_command = RelayCommand(lambda: self.set_visible_checked(True))
        self._uncheck_visible_command = RelayCommand(lambda: self.set_visible_checked(False))
        self._reload_command = RelayCommand(self._execute_reload)
        self._grab_selection_command = RelayCommand(self._execute_grab_selection)
        self._apply_command = RelayCommand(self._execute_apply, lambda: self.CanApply)
        self._print_report_command = RelayCommand(self._execute_print_report)

    # --- Properties ---

    @property
    def WindowTitle(self):
        if self._doc_title:
            return u"Manage Sheets \u2014 {}".format(self._doc_title)
        return u"Manage Sheets \u2014 NCS Aligner"

    @property
    def ProjectTitleText(self):
        if self._doc_title:
            return u"Project: {}".format(self._doc_title)
        return u"No project open"

    @property
    def CollectionTree(self):
        return self._collection_tree

    @property
    def Sheets(self):
        return self._sheets

    @property
    def SelectedSheet(self):
        return self._selected_sheet

    @SelectedSheet.setter
    def SelectedSheet(self, value):
        if value is self._selected_sheet:
            return
        self._selected_sheet = value
        self.OnPropertyChanged("SelectedSheet")
        self.OnPropertyChanged("HasSelectedSheet")
        self.OnPropertyChanged("SelectedSheetHeader")
        self.OnPropertyChanged("ShowNoViewsHint")
        self.OnPropertyChanged("NoViewsHintText")

    @property
    def HasSelectedSheet(self):
        return self._selected_sheet is not None

    @property
    def ShowNoViewsHint(self):
        return (self._selected_sheet is None) or (not self._selected_sheet.HasViews)

    @property
    def NoViewsHintText(self):
        if self._selected_sheet is None:
            return u"Select a sheet above to inspect or rename placed views."
        return u"No placed views on the selected sheet."

    @property
    def SelectedSheetHeader(self):
        if self._selected_sheet is None:
            return u"Select a sheet above to see or rename its placed views"
        s = self._selected_sheet
        display_name = s.ProposedName or s.OriginalName
        return u"Placed views on {} \u2014 {} ({})".format(
            s.OriginalNumber or u"—",
            display_name or u"Untitled",
            s.ViewsCountText,
        )

    @property
    def ScopeIsSelection(self):
        return self._scope_is_selection

    @ScopeIsSelection.setter
    def ScopeIsSelection(self, value):
        bval = bool(value)
        if bval == self._scope_is_selection:
            return
        self._scope_is_selection = bval
        self.OnPropertyChanged("ScopeIsSelection")
        self.OnPropertyChanged("ScopeIsAll")
        if self._on_filter_changed is not None:
            self._on_filter_changed()

    @property
    def ScopeIsAll(self):
        return not self._scope_is_selection

    @ScopeIsAll.setter
    def ScopeIsAll(self, value):
        self.ScopeIsSelection = not bool(value)

    @property
    def SelectionScopeLabel(self):
        return u"Selection ({})".format(len(self._selected_revit_sheet_ids))

    @property
    def AllScopeLabel(self):
        return u"All sheets ({})".format(len(self._sheets))

    @property
    def HasRevitSelection(self):
        return len(self._selected_revit_sheet_ids) > 0

    @property
    def NumberFormatOptions(self):
        return ncs_engine.NUMBER_FORMAT_OPTIONS

    @property
    def SelectedNumberFormat(self):
        return self._selected_number_format

    @SelectedNumberFormat.setter
    def SelectedNumberFormat(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_number_format:
            return
        self._selected_number_format = val_str
        self.OnPropertyChanged("SelectedNumberFormat")
        self._on_rule_setting_changed(recompute_names=False)

    @property
    def AutoSequenceEnabled(self):
        return self._auto_sequence_enabled

    @AutoSequenceEnabled.setter
    def AutoSequenceEnabled(self, value):
        bval = bool(value)
        if bval == self._auto_sequence_enabled:
            return
        self._auto_sequence_enabled = bval
        self.OnPropertyChanged("AutoSequenceEnabled")
        self._on_rule_setting_changed(recompute_names=False)

    @property
    def NameOrderOptions(self):
        return ncs_engine.NAME_ORDER_OPTIONS

    @property
    def SelectedNameOrder(self):
        return self._selected_name_order

    @SelectedNameOrder.setter
    def SelectedNameOrder(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_name_order:
            return
        self._selected_name_order = val_str
        self.OnPropertyChanged("SelectedNameOrder")
        self._on_rule_setting_changed(recompute_names=True)

    @property
    def CaseModeOptions(self):
        return ncs_engine.CASE_MODE_OPTIONS

    @property
    def SelectedCaseMode(self):
        return self._selected_case_mode

    @SelectedCaseMode.setter
    def SelectedCaseMode(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_case_mode:
            return
        self._selected_case_mode = val_str
        self.OnPropertyChanged("SelectedCaseMode")
        self._on_rule_setting_changed(recompute_names=True)

    @property
    def ViewSyncOptions(self):
        return ncs_engine.VIEW_SYNC_OPTIONS

    @property
    def SelectedViewSync(self):
        return self._selected_view_sync

    @SelectedViewSync.setter
    def SelectedViewSync(self, value):
        val_str = _to_str(value)
        if not val_str or val_str == self._selected_view_sync:
            return
        self._selected_view_sync = val_str
        self.OnPropertyChanged("SelectedViewSync")
        self._on_rule_setting_changed(recompute_names=False)

    @property
    def SearchText(self):
        return self._search_text

    @SearchText.setter
    def SearchText(self, value):
        val_str = _to_str(value)
        if val_str == self._search_text:
            return
        self._search_text = val_str
        self.OnPropertyChanged("SearchText")
        if self._on_filter_changed is not None:
            self._on_filter_changed()

    @property
    def ShowChangedOnly(self):
        return self._show_changed_only

    @ShowChangedOnly.setter
    def ShowChangedOnly(self, value):
        bval = bool(value)
        if bval == self._show_changed_only:
            return
        self._show_changed_only = bval
        self.OnPropertyChanged("ShowChangedOnly")
        if self._on_filter_changed is not None:
            self._on_filter_changed()

    @property
    def SummaryText(self):
        total = len(self._sheets)
        checked_changed = self._checked_changed_count()
        conflict_count = 0
        for s in self._sheets:
            if s.HasConflict:
                conflict_count += 1
        return u"{} sheets \u00b7 {} staged \u00b7 {} views \u00b7 {} conflicts".format(
            total, checked_changed, self._staged_views_count, conflict_count
        )

    @property
    def StatusMessage(self):
        return self._status_message

    @StatusMessage.setter
    def StatusMessage(self, value):
        val_str = _to_str(value)
        if val_str == self._status_message:
            return
        self._status_message = val_str
        self.OnPropertyChanged("StatusMessage")

    @property
    def HasConflicts(self):
        return self._has_conflicts

    @property
    def CanApply(self):
        if self._is_busy or self._has_conflicts:
            return False
        return self._checked_changed_count() > 0

    @property
    def IsBusy(self):
        return self._is_busy

    @IsBusy.setter
    def IsBusy(self, value):
        bval = bool(value)
        if bval == self._is_busy:
            return
        self._is_busy = bval
        self.OnPropertyChanged("IsBusy")
        self.OnPropertyChanged("CanApply")
        self.OnPropertyChanged("ApplyButtonText")
        self._apply_command.RaiseCanExecuteChanged()

    @property
    def ApplyButtonText(self):
        if self._is_busy:
            return u"Applying..."
        cnt = self._checked_changed_count()
        if cnt > 0:
            return u"Apply to {} sheet{}".format(cnt, u"" if cnt == 1 else u"s")
        return u"Apply"

    @property
    def DocumentStaleVisible(self):
        return self._document_stale_visible

    @DocumentStaleVisible.setter
    def DocumentStaleVisible(self, value):
        bval = bool(value)
        if bval == self._document_stale_visible:
            return
        self._document_stale_visible = bval
        self.OnPropertyChanged("DocumentStaleVisible")

    @property
    def DocumentStaleMessage(self):
        return self._document_stale_message

    @DocumentStaleMessage.setter
    def DocumentStaleMessage(self, value):
        val_str = _to_str(value)
        if val_str == self._document_stale_message:
            return
        self._document_stale_message = val_str
        self.OnPropertyChanged("DocumentStaleMessage")

    @property
    def AutoAlignCommand(self):
        return self._auto_align_command

    @property
    def RevertAllCommand(self):
        return self._revert_all_command

    @property
    def CheckVisibleCommand(self):
        return self._check_visible_command

    @property
    def UncheckVisibleCommand(self):
        return self._uncheck_visible_command

    @property
    def ReloadCommand(self):
        return self._reload_command

    @property
    def GrabSelectionCommand(self):
        return self._grab_selection_command

    @property
    def ApplyCommand(self):
        return self._apply_command

    @property
    def PrintReportCommand(self):
        return self._print_report_command

    # --- State & Calculation Helpers ---

    @property
    def DocKey(self):
        return self._doc_key

    @property
    def SelectedRevitSheetIds(self):
        return self._selected_revit_sheet_ids

    def has_manual_edits(self):
        return self._dirty

    def apply_preferences(self, prefs):
        if not prefs:
            return
        fmt = prefs.get("number_format")
        if fmt in ncs_engine.NUMBER_FORMAT_OPTIONS:
            self._selected_number_format = fmt
        if "auto_sequence" in prefs and prefs["auto_sequence"] is not None:
            self._auto_sequence_enabled = bool(prefs["auto_sequence"])
        order = prefs.get("name_order")
        if order in ncs_engine.NAME_ORDER_OPTIONS:
            self._selected_name_order = order
        cmode = prefs.get("case_mode")
        if cmode in ncs_engine.CASE_MODE_OPTIONS:
            self._selected_case_mode = cmode
        vsync = prefs.get("view_sync")
        if vsync in ncs_engine.VIEW_SYNC_OPTIONS:
            self._selected_view_sync = vsync

        self.OnPropertyChanged("SelectedNumberFormat")
        self.OnPropertyChanged("AutoSequenceEnabled")
        self.OnPropertyChanged("SelectedNameOrder")
        self.OnPropertyChanged("SelectedCaseMode")
        self.OnPropertyChanged("SelectedViewSync")

    def export_preferences(self):
        return {
            "number_format": self._selected_number_format,
            "auto_sequence": bool(self._auto_sequence_enabled),
            "name_order": self._selected_name_order,
            "case_mode": self._selected_case_mode,
            "view_sync": self._selected_view_sync,
        }

    def _checked_changed_count(self):
        cnt = 0
        for s in self._sheets:
            if s.IsChecked and s.HasAnyChange:
                cnt += 1
        return cnt

    def _get_case_mode(self):
        return self._selected_case_mode

    def _on_rule_setting_changed(self, recompute_names=False):
        if self._on_prefs_changed is not None:
            self._on_prefs_changed(self.export_preferences())
        if recompute_names:
            for s in self._sheets:
                prev = s._suppress_recalc
                s._suppress_recalc = True
                try:
                    s.refresh_name_candidates(
                        self._selected_name_order,
                        self._selected_case_mode,
                        preserve_manual=True,
                    )
                finally:
                    s._suppress_recalc = prev
        self.recalculate_all(initial_load=False)
        if self._on_filter_changed is not None:
            self._on_filter_changed()

    def _on_sheet_changed(self, sheet_item, reason="edit"):
        self._dirty = (reason != "revert") and self._compute_dirty_state()
        if reason in ("discipline", "sheet_type"):
            prev = sheet_item._suppress_recalc
            sheet_item._suppress_recalc = True
            try:
                sheet_item.refresh_name_candidates(
                    self._selected_name_order,
                    self._selected_case_mode,
                    preserve_manual=True,
                )
            finally:
                sheet_item._suppress_recalc = prev
        if reason in ("discipline", "sheet_type", "number", "name", "checked", "revert"):
            self.recalculate_all(initial_load=False)
        else:
            self.revalidate()
        if reason in ("discipline", "sheet_type"):
            self.rebuild_collection_tree()
        if sheet_item is self._selected_sheet:
            self.OnPropertyChanged("SelectedSheetHeader")

    def _compute_dirty_state(self):
        for s in self._sheets:
            if s.IsNumberManual or s.IsNameManual:
                return True
            for v in s.Views:
                if v.IsTitleManual or v.IsViewNameManual:
                    return True
        return False

    def load_harvest_data(self, harvest_dict, preserve_scope=False):
        data = harvest_dict or {}
        self._doc_title = _to_str(data.get("doc_title", u""))
        self._doc_key = _to_str(data.get("doc_key", ""))
        self._ordered_levels = list(data.get("levels") or [])
        self._all_project_view_names = list(data.get("all_view_names") or [])
        self._selected_revit_sheet_ids = set(int(x) for x in (data.get("selected_sheet_ids") or []))

        raw_sheets = list(data.get("sheets") or [])
        coll_set = set(
            (_to_str(s.get("sheet_collection", u"Default")) or u"Default") for s in raw_sheets
        )
        self._has_multi_collections = len(coll_set) > 1

        items = []
        for s_dict in raw_sheets:
            item = SheetAlignItem(
                sheet_dict=s_dict,
                ordered_levels=self._ordered_levels,
                name_order=self._selected_name_order,
                case_mode=self._selected_case_mode,
                number_format=self._selected_number_format,
                view_sync_mode=self._selected_view_sync,
                has_multi_collections=self._has_multi_collections,
                on_change_callback=self._on_sheet_changed,
                on_open_callback=self._on_open_sheet,
                get_case_mode_callback=self._get_case_mode,
            )
            items.append(item)

        def _initial_sort_key(it):
            _p, _t, seq, suf = ncs_engine.parse_sheet_number(it.OriginalNumber)
            return (
                it.SheetCollection.lower(),
                it.DisciplineRank,
                it.SheetTypeCode,
                (it.LevelRank if it.SheetTypeCode in ("1", "4") else 999),
                seq,
                suf,
                it.OriginalNumber,
                it.ElementIdInt,
            )

        items.sort(key=_initial_sort_key)

        self._sheets.Clear()
        for it in items:
            self._sheets.Add(it)

        self.recalculate_all(initial_load=True)
        self.rebuild_collection_tree()

        if not preserve_scope:
            self._scope_is_selection = len(self._selected_revit_sheet_ids) > 0
        elif self._scope_is_selection and not self._selected_revit_sheet_ids:
            self._scope_is_selection = False

        self._dirty = False
        self.DocumentStaleVisible = False
        self.DocumentStaleMessage = u""
        self.SelectedSheet = self._sheets[0] if len(self._sheets) > 0 else None
        self.OnPropertyChanged("ShowNoViewsHint")
        self.OnPropertyChanged("NoViewsHintText")

        self.OnPropertyChanged("WindowTitle")
        self.OnPropertyChanged("ProjectTitleText")
        self.OnPropertyChanged("SelectionScopeLabel")
        self.OnPropertyChanged("AllScopeLabel")
        self.OnPropertyChanged("HasRevitSelection")
        self.OnPropertyChanged("ScopeIsSelection")
        self.OnPropertyChanged("ScopeIsAll")

        if self._on_filter_changed is not None:
            self._on_filter_changed()

        self.StatusMessage = u"Loaded {} sheets from Revit.".format(len(self._sheets))

    def update_revit_selection(self, selected_ids):
        self._selected_revit_sheet_ids = set(int(x) for x in (selected_ids or []))
        self.OnPropertyChanged("SelectionScopeLabel")
        self.OnPropertyChanged("HasRevitSelection")
        if len(self._selected_revit_sheet_ids) > 0:
            self.ScopeIsSelection = True
        else:
            self.ScopeIsSelection = False
        if self._on_filter_changed is not None:
            self._on_filter_changed()

    def recalculate_all(self, initial_load=False):
        sheet_list = list(self._sheets)
        if not sheet_list:
            self.revalidate()
            return

        # Suppress setter side-effects while engine assigns auto proposals
        for s in sheet_list:
            s._suppress_recalc = True
            for v in s.Views:
                v._suppress_recalc = True

        try:
            if initial_load:
                # During initial load, allow all sheets to participate in initial auto-numbering
                for s in sheet_list:
                    s._is_checked = True

            ncs_engine.resequence_sheets(
                sheet_list,
                self._selected_number_format,
                auto_sequence=self._auto_sequence_enabled,
            )

            for s in sheet_list:
                ncs_engine.compute_view_proposals(
                    s,
                    self._selected_view_sync,
                    self._selected_case_mode,
                    has_multi_collections=self._has_multi_collections,
                )

            if initial_load:
                for s in sheet_list:
                    s._is_checked = bool(s.HasAnyChange)
                    s.OnPropertyChanged("IsChecked")
        finally:
            for s in sheet_list:
                s._suppress_recalc = False
                for v in s.Views:
                    v._suppress_recalc = False

        self.revalidate()

    def revalidate(self):
        sheet_list = list(self._sheets)
        for s in sheet_list:
            s._suppress_recalc = True
            for v in s.Views:
                v._suppress_recalc = True

        try:
            has_conflicts, staged_sheets, staged_views = ncs_engine.validate_batch(
                sheet_list,
                self._all_project_view_names,
            )
        finally:
            for s in sheet_list:
                s._suppress_recalc = False
                for v in s.Views:
                    v._suppress_recalc = False

        self._has_conflicts = bool(has_conflicts)
        self._staged_sheets_count = int(staged_sheets)
        self._staged_views_count = int(staged_views)

        self.OnPropertyChanged("HasConflicts")
        self.OnPropertyChanged("SummaryText")
        self.OnPropertyChanged("CanApply")
        self.OnPropertyChanged("ApplyButtonText")
        self.OnPropertyChanged("SelectedSheetHeader")
        self._apply_command.RaiseCanExecuteChanged()

    def rebuild_collection_tree(self):
        all_count = len(self._sheets)
        root_node = CollectionFilterNode(
            name=u"All sheets",
            node_type=u"All",
            tag=None,
            count=all_count,
            is_expanded=True,
            is_selected=True,
        )

        by_coll = {}
        coll_order = []
        for s in self._sheets:
            cname = s.SheetCollection or u"Default"
            if cname not in by_coll:
                by_coll[cname] = {}
                coll_order.append(cname)
            dcode = s.DisciplineCode
            by_coll[cname][dcode] = by_coll[cname].get(dcode, 0) + 1

        coll_order.sort(key=lambda x: (x.lower() != u"default", x.lower()))

        for cname in coll_order:
            disc_counts = by_coll[cname]
            total_in_coll = sum(disc_counts.values())
            coll_node = CollectionFilterNode(
                name=cname,
                node_type=u"Collection",
                tag=cname,
                count=total_in_coll,
                is_expanded=True,
                is_selected=False,
            )
            sorted_discs = sorted(
                disc_counts.keys(),
                key=lambda d: (ncs_engine.DISCIPLINE_ORDER_INDEX.get(d, 999), d),
            )
            for dcode in sorted_discs:
                dname = ncs_engine.DISCIPLINE_CODE_TO_NAME.get(dcode, dcode)
                dlabel = u"{} - {}".format(dcode, dname)
                disc_node = CollectionFilterNode(
                    name=dlabel,
                    node_type=u"Discipline",
                    tag=(cname, dcode),
                    count=disc_counts[dcode],
                    is_expanded=False,
                    is_selected=False,
                )
                coll_node.Children.Add(disc_node)
            root_node.Children.Add(coll_node)

        self._collection_tree.Clear()
        self._collection_tree.Add(root_node)
        self.OnPropertyChanged("CollectionTree")

    def auto_align_all(self):
        for s in self._sheets:
            s._suppress_recalc = True
            try:
                s.reset_manual_flags()
                s.refresh_name_candidates(
                    self._selected_name_order,
                    self._selected_case_mode,
                    preserve_manual=False,
                )
                s._is_checked = True
            finally:
                s._suppress_recalc = False

        self.recalculate_all(initial_load=False)

        for s in self._sheets:
            s._suppress_recalc = True
            try:
                s._is_checked = bool(s.HasAnyChange)
            finally:
                s._suppress_recalc = False
            s.OnPropertyChanged("IsChecked")

        self.revalidate()
        self._dirty = False
        if self._on_filter_changed is not None:
            self._on_filter_changed()
        self.StatusMessage = u"Auto-aligned all sheets to NCS rules."

    def revert_all(self):
        for s in self._sheets:
            s.revert(notify_parent=False)
        self._dirty = False
        self.revalidate()
        if self._on_filter_changed is not None:
            self._on_filter_changed()
        self.StatusMessage = u"Reverted all staged changes to Revit baseline."

    def set_visible_checked(self, checked):
        target_items = None
        if self._get_visible_sheets is not None:
            target_items = self._get_visible_sheets()
        if target_items is None:
            target_items = list(self._sheets)

        bval = bool(checked)
        for s in target_items:
            s._suppress_recalc = True
            try:
                s._is_checked = bval
            finally:
                s._suppress_recalc = False
            s.OnPropertyChanged("IsChecked")

        self.recalculate_all(initial_load=False)
        self.StatusMessage = u"{} {} visible sheets.".format(
            u"Checked" if bval else u"Unchecked", len(target_items)
        )

    def get_staged_ops(self):
        ops = []
        for s in self._sheets:
            if s.IsChecked and s.HasAnyChange:
                ops.append(s.to_apply_op())
        return ops

    def build_markdown_report(self):
        lines = [
            u"# Manage Sheets \u2014 NCS Alignment Report",
            u"",
            u"**Project:** {}  ".format(self._doc_title or u"Untitled"),
            u"**Summary:** {}".format(self.SummaryText),
            u"",
            u"| Collection | Original # | Proposed # | Original Name | Proposed Name | Views | Status |",
            u"| :--- | :--- | :--- | :--- | :--- | :---: | :--- |",
        ]
        for s in self._sheets:
            if not s.HasAnyChange and not s.HasConflict:
                continue
            lines.append(
                u"| {} | {} | {} | {} | {} | {} | {} |".format(
                    s.SheetCollection,
                    s.OriginalNumber,
                    s.ProposedNumber,
                    s.OriginalName,
                    s.ProposedName,
                    len(s.Views),
                    s.ValidationWarning or s.StatusText,
                )
            )
        return u"\n".join(lines)

    def _execute_reload(self):
        if self._on_reload is not None:
            self._on_reload()

    def _execute_grab_selection(self):
        if self._on_grab_selection is not None:
            self._on_grab_selection()

    def _execute_apply(self):
        if self._on_apply is not None:
            self._on_apply()

    def _execute_print_report(self):
        if self._on_print_report is not None:
            self._on_print_report()
