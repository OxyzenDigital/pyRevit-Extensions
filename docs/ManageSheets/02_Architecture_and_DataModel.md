# Manage Sheets v5.0 — Architecture & Data Model

## Pattern: 6-Module MVVM + Pure Engine + Revit-IO Boundary
Manage Sheets v5.0 enforces strict separation between pure NCS domain logic, Revit API I/O, reactive MVVM state, WPF layout, and modeless controller orchestration. All Python files are dual-compatible with IronPython 2.7 and CPython 3 (`# -*- coding: utf-8 -*-`, no f-strings, no Python 3 type annotations, explicit `object` base classes).

```text
script.py (pyRevit pushbutton entry: single-instance modeless window + events)
   └── panel.py (ManageSheetsPanel: WPF controller, ICollectionView, theming, Revit dispatch)
          ├── ui.xaml (Pure WPF View: WindowChrome, CollectionsTree, SheetsGrid, ViewsGrid)
          ├── data_model.py (Strict MVVM ViewModels: ManageSheetsViewModel, SheetAlignItem, PlacedViewItem)
          │      └── ncs_engine.py (Pure Python NCS/AIA engine: zero Revit/WPF imports)
          │             └── classification.py / classification.json (Modifier catalog)
          └── revit_io.py (Revit API boundary: harvest_model, open_sheet_in_revit, apply_changes)
```

---

## Module Breakdown

### 1. Pure NCS Engine (`ncs_engine.py` + `classification.py` / `classification.json`)
- **Zero Revit API or WPF imports:** Executable directly in standard CPython 3 for unit testing.
- **`classification.py`:** Loads `classification.json` (preferring `%APPDATA%\OXYZEN_Digital\ManageSheets\classification.json` if present, otherwise bundled `classification.json`) into `CLASSIFICATION_DICT`, `DRAWING_TYPES`, `SHEET_TYPE_SYNONYMS`, `NAMING_SCHEMES`, and exposes `classify_sheet`.
- **`ncs_engine.py` Core Functions:**
  - `get_modifiers_for(disc_code, sheet_type)` — builds and queries `_MODIFIER_CATALOG` merged with `_ARCH_1_PRIORITY`, `_ARCH_4_SEED`, and `_DEFAULT_MODIFIERS_BY_TYPE`.
  - `parse_sheet_number(sheet_number)` — extracts `(prefix, type_digit, seq_int, suffix)` across NCS, Compact, Type-Dash, and legacy formats.
  - `clean_view_title(raw_name)` & `normalize_tokens(text)` — strips backend sheet/detail prefixes & suffixes and expands architectural abbreviations (`_ABBREV_EXPANSIONS`).
  - `detect_discipline(...)`, `detect_sheet_type(...)`, `detect_level(...)` — deterministic detection pipeline.
  - `build_name_candidates(...)` & `apply_casing(text, case_mode)` — ranks modifier + level permutations while preserving `_PRESERVE_ACRONYMS` in `Title` mode.
  - `format_sheet_number(...)` & `resequence_sheets(...)` — formats numbers and sequences unlocked sheets per `(SheetCollection, DisciplineCode, SheetTypeCode)` by modifier rank and `LevelRank`.
  - `compute_view_proposals(...)` — applies `VIEW_SYNC_OPTIONS` safely across single-view, multi-view, and `IsSharedView` items.
  - `validate_batch(sheet_items, all_project_view_names)` — returns `(has_conflicts, staged_sheets_count, staged_views_count)` and populates `StatusCode`, `StatusText`, `ValidationWarning`, and `WarningText`.

### 2. Revit I/O Boundary (`revit_io.py`)
- Isolates all `Autodesk.Revit.DB` imports with graceful non-Revit fallbacks so `revit_io.apply_changes` can be unit-tested with mocks in CPython.
- Exposes `harvest_model(doc, uidoc)`, `open_sheet_in_revit(uidoc, doc, sheet_id_int)`, `apply_changes(doc, staged_sheet_ops)`, `get_sheet_collection_name(doc, sheet)`, `element_id_int(eid)`, `make_element_id(int_val)`, and `format_revit_scale(scale_int)`.

### 3. ViewModel Layer (`data_model.py`)
Zero Revit API imports and zero hardcoded hex colors. Implements `INotifyPropertyChanged` and `ICommand` with CPython fallbacks when `clr` is absent:
- **`ViewModelBase` & `RelayCommand`:** Base observable class (`OnPropertyChanged`) and command wrapper (`CanExecute`, `Execute`, `RaiseCanExecuteChanged`).
- **`CollectionFilterNode`:** Tree hierarchy node (`NodeType` = `"All"`, `"Collection"`, or `"Discipline"`), `Name`, `Tag`, `Count` / `ItemCount` / `DisplayCount`, `IsExpanded`, `IsSelected`, `FontWeight`, and `Children`.
- **`PlacedViewItem`:** Represents one placed `Viewport` or `ScheduleSheetInstance` on a sheet:
  - Read-only metadata: `ViewIdInt`, `DetailNumber`, `ViewType`, `LevelName`, `ScaleDisplay`, `IsSharedView`, `CanEditBrowserName`, `BrowserNameTooltip`, `OriginalTitle`, `OriginalViewName`.
  - Editable proposals: `ProposedTitle`, `ProposedViewName` (setter no-ops when `IsSharedView` is True).
  - State & commands: `IsTitleManual`, `IsViewNameManual`, `HasTitleChange`, `HasViewNameChange`, `HasChange`, `StatusCode` (`"OK"`, `"CHANGED"`, `"CONFLICT"`), `WarningText`, `HasWarning`, `RevertCommand`.
- **`SheetAlignItem`:** Represents one `ViewSheet` row in `SheetsGrid`:
  - Identity & baseline: `ElementIdInt`, `SheetCollection`, `OriginalNumber`, `OriginalName`, `DetectedLevel`, `LevelRank`, `EnlargementSuffix`.
  - Classification & proposals: `DisciplineOptions`, `SelectedDiscipline`, `DisciplineCode`, `DisciplineRank`, `SheetTypeOptions`, `SelectedSheetType`, `SheetTypeCode`, `ProposedNumber`, `ProposedName`, `NameCandidates`.
  - Placed views summary: `Views` (`ObservableCollection[PlacedViewItem]`), `ViewsCountText`, `PrimaryViewSummary`, `HasViews`, `HasMultiViews`, `HasViewChanges`.
  - Staging & validation: `IsChecked`, `IsNumberManual`, `IsNameManual`, `HasNumberChange`, `HasNameChange`, `HasAnyChange`, `StatusCode`, `StatusText`, `ValidationWarning`, `WarningText`, `HasWarning`, `HasConflict`.
  - Commands & serialization: `RevertCommand`, `OpenInRevitCommand`, `UseViewNameCommand`, `to_apply_op()`.
- **`ManageSheetsViewModel`:** Root `DataContext`:
  - Collections & selection: `CollectionTree`, `Sheets`, `SelectedSheet`, `HasSelectedSheet`, `SelectedSheetHeader`, `ShowNoViewsHint`, `NoViewsHintText`.
  - Scope & rules: `ScopeIsSelection`, `ScopeIsAll`, `SelectionScopeLabel`, `AllScopeLabel`, `HasRevitSelection`, `NumberFormatOptions`, `SelectedNumberFormat`, `AutoSequenceEnabled`, `NameOrderOptions`, `SelectedNameOrder`, `CaseModeOptions`, `SelectedCaseMode`, `ViewSyncOptions`, `SelectedViewSync`.
  - Filter & status: `SearchText`, `ShowChangedOnly`, `SummaryText`, `StatusMessage`, `HasConflicts`, `CanApply`, `IsBusy`, `ApplyButtonText`, `DocumentStaleVisible`, `DocumentStaleMessage`, `DocKey`, `SelectedRevitSheetIds`.
  - Commands: `AutoAlignCommand`, `RevertAllCommand`, `CheckVisibleCommand`, `UncheckVisibleCommand`, `ReloadCommand`, `GrabSelectionCommand`, `ApplyCommand`, `PrintReportCommand`.

#### `_suppress_recalc` Manual-Lock Preservation
Both `SheetAlignItem` and `PlacedViewItem` use an internal `_suppress_recalc` flag to distinguish user edits from engine recalculations:
1. When a user edits `ProposedNumber`, `ProposedName`, `ProposedTitle`, or `ProposedViewName` through XAML two-way bindings, `_suppress_recalc` is `False`: the setter flips the corresponding manual flag (`IsNumberManual`, `IsNameManual`, `IsTitleManual`, or `IsViewNameManual`) to `True`, auto-checks `IsChecked = True` on the sheet, marks `_dirty`, and invokes `_on_sheet_changed`.
2. When `ManageSheetsViewModel.recalculate_all`, `revalidate`, `auto_align_all`, `refresh_name_candidates`, `revert`, or `set_visible_checked` updates values programmatically, it sets `_suppress_recalc = True` inside a `try/finally` block and writes via `set_proposed_number_auto`, `set_proposed_name_auto`, `set_proposed_title_auto`, and `set_proposed_view_name_auto`.
3. Consequently, changing global rules (`SelectedNumberFormat`, `AutoSequenceEnabled`, `SelectedNameOrder`, `SelectedCaseMode`, `SelectedViewSync`) recalculates all unlocked cells while preserving manual locks until the user clicks **Auto-Align** (`reset_manual_flags`) or **Revert** (`revert`).

---

### 4. View (`ui.xaml`)
- **Custom Borderless Window:** `WindowStyle="None"` with `<WindowChrome CaptionHeight="34" ResizeBorderThickness="6" GlassFrameThickness="1" CornerRadius="0" UseAeroCaptionButtons="False"/>` and custom title bar buttons (`Btn_Minimize`, `Btn_Maximize`, `Btn_Close`, `RootBorder`).
- **Rule Bar & Stale Banner:** `WrapPanel` hosting `NumberFormatOptions`, `AutoSequenceEnabled`, `NameOrderOptions`, `CaseModeOptions`, `ViewSyncOptions`, `SearchText`, `ShowChangedOnly`, and batch action buttons (`Auto-Align`, `Revert All`, `Check Visible`, `Uncheck Visible`), followed by a collapsible `DocumentStaleVisible` warning banner.
- **Split-Pane Workspace:**
  - **Left Pane:** Scope radio buttons (`ScopeIsSelection` / `ScopeIsAll`), `Grab Current Selection`, and `CollectionsTree` (`HierarchicalDataTemplate` binding `Children`, `Name`, `DisplayCount`, `FontWeight`, `IsExpanded`, `IsSelected`).
  - **Right Pane Top (`SheetsGrid`):** Virtualized `DataGrid` (`EnableRowVirtualization="True"`, `EnableColumnVirtualization="True"`, `VirtualizingPanel.IsVirtualizing="True"`, `VirtualizingPanel.IsVirtualizingWhenGrouping="True"`, `VirtualizingPanel.VirtualizationMode="Standard"`, `ScrollViewer.CanContentScroll="True"`) with `<DataGrid.GroupStyle>` displaying `Collection: {Name} ({ItemCount})`. The `Proposed Name` column uses `<ComboBox IsEditable="True" ItemsSource="{Binding NameCandidates}" Text="{Binding ProposedName, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"/>` per the `AGENTS.md` ComboBox dark-mode rule.
  - **Right Pane Bottom (`ViewsGrid`):** Bound to `SelectedSheet.Views` (`DataContext="{Binding SelectedSheet}"`), displaying `DetailNumber`, `ViewType`, `LevelName`, `ScaleDisplay`, `OriginalTitle`/`OriginalViewName`, `ProposedTitle`, `ProposedViewName` (disabled when `CanEditBrowserName` is False), status pill (`StatusCode`), and `Revert`. Empty/unselected state renders `NoViewsHintText` via `ShowNoViewsHint`.
- **Semantic `StatusCode` Triggers:** `StatusBadgeBorderStyle` and `StatusBadgeTextStyle` bind to `StatusCode`:
  - `"OK"` (default): `SuccessBrush` / `SuccessTextBrush`
  - `"CHANGED"`: `UpdateBrush` / `UpdateTextBrush`
  - `"CONFLICT"`: `ErrorBrush` / `ErrorTextBrush`

---

### 5. Controller (`panel.py`) & Entry Point (`script.py`)
- **`ICollectionView` Filtering & Grouping (`_setup_collection_view`):** Wraps `self.vm.Sheets` via `CollectionViewSource.GetDefaultView`, adds `PropertyGroupDescription("SheetCollection")`, and attaches `System.Predicate[object](self._filter_sheet_predicate)` combining scope, `CollectionsTree` node (`All` / `Collection` / `Discipline`), `ShowChangedOnly`, and `SearchText`.
- **Light/Dark Theming (`apply_theme`):** Detects `UIThemeManager.CurrentTheme == UITheme.Dark` and populates all `AGENTS.md` semantic brushes (`WindowBrush`, `ToolbarBrush`, `ControlBrush`, `FooterBrush`, `AltRowBrush`, `TextBrush`, `TextLightBrush`, `BorderBrush`, `ButtonBrush`, `HoverBrush`, `AccentBrush`, `OnAccentTextBrush`, `SelectionBrush`, `SelectionBorderBrush`, `SelectionTextBrush`, `InactiveSelectionBrush`, `Card*`, `Success*`, `Update*`, `Error*`), plus `SystemColors.HighlightBrushKey`, `SystemColors.HighlightTextBrushKey`, `SystemColors.InactiveSelectionHighlightBrushKey`, and `SystemColors.InactiveSelectionHighlightTextBrushKey` to prevent unreadable inactive DataGrid selections in Dark mode.

---

## Verification & Color Hygiene Rules
To prevent silent WPF binding regressions, IronPython syntax errors, and dark-mode contrast failures, the repository enforces:
1. **Color Hygiene:**
   - Zero `#hex` color literals in `ui.xaml` after `</Window.Resources>` (all component styles/layouts must use `{DynamicResource ...}`).
   - Zero `Foreground="White"` literals in `ui.xaml` after `</Window.Resources>`.
   - Zero `#hex` color literals anywhere in `data_model.py`.
2. **Binding & AST Validation (`dev_tools/validate_bindings.py`):**
   - Parses all `.xaml` and `.py` files across `ODI.extension`.
   - Verifies every `{Binding ...}` path in `ui.xaml` maps to an explicit `@property` in `data_model.py` (or WPF built-in whitelist).
3. **Full v5.0 Verification Suite (`dev_tools/verify_managesheets.py`):**
   - Validates XML, AST + IronPython 2.7 safety (rejects `JoinedStr` f-strings, `AnnAssign`, and function type annotations), absence of removed v4.x files (`grid_override.xaml`, `modifier_settings.xaml`, `naming_settings.xaml`, `temp_target.txt`, `reconciliation.py`, `project_settings.py`), required/wired WPF controls (`VirtualizationMode="Standard"`, `NoViewsHintText`/`ShowNoViewsHint`), color hygiene, deep `ncs_engine.py` unit tests, ViewModel state/lock tests, and mocked `revit_io.apply_changes` swap/auto-park/rollback tests.
