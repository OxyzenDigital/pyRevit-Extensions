# Changelog - Quantity & Measures

## [v2.0.0] - 2026-12-02
### Added & Changed
- **Modeless Architecture & Revit Event Sync:**
  - Converted to a modeless WPF window hosted in `ODI.extension/lib/quantifymeasure/` with single-instance guard (`activate_open_window`) and `ExternalEvent` API marshaling (`execute_in_revit_context`).
  - Added live selection tracking (Revit 2023+) with Selection Lock toggle and automatic `view-activated` / `doc-closed` context synchronization.
- **Theming & Dark Mode:**
  - Added full Light & Dark theme support implementing the `AGENTS.md` Semantic Brush Dictionary, `SystemColors` injection for DataGrid selection states, live Revit `ThemeChanged` sync, and a manual `Auto / Light / Dark` theme toggle.
- **UI & Workflow Enhancements:**
  - Reorganized UI with 5 KPI summary cards (`Elements`, `Length`, `Area`, `Volume`, `Estimate`), `By Measurement` / `By Category` grouping selector, and real-time search filter.
  - Enhanced DataGrid with `Level` and `Calculated Qty` columns plus multi-row subtotals.
  - Added category-aware Material Preset selector, Auto-Color Types, and clipboard `Copy Value` / `Copy Summary` actions.

## [v1.0.1] - 2025-02-04
### Changed
- **Refactoring:**
  - Standardized script metadata headers (`__title__`, `__doc__`, `__author__`, `__context__`) for consistency.
  - Cleaned up imports.

## [v0.3] - 2025-02-04
### Added
- **Calculation Engine:** Implemented modular calculation logic.
  - Added Wall Material Calculator (CMU, Brick) based on Area.
  - Added `Calculated Qty` column to the data grid.
- **Settings UI:** Added a dedicated configuration window for calculation parameters.
  - Settings are persisted in `calculation_settings.json`.
- **Isolation Tool:** Added Isolate/Unisolate button to focus on specific elements/groups.
- **Workflow:**
  - Added support for pre-selected elements on startup.
  - "Scan View" now clears current selection for a fresh start.

## [v0.2] - 2025-02-04
### Added
- **Export to CSV:** Added functionality to export quantified data to CSV.
  - Supports exporting checked items or currently selected node.
  - Generates hierarchical filenames based on selection (e.g., `Width-Doors-Single_Flush`).
- **Unit Handling:** Improved unit conversion and label display.
  - Added support for Revit 2022+ `ForgeTypeId`.
  - Implemented fallback parsing for older versions.
  - Ensures correct unit labels (SF, CF, ft, m, etc.) are displayed.

### Changed
- **Code Structure:** Refactored code into modular files (`revit_utils.py`, `data_model.py`) for better maintainability.
- **UI Logic:**
  - Fixed checkbox recursion to correctly select/deselect child nodes.
  - Updated button states (Visualize, Export) to react to checkbox changes.
  - Improved Dark Theme detection and resource application.