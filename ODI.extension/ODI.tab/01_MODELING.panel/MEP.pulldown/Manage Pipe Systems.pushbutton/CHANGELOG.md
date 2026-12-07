# Changelog - Manage Pipe Systems

## [v2.0.0] - 2026-12-02
### Added / Changed
- **Modeless Architecture & Revit Context Sync:**
  - Converted to a modeless WPF window backed by `ODI.extension/lib/pipesystems/`.
  - Added single-instance window guard (`activate_open_window`) and `ExternalEvent` API marshaling (`execute_in_revit_context`).
  - Added live selection & active view scopes with Selection Lock, plus `view-activated`/`doc-closed` context sync.
- **Theming & Appearance:**
  - Full Light & Dark theme support via the `AGENTS.md` Semantic Brush Dictionary, `SystemColors` injection, live Revit `ThemeChanged` sync, and an `Auto / Light / Dark` toggle.
- **UI & Workflow Enhancements:**
  - Reorganized UI with 4 KPI summary cards (`Fixture Units`, `Length`, `Volume`, `Systems / Items`).
  - Added `Split Only` & real-time `Search` filters and split-island status pills.
  - Added `Dim Others` & `Isolate` visualization modes, inline system rename bar, multi-network cycled colorization, `Disconnect & Gap`, and `Write to Parameter`.

## [v1.0] - 2025-02-04
### Changed
- **Refactoring:**
  - Standardized script metadata headers.
  - Cleaned up imports.