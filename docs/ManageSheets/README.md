# Manage Sheets v5.0 — Project Documentation Hub

Welcome to the documentation for the **Manage Sheets v5.0** pyRevit extension (**NCS / AIA Deterministic Sheet Aligner**).  
The workbench is built as a modeless WPF (`ui.xaml`) application in IronPython 2.7 / CPython 3-compatible Python, targeting pyRevit 7.1+ and Autodesk Revit 2023–2026+.

## Purpose of this Repository Section
These specifications describe the implemented v5.0 architecture, deterministic NCS / AIA alignment rules, strict MVVM bindings, theming/color hygiene rules, and Revit API modeless transaction behavior so developers and agents can maintain or extend the tool safely.

## Architecture & Module Summary

| File | Role | Key Responsibilities |
| :--- | :--- | :--- |
| `ODI.extension/lib/managesheets/ncs_engine.py` | Pure-Python NCS Engine | Zero Revit API or WPF imports. Implements sheet number parsing (`parse_sheet_number`), discipline & type detection (`detect_discipline`, `detect_sheet_type`), level elevation matching (`detect_level`), ranked name candidate generation (`build_name_candidates`), elevation-ordered sequencing (`resequence_sheets`), multi-view-safe view sync (`compute_view_proposals`), and pre-flight validation (`validate_batch`). |
| `ODI.extension/lib/managesheets/revit_io.py` | Revit API Read/Write Boundary | Single-pass read-only `harvest_model`, `open_sheet_in_revit`, Revit 2023–2026 `ElementId` compatibility (`element_id_int`, `make_element_id`), Revit 2025+ `Sheet Collection` resolution (`get_sheet_collection_name`), and atomic two-phase `TransactionGroup` writes (`apply_changes`). |
| `ODI.extension/lib/managesheets/data_model.py` | Strict MVVM ViewModels | Zero Revit API imports and zero hardcoded hex colors. Defines `ViewModelBase`, `RelayCommand`, `CollectionFilterNode`, `PlacedViewItem`, `SheetAlignItem`, and `ManageSheetsViewModel`, including `_suppress_recalc` manual-lock preservation. |
| `ODI.extension/lib/managesheets/ui.xaml` | WPF View | Utility window on the shared UI kit (`odishared.ui`, `docs/UI_STANDARD.md` section 9), left-pane scope & `CollectionsTree`, virtualized `SheetsGrid` (`VirtualizationMode="Standard"`) grouped by `SheetCollection`, `ViewsGrid` for placed views, status text coloured by `StatusCode`, and a status bar. |
| `ODI.extension/lib/managesheets/panel.py` | Modeless WPF Controller | `ManageSheetsPanel` inheriting `forms.WPFWindow`. Manages `ICollectionView` grouping & non-destructive filtering, Light/Dark `apply_theme()` + `SystemColors` overrides, `events.execute_in_revit_context` dispatch, `script.get_output()` reporting, and config/bounds persistence. |
| `ODI.extension/ODI.tab/03_DOCUMENTATION.panel/Sheets.stack/Manage Sheets.pushbutton/script.py` | Pushbutton Entry Point | Single-instance modeless launch via `forms.activate_open_window("ODI_MANAGESHEETS_WINDOW")`, `script.set_envvar`, `events.handle("view-activated", "doc-closed")`, and `window.show(modal=False)`. |
| `ODI.extension/lib/managesheets/classification.py` & `classification.json` | Modifier Catalog | Loads `CLASSIFICATION_DICT` (with optional `%APPDATA%\OXYZEN_Digital\ManageSheets\classification.json` override) and provides `classify_sheet` fallback classification. |

## Specification Documents

| File | Description |
| :--- | :--- |
| [01_Product_Requirements.md](file:///c:/Users/radhi/OneDrive/03_PROFESSIONAL/OXYZEN%20Digital/Digital/GitHub/pyRevit-Extensions/docs/ManageSheets/01_Product_Requirements.md) | End-to-end v5.0 selection-first deterministic NCS / AIA workflow, permutation rules, multi-view-safe view sync, filtering, and validation. |
| [02_Architecture_and_DataModel.md](file:///c:/Users/radhi/OneDrive/03_PROFESSIONAL/OXYZEN%20Digital/Digital/GitHub/pyRevit-Extensions/docs/ManageSheets/02_Architecture_and_DataModel.md) | 6-module MVVM + pure-engine + Revit-IO architecture, ViewModel classes, `_suppress_recalc` lock preservation, XAML structure, theming, and color hygiene. |
| [03_Revit_Integration.md](file:///c:/Users/radhi/OneDrive/03_PROFESSIONAL/OXYZEN%20Digital/Digital/GitHub/pyRevit-Extensions/docs/ManageSheets/03_Revit_Integration.md) | pyRevit 7.1+ modeless lifecycle, single-pass `harvest_model`, Revit 2023–2026 API compatibility, and atomic two-phase `TransactionGroup` writes in `apply_changes`. |

## Developer Guidelines & Verification
- **Always read the existing specs before planning or implementing changes.**
- **Validate XAML bindings & repo AST/XML:** Run `python dev_tools/validate_bindings.py`.
- **Run the Manage Sheets v5.0 verification suite:** Run `python dev_tools/verify_managesheets.py` (verifies XML, IronPython 2.7 AST safety, control wiring, color hygiene, `ncs_engine.py`, `data_model.py`, and mocked `revit_io.apply_changes` swap/auto-park/rollback behavior).
- **Respect `AGENTS.md`:** Global WPF, MVVM, Sheet Collection grouping, and Semantic Brush Dictionary directives are defined in `.agents/AGENTS.md`.
