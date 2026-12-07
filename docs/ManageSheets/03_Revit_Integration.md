# Manage Sheets v5.0 — Revit Integration & Execution API

## pyRevit 7.1+ Modeless Lifecycle
Manage Sheets v5.0 runs as a single-instance modeless WPF window (`window.show(modal=False)`) that remains open alongside Revit and synchronizes safely with Revit's single-threaded API context.

### 1. Single-Instance Launch (`script.py`)
- Calls `forms.activate_open_window("ODI_MANAGESHEETS_WINDOW")` (`ENVVAR_KEY = "ODI_MANAGESHEETS_WINDOW"`). If the window is already open, it is brought to focus and the command exits without spawning a duplicate instance.
- Otherwise:
  1. Instantiates `ManageSheetsPanel()`.
  2. Registers the live window instance via `script.set_envvar("ODI_MANAGESHEETS_WINDOW", window)`.
  3. Subscribes to Revit context events via `events.handle("view-activated", "doc-closed")(window.on_revit_context_changed)`.
  4. Displays the window non-modally via `window.show(modal=False)`.

### 2. Thread-Safe Revit API Execution & UI Dispatch (`panel.py`)
- **`_run_in_revit(fn)`:** Checks `getattr(HOST_APP, "has_api_context", False)`. When already inside a Revit API event/command context, executes `fn()` directly; when invoked from a modeless WPF button click outside API context, marshals `fn` into Revit via `events.execute_in_revit_context(fn)`.
- **`_dispatch_ui(fn)`:** Marshals callbacks from Revit's thread back to the WPF dispatcher thread (`Dispatcher.CheckAccess()` / `Dispatcher.BeginInvoke(System.Action(fn))`), guarded by `self._closing`.
- **`script.get_output()` Capture:** Captured at startup in `ManageSheetsPanel.__init__` (`self._output = script.get_output()`) so `on_print_report` can call `self._output.print_md(md)` cleanly from the modeless session.
- **Preferences & Window Bounds:** Preferences (`number_format`, `auto_sequence`, `name_order`, `case_mode`, `view_sync`) are persisted via `script.get_config("ODI_ManageSheets")` / `script.save_config()`. Window size and screen coordinates are restored/saved via `script.restore_window_position(self, "ODI_ManageSheets")` and `script.save_window_position(self, "ODI_ManageSheets")`.

### 3. Document Context Tracking & Clean Teardown
- **`on_revit_context_changed` (`view-activated`, `doc-closed`):** Computes `_compute_doc_key(doc.Title, doc.PathName)` and compares it to `self.vm.DocKey`:
  - If `doc is None`, shows the stale banner (`DocumentStaleVisible = True`).
  - If the active document changed and the user has **no** manual edits (`not self.vm.has_manual_edits()`), reloads automatically (`load_from_revit(preserve_scope=False)`).
  - If manual edits exist, keeps the workbench intact and displays `DocumentStaleMessage` prompting the user to click **Reload** before applying.
  - `on_apply` re-verifies `live_key == expected_doc_key` inside the Revit context worker before starting any `TransactionGroup`.
- **`on_window_closed`:** Marks `_closing = True`, unregisters handlers scoped to `self._exec_id` (`EXEC_PARAMS.exec_id`) using `events.unregister_exec_handlers(self._exec_id)` when `has_api_context` is True or `events.delayed_unregister_exec_handlers(self._exec_id)` when outside API context (falling back to `events.stop_events()`), saves preferences and window position, and clears `script.set_envvar("ODI_MANAGESHEETS_WINDOW", None)`.

---

## Single-Pass Read-Only `harvest_model` (`revit_io.py`)
`harvest_model(doc, uidoc=None)` gathers all project metadata in 5 flat `FilteredElementCollector` passes with zero nested collectors and returns plain Python dicts/lists:
1. **`Level` pass:** Collects `Id`, `Name`, and `Elevation`, sorting ascending by `(Elevation, Name)` to build `levels` (`ordered_levels`).
2. **`Viewport` pass:** Indexes viewports by `SheetId` (`view_id_int`, `BuiltInParameter.VIEWPORT_DETAIL_NUMBER`).
3. **`ScheduleSheetInstance` pass:** Indexes placed schedules by `OwnerViewId` -> `ScheduleId`, skipping `IsTitleblockRevisionSchedule`.
4. **`View` pass:** Collects all non-template, non-`DrawingSheet` views with `name`, `title` (`BuiltInParameter.VIEW_DESCRIPTION`), `view_type`, `level_name` (`GenLevel`), `scale_int` / `scale_str` (`format_revit_scale`), and `is_shared` (`ViewType in SHARED_VIEW_TYPES`).
5. **`ViewSheet` pass:** Collects `SheetNumber`, `Name`, `SheetCollection`, `IsPlaceholder`, and joins placed views from `Viewport`s, `ScheduleSheetInstance`s, plus a `sh.GetAllPlacedViews()` fallback for any remaining placed view IDs.
6. **Selection pass:** Filters `uidoc.Selection.GetElementIds()` against `sheet_id_set` to produce `selected_sheet_ids`.

### Cross-Version Revit API Safety (Revit 2023–2026+)
- **`ElementId` Integer Conversion:** `element_id_int(eid)` checks `hasattr(eid, "Value")` (Revit 2024+ `Int64`) before `hasattr(eid, "IntegerValue")` (Revit <= 2023). `make_element_id(int_val)` uses `ElementId(System.Int64(iv))` when `hasattr(ElementId, "Value")`, falling back to `ElementId(iv)`.
- **Revit 2025+ `Sheet Collection` Lookup (`get_sheet_collection_name`):** Checks `ParameterTypeId.SheetCollection` via `sheet.GetParameter(ParameterTypeId.SheetCollection)` first and dereferences the collection element's `Name`; falls back to `sheet.LookupParameter("Sheet Collection")` / `" Sheet Collection"` (supporting both `StorageType.ElementId` and string parameters), defaulting to `"Default"`.

---

## Atomic Two-Phase `TransactionGroup` in `apply_changes`
`apply_changes(doc, staged_sheet_ops)` executes all staged updates inside a single `TransactionGroup(doc, "Manage Sheets - NCS Alignment")` using two sequential `Transaction` phases so sheet number swaps, view name swaps, and blocking native sheets never cause mid-batch uniqueness exceptions. On any exception, `tg.RollBack()` restores the model cleanly; on success, `tg.Assimilate()` merges both phases into a single Undo entry.

### Phase 1: `Transaction(doc, "Park Sheet & View Names")`
1. **Auto-Park Blocking Unselected Native Sheets:** If a staged `target_number` collides with an unselected native sheet in the **same** `SheetCollection`, `apply_changes` renames the blocking native sheet to `{old}_OLD_{id}` (appending `_2`, `_3`, ... if already taken) and logs it in `result["auto_parked"]`.
2. **Park Renaming Batch Sheets:** Staged sheets whose `target_number != live_num` are temporarily parked to `ZZ~{id}` (breaking swap cycles such as `A-101 <-> A-102`).
3. **Park Colliding Non-Shared Views:** Non-shared views (`not is_shared`) whose target name collides with `live_view_names_lower` or whose current name is targeted by another view in the batch are temporarily parked to `ZZ~V{id}`.

### Phase 2: `Transaction(doc, "Apply NCS Sheet & View Names")`
1. **Sheet Number & Name Writes:** Assigns final `sh_elem.SheetNumber = target_number` and `sh_elem.Name = target_name`.
2. **Optional Existing Parameter Updates (No Forced Injection):** `_set_existing_sheet_param` updates `"Discipline"`, `"Sheet Series"`, and `"Content Group"` **only** if the parameter already exists on the `ViewSheet`, is not `IsReadOnly`, and has `StorageType.String`. Manage Sheets v5.0 never injects shared parameters into the project.
3. **View Title & Browser Name Writes:**
   - Updates `BuiltInParameter.VIEW_DESCRIPTION` (`Title on Sheet`) whenever `target_title != original_title`.
   - Updates `View.Name` (`target_view_name`) **only** when `not is_shared` (`ViewType` not in `SHARED_VIEW_TYPES`), keeping `Legend`, `Schedule`, `PanelSchedule`, and `ColumnSchedule` browser names untouched.
