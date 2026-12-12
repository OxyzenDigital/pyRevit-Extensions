# Manage Sheets v5.0 — Product Requirements & Workflow

## Overview
**Manage Sheets v5.0** is a zero-setup, modeless **NCS / AIA Deterministic Sheet Aligner** for Autodesk Revit. It inspects the active Revit project's `ViewSheet`s, placed `Viewport`s, `ScheduleSheetInstance`s, and `Level`s, computes deterministic National CAD Standard (NCS / AIA) sheet numbers, sheet names, and optional view sync proposals, validates all staged changes against Revit uniqueness rules, and writes approved updates atomically.

## Working Method & Philosophy
1. **Zero-Setup Modeless Launch:** Clicking **Manage Sheets** opens a single-instance modeless WPF window (`window.show(modal=False)`) immediately—with **no** modal blocking, **no** forced shared-parameter injection dialogs, and **no** required external setup files.
2. **Revit as the Read-Only Baseline:** At launch and on **Reload**, `revit_io.harvest_model` reads Levels, Views, Viewports, Schedules, Sheets, and the active `UIDocument` selection in a single read pass. The live Revit model is never modified during interactive editing.
3. **Selection-First Scope:**
   - If sheets are selected in Revit at launch (`HasRevitSelection`), the workbench defaults to **Selection** scope (`ScopeIsSelection = True`, labeled `SelectionScopeLabel` = `"Selection (N)"`). Otherwise it defaults to **All Sheets** (`ScopeIsAll = True`, labeled `AllScopeLabel` = `"All Sheets (N)"`).
   - Users can switch scopes at any time, click **Use current selection** (`GrabSelectionCommand`) mid-session to pull the latest Revit selection without restarting, or click **Open** (`OpenInRevitCommand`) on any row to activate that sheet in Revit (`uidoc.ActiveView = sheet`).
4. **Deterministic Rules + Manual Override Locks:** Global rule controls recompute proposals across all unlocked rows while preserving any cell the user manually edited (`IsNumberManual`, `IsNameManual`, `IsTitleManual`, `IsViewNameManual`).
5. **Sheet Collection Hierarchy:** Per Revit rules and `AGENTS.md`, sheets are always grouped and validated per `SheetCollection` (`SheetAlignItem.SheetCollection`). Duplicate sheet numbers are permitted across different collections and rejected within the same collection.

---

## End-to-End User Workflow

### 1. Deterministic Lookup & Permutation Model
For every harvested sheet, `ncs_engine` deterministically resolves:
- **Discipline (`DisciplineOptions` / `SelectedDiscipline` / `DisciplineCode`):** 35 standard NCS discipline codes from `NCS_DISCIPLINES` (`CS - Cover Sheet`, `G - General`, `A - Architectural`, `AD - Arch Demolition`, `S - Structural`, `M - Mechanical`, `E - Electrical`, `P - Plumbing`, `F - Fire Protection`, etc.), detected from the existing sheet number prefix first and falling back to `classification.classify_sheet`.
- **Sheet Type `0–9` (`SheetTypeOptions` / `SelectedSheetType` / `SheetTypeCode`):** `0 - General`, `1 - Plans`, `2 - Elevations`, `3 - Sections`, `4 - Large Scale`, `5 - Details`, `6 - Schedules`, `7 - User Defined 7`, `8 - User Defined 8`, `9 - 3D Views`, detected from cover/general keywords (`0`), enlarged/callout keywords (`4`), primary view `ViewType`, parsed type digit, or keyword fallback.
- **Level Elevation Rank (`DetectedLevel`, `LevelRank`):** `Level` elements are sorted by ascending `Elevation`. `detect_level` matches the primary non-shared view's `GenLevel` first, then falls back to normalized sheet/view title token matching. `is_level_scoped_modifier` suppresses redundant level appending on non-level-scoped modifiers (e.g., Roof, Site, Foundation, Overall).
- **Number Formatting (`NumberFormatOptions` / `SelectedNumberFormat`):**
  - `NCS (A-101 / AD101)` — hyphen for 1-letter discipline codes (`A-101`), compact for 2+ letters (`AD107`, `CS001`).
  - `Compact (A101 / AD101)` — no hyphen (`A101`, `AD107`).
  - `Type-Dash (A1-01)` — hyphen between type digit and sequence (`A1-01`, `AD1-07`).
  - `Hyphen All (A-101 / AD-101)` — hyphen after all discipline codes (`A-101`, `AD-107`, `CS-001`).
- **Elevation-Ordered Auto-Sequencing (`AutoSequenceEnabled`):** When **Sequence numbers** is checked, `resequence_sheets` groups sheets by `(SheetCollection, DisciplineCode, SheetTypeCode)` and sorts unlocked sheets by `(mod_rank, LevelRank, orig_seq, enl_suf, ElementIdInt)`. Unchecked sheets' `OriginalNumber`s and `IsNumberManual` locked `ProposedNumber`s are reserved so auto-assigned numbers skip them. Overall plans and enlarged sibling plans on the same `LevelRank` (e.g., `A-101` and `A-101A`) share the same sequence number.
- **Name Order & Casing (`NameOrderOptions`, `CaseModeOptions`):**
  - `NameOrderOptions`: `Modifier - Level`, `Level - Modifier`, `Primary View Title`, `Keep Current Name`.
  - `CaseModeOptions`: `UPPER`, `Title` (preserving `_PRESERVE_ACRONYMS` such as `RCP`, `HVAC`, `ADA`, `TAS`, `BIM`, `3D`, `MEP`, `NW`, `NE`, `SW`, `SE`, `CCTV`, `IT`, `AV`, `ID`, `AOR`), `Keep`.
- **Ranked `NameCandidates` Editable ComboBox:** `build_name_candidates` scores modifiers from `classification.CLASSIFICATION_DICT` (plus `_ARCH_1_PRIORITY`, `_ARCH_4_SEED`, and `_DEFAULT_MODIFIERS_BY_TYPE`) using abbreviation expansion (`normalize_tokens`), current/view title token overlap, and `ViewType` boosts (e.g., `CeilingPlan` boosts Ceiling/RCP). The ranked permutations populate `NameCandidates` in an editable `ComboBox` (`IsEditable="True"`), allowing instant selection or custom typing. Users can also click **Use view title as sheet name** (`UseViewNameCommand`) in the placed views header.

### 2. Multi-View-Safe View Sync
The **View titles** rule (`ViewSyncOptions` / `SelectedViewSync`) controls how placed views in `ViewsGrid` are proposed:
- **`Title on Sheet (Single-View)`** *(default)*: Updates `BuiltInParameter.VIEW_DESCRIPTION` (`ProposedTitle`) to match the cased sheet name **only** when the sheet contains exactly one non-shared view (`len(non_shared_views) == 1`). Multi-view sheets (such as detail or elevation sheets) retain each viewport's individual `OriginalTitle`.
- **`Title + Unique Browser Name`**: Applies single-view `Title on Sheet` sync and computes a unique Project Browser `View.Name` (`ProposedViewName`) formatted as `{SheetNum}-{DetailNum} {Title}` (or `{COLL_PREFIX}-{SheetNum}-{DetailNum} {Title}` when `has_multi_collections` is True), stripping `ILLEGAL_REVIT_CHARS_RE` and appending ` (2)`, ` (3)` if needed.
- **`Unique Browser Name Only`**: Computes unique `ProposedViewName` values while keeping `OriginalTitle` intact.
- **`Don't Rename Views`**: Keeps all `ProposedTitle` and `ProposedViewName` values at baseline unless manually edited.
- **Shared View Protection (`IsSharedView`):** Views with `ViewType` in `SHARED_VIEW_TYPES` (`Legend`, `Schedule`, `PanelSchedule`, `ColumnSchedule`) are flagged `IsSharedView = True` (`CanEditBrowserName = False`). Their browser name `TextBox` is disabled with a protective tooltip (`BrowserNameTooltip`), and `compute_view_proposals`, `validate_batch`, and `apply_changes` never rename shared views across sheets.

### 3. Non-Destructive Filtering & Pre-Flight Validation
- **Non-Destructive Filtering:** Selecting nodes in `CollectionsTree` (`All Sheets` -> `SheetCollection` -> `Discipline`), typing in **Search** (`SearchText`), toggling **Changed only** (`ShowChangedOnly`), or switching **Selection / All sheets** filters the `ICollectionView` (`_sheets_view`) without altering the underlying `Sheets` collection or baseline values.
- **Toolbar Batch Controls:** **Align all** resets manual locks and realigns all sheets to current rules; **Revert all** restores all staged sheet and view changes; **Select all** / **Select none** toggle `IsChecked` only on currently visible rows; **Print report** prints a Markdown alignment table (`build_markdown_report`) to the pyRevit output window.
- **Pre-Flight Conflict Checking (`validate_batch`):** Runs automatically on every edit or rule change across all checked sheets, detecting:
  - Empty sheet numbers, empty sheet names, empty view names, or `ILLEGAL_REVIT_CHARS_RE` (`\ : { } [ ] | ; < > ? ~`).
  - Duplicate `ProposedNumber` within the same `SheetCollection`.
  - Collisions with an **unchecked** sheet's `OriginalNumber` in the same `SheetCollection`.
  - Duplicate staged `ProposedViewName` values across the batch, or collisions with existing project `View.Name`s (allowing case-only self-renames and names vacated by other renaming views in the batch).
  - Any conflict sets `StatusCode = "CONFLICT"` (`StatusText = "Conflict"`), displays details on `ValidationWarning` / `WarningText` tooltips, and disables **Apply** (`CanApply = False`).

### 4. Apply to Revit & Stale-Document Protection
- When `CanApply` is `True`, clicking **Apply** (`ApplyButtonText` = `"Apply to N sheets"`) dispatches `revit_io.apply_changes` inside an atomic two-phase `TransactionGroup`.
- Unselected native sheets in the same `SheetCollection` that block a target number are auto-parked (`{old}_OLD_{id}`), and swap cycles are broken via temporary `ZZ~{id}` / `ZZ~V{id}` parking before Phase 2 commits final names and numbers.
- If the user switches Revit documents while the modeless window has manual edits (`has_manual_edits()`), a warning banner (`DocumentStaleVisible` / `DocumentStaleMessage`) prompts the user to **Reload** before applying; `on_apply` also verifies `DocKey` before writing.
