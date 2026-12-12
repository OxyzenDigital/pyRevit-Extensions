# Auto Dimension Assistant — Design

Status: **first version built** (2026-12-09): the *Auto Dimension* button opens it (shift-click: the quick
picker). See "What is built" at the end. Builds on the rulebook in `01_Rules.md` and the current engine in
`ODI.extension/lib/autodim/`.

The assistant is a **modeless window**. It snapshots the active plan into a lightweight drawing, shows what this
plan type must dimension, what is already covered and what is missing, and previews the strings live. **Apply**
writes everything, the dimensions and the parameter edits, as **one undo**.

---

## 1. What it does, in order

1. **Snapshot** the view: walls, openings, grids, rooms, items, tags, existing dimensions, title block and crop.
2. **Profile**: pick the plan type (from *ODI Dim Rules*, the view, or the user) and load its requirements table (§4).
3. **Coverage**: for each required item, is it located in both directions by an existing dimension (hand-placed
   ones count), or in an enlarged view that covers it?
4. **Plan**: the strings for what is missing, plus moves and corrections for existing dimensions that drifted.
5. **Preview** it all on the canvas; the user adjusts with checkboxes, settings and clicks on the canvas.
6. **Apply** in one transaction, or **Verify only** (report, place nothing).

## 2. Window

| Area | Contents |
|---|---|
| **Left: what** | Checkbox tree by group: Exterior (strings 1-3, N/S/E/W), Grids (chain, overall), Interior (partitions, CLEAR, callout datum), Elements by category, Notes (CLEAR, EQ, ±, VIF). Each row shows coverage: covered / missing counts. |
| **Left: how** | Plan type / preset; dimension type; reference (core, finish, center); datum (auto corner, grid, picked wall); tier override; first offset, string spacing, min squeeze; rounding. **Verify only** switch. |
| **Center: canvas** | Backdrop (§3) with the planned strings in color per rule, existing dimensions grey, title block / crop limit red dashed, moved tags as ghosts with arrows, grid ends that will extend. Pan and zoom. |
| **Right: coverage and issues** | Missing items (**To fix**: not located; **To look at**: one way; **Note**: located only in another view), under the headline "2 to fix. 1 to look at.", drifted dimensions, strings past the title block, stuck tags, core-face fallbacks. Click to zoom; **Dimension it** per row. |
| **Bottom** | Refresh, Discard edits, Apply, Apply selected. Pending-edit count. "Out of date" banner when the model changed. |

**Look and words** (`docs/UI_STANDARD.md`): the window and Manage Annotations take their look from
`odishared.ui.theme.apply` (no brushes or styles of their own in `assistant.xaml`), and the status words, marks and
colours from `odishared.ui.severity`: ok / warn / bad / far are Met / To look at / To fix / Note in the list, the
headline, the legend and the markers on the canvas. The canvas keeps its own `PALETTE` for everything else. The
shift-click quick run writes its result to pyRevit's output window, not a dialog; dialogs are left only for
confirmations (save the view's rules, copy dimensions from other views) and errors that stop the tool.

### Canvas actions

| Action | Effect (pending until Apply) |
|---|---|
| Drag | Pan (plain drag always pans) |
| Click a planned string; Ctrl+click adds to the selection | Select it; the status bar says what it measures to |
| Delete | Take the selected strings out of this run, or put them back; Esc clears the selection |
| Ctrl+drag a box | Select the strings wholly inside it; **Apply selected** places only them |
| Drag a selected string across its line | Move its offset; Apply places it there |
| Click a wall corner (where two walls meet) | *ODI Dim Datum* on both walls, then replan |
| Right-click a wall | *ODI Dim Datum* on / off |
| Click a room | Toggle *ODI Dim Clear*; the CLEAR dimension appears in the preview |
| Click a required item's marker | Select it in Revit; the strings that locate it are highlighted (none: pick its row, **Dimension it**) |
| Click a dotted alternative | Add it / take it away |
| Hover a string | Its rule, values and what it measures to, by name ("Grid A", "Basic Wall: Interior 5\"") |

**Buttons:** *Verify only* places nothing: it says what the view's dimensions locate, and which of them are copies,
typed over, off the plan's line or shorter than the plan's string. *Dimension it* (a picked row on the right) places
that item's missing directions. *Reconcile existing* (with Apply, section 5). *Apply selected*. *Raster underlay*
(Show list; off by default, decided 2026-12-11): the view exported as an image once, under the drawing; it needs the
crop on.

**Settings tab** (decided 2026-12-11): every setting the rule set uses, in groups (Strings, Walls, Grids, Sheet, Tags
and text), with `odishared.ui.form`. A change replans the preview at once. *Save preset...* keeps the settings, the
rules on per discipline and the window's choices (theme, underlay, count other views) under a name, in the project
(Extensible Storage on Project Information, `presets_io`); the saved preset is the one in use, by the window and by
the shift-click quick run. *Take out* removes one. Both are their own undo step.

**Out of date:** a change to the model by anything other than this window (Revit's DocumentChanged) puts up an "Out of
date" banner; Apply then asks first. **Closing** with edits not applied asks first.

## 3. Backdrop: purpose of the view

Three layers:

- **Base (muted)**: walls, rooms, fixtures in grey. Optional raster underlay from an image export of the view.
- **Emphasis (every plan)**: extreme edges / outside-to-outside extents (heavy); grid relationships (on-grid tick,
  off-grid offset shown); circulation (corridors, exits, stairs, door swings as a band); major openings in the
  perimeter and inside (storefronts, overhead doors, openings in rated walls).
- **Purpose (colored)**: what this plan type exists to locate.

| Plan type | Purpose layer |
|---|---|
| **Roof** | Roof edges outside to outside (each roof's outline drawn); crickets; parapet / coping width; roof drains, overflows, scuppers; curbs, RTUs, vents, skylights, walk pads, roof piping; roof hatch and ladder. Not ridges or valleys (decided 2026-12-11) |
| **Floor (arch)** | Partitions, openings, CLEAR rooms, stairs, shafts |
| **RCP** | Lights, diffusers, ceiling grid origin, soffits, height changes |
| **Plumbing floor** | Floor sinks, floor drains, cleanouts, fixtures, interceptors, chases |
| **Mechanical / Electrical** | Equipment edges, panels, roof units, working clearances |
| **Structural** | Off-grid columns, footings, wall faces, slab edges and openings |
| **Enlarged (restroom, kitchen)** | The unit's items (ODI Unit ID), fixture centers, clearances |

### Finding roof items

| Item | Source |
|---|---|
| Edges, ridges, hips, valleys | Roof geometry edges, sorted by type (footprint edges, sloped edges) |
| Slope arrows / slopes | Roof sketch slope arrows; defined slopes on footprint edges |
| Crickets, slope changes on flat roofs | Separate roof elements, or shape-edit points and crease lines |
| Drains, overflows, scuppers | Plumbing fixtures / pipe accessories by ODI Item Key (`roof_drain`, `overflow_drain`, `scupper`) |
| Curbs, RTUs, vents, hatch | Category + ODI Item Key (`curb`, `rtu`, `vent`, `roof_hatch`) |
| Glass roof grid | Curtain grid lines of the sloped glazing |

Anything on the roof the tool cannot classify is listed as **unclassified on the roof**, not guessed.

## 4. Requirements per plan type (settings)

One table per plan type; ships with ODI defaults, editable per project, saved as a preset. *ODI Dim Rules* can name
a preset.

Columns: **item** (category and / or ODI Item Key) · **measured to** (center, edge, face, line) · **from** (datum,
grid, core face, roof edge) · **directions** (1 or 2) · **required / optional** · **tiers** · **note**.

**To fill in together** — starting rows:

### Roof

| Item | Measured to | From | Dir | Req |
|---|---|---|---|---|
| Roof edge, outside to outside | Edge | Edge | 2 | Required |
| Roof drain | Center | Grid | 2 | Required |
| Overflow drain / scupper | Center | Grid, along the parapet | 1 | Required |
| Curb / RTU | Edge | Grid | 2 | Required |
| Vent / penetration | Center | Grid | 2 | Required |
| Roof hatch | Edge | Grid | 2 | Required |
| Ridge / valley / slope change | Line | Roof edge | 1 | Optional |
| Cricket | Edges | Curb / roof edge | 2 | Optional |
| Glass roof grid | Grid lines | Roof edge | 2 | Optional |

### Plumbing floor

| Item | Measured to | From | Dir | Req |
|---|---|---|---|---|
| Floor sink (`floor_sink`) | Center | Grid or core face | 2 | Required |
| Floor drain | Center | Grid or core face | 2 | Required |
| Cleanout | Center | Grid | 2 | Required |
| Grease interceptor | Edge | Grid | 2 | Required |
| Fixtures | Center | Core face / datum | 2 | Required (enlarged), optional (plan) |

### Architectural floor

| Item | Measured to | From | Dir | Req |
|---|---|---|---|---|
| Partitions | Core face toward datum | Corner datum / grid | 1 | Required |
| CLEAR rooms | Finish to finish | — | 1-2 | Required |
| Openings in partitions | Jamb or center | Nearest wall face | 1 | Optional |
| Stairs, shafts | Edge | Datum / grid | 2 | Required |

(RCP, mechanical, electrical, structural, enlarged: to be filled in.)

## 4a. Which discipline an element belongs to

Categories decide most of it, but not all:

| Case | How it is decided |
|---|---|
| Discipline categories (plumbing fixtures, lighting, structural columns, doors, ...) | The category, as a **default** |
| Shared categories: Generic Model, Specialty Equipment, Furniture, Casework, Food Service, Medical, Columns, Entourage | Nothing until told: **ODI Discipline** on the element, **ODI Family Discipline** in the family, or an **ODI Item Key** only one discipline asks for (`floor_sink` → Plumbing) |
| A category used across disciplines (a water heater in Mechanical Equipment) | Its key or name can claim it for another discipline's row (`WATER HEATER` → plumbing plans); until it is marked it also counts on mechanical plans |
| Marked | **ODI Discipline** (element) wins over **ODI Family Discipline** (family), which wins over the category |

Shared-category elements with no discipline are not counted; Dimension Check lists them as **not sure** (with a
guess from the name when it looks like something the view asks for) and asks **once per family**: written into the
family as ODI Family Discipline (every placement, every project the family goes to), or on the elements (in-place
families always). Elements the view range hides are not on the drawing and are not asked for.

## 4b. Elevations and sections

The same check runs in elevations and sections: everything is read in the view's own plane (right, up). Levels and
grids as the view shows them are the datum lines; an item on a level or grid line is located that way.

| View | Rows (starting set) |
|---|---|
| Elevation / section, Architectural | Doors and windows: location along the face and heights; toilet accessories and grab bars: mounting heights |
| Elevation / section, Plumbing | Fixture mounting heights |
| Elevation / section, Electrical | Device mounting heights (optional) |

A row with one direction means **height only** in elevations and sections (mounting heights). Besides the rows, each
discipline gives the heights in 01_Rules.md section 6f (ceilings, parapet, shelves against the reach range, light
clearance, top of steel, bearing, equipment, wall jogs).

**Add string** works here too (decided 2026-12-11): click levels, grids, walls and items, then Done. A level makes
it a height string (levels, an item's bottom, a wall's top); else a grid makes it a string across (grids, the left
sides). It is drawn at once and placed with the others by *Place* (`elev.hand_string`).

## 5. Existing dimensions: reconcile, don't replace

Each existing dimension is matched to the plan by what it references.

| Finding | Action |
|---|---|
| Matches a planned string, in place | Leave it |
| Right references, wrong place (off the stack, uneven gaps, crossing a tag) | **Move / align** to its rank position |
| A chain missing a reference now needed | **Correct**: recreate in place, same type and text overrides, with the new reference (Revit cannot add references to an existing dimension); report the old Id |
| References gone / segment lost | Flag; offer a rebuild in place |
| Hand-placed, not matching anything | Leave it; it still counts toward coverage |

**Decided 2026-12-11:** reconcile may touch **any** dimension in the view, hand-placed ones too, when *Reconcile
existing* is ticked. It runs in the Apply transaction (one undo) and the notes list every change. What it does
(`planner.reconcile`, `revit_io.do_reconcile`):

| Finding | Action |
|---|---|
| A planned string's references, within 1/4" on paper of its line | Kept |
| A planned string's references on another line | Moved onto the planned line; the string is not placed again |
| All its references and more in one planned string | Taken out; the fuller string replaces it |
| The same references on the same line as an earlier one | Taken out (a copy) |
| A segment with a length typed over its value (12'-6") | The typed text cleared (EQ, VARIES and "4 @ 6'-0\"" kept) |

*Verify only* lists the same findings without changing anything.

## 6. Undo and modeless

A modeless window cannot hold one undo open across a session: every write must finish inside the call that makes
it. So canvas edits apply **in the preview at once** and are **pending**; **Apply** writes the pending parameter
edits and all dimension work in **one transaction** = one undo. **Discard** drops pending edits; closing with edits
pending asks first. Snapshot and Apply run through an `ExternalEvent` (the pattern the ADA Restroom modeless window
uses). `DocumentChanged` / `ViewActivated` mark the preview out of date.

## 7. Engine changes this needs

- Split `app.dimension_view` into `snapshot(doc, view)` → plain objects; `plan(snapshot, settings)` (pure, runs in
  the window on every change); `apply(doc, view, plan)`.
- A `Settings` object per run replaces the fixed RuleSet values; the RuleSet becomes the default preset.
- New pure modules: `coverage.py` (required items × existing dims → covered / missing per direction) and
  `reconcile.py` (match, move, correct).
- Canvas drawing with `DrawingVisual` / `StreamGeometry`; model → canvas transform with Y flipped and crop rotation.
- Text bands from the dimension type's text size × scale, so the preview matches Revit.

## 8. Build order

1. Snapshot / plan / apply split + **coverage checker** — **built** as the *Dimension Check* button (plans,
   elevations, sections; discipline marking; dimension the missing center items).
2. Requirement tables per plan type: roof, plumbing floor, arch floor first.
3. The modeless window: backdrop, checkbox tree, live preview, pending edits, Apply — **built** (section 10).
4. Reconcile: move, de-duplicate, correct, rebuild — **built** (section 5).
5. Roof plans: edges, parapet, crickets, drains, curbs, equipment, hatch, ladder, pads — **built**. Ridges and
   valleys are not dimensioned (decided 2026-12-11); curtain grids of glass roofs are not read yet.

## 9. Locating each object from its nearest datum (direction)

The rule behind every string, applied one object at a time:

1. Pick the object of concern (a wall run, an opening, a piece of equipment, a fixture).
2. Locate it from the **nearest datum of a higher rank**. The ranks are: grid, exterior core face or the corner datum, structural or marked
   wall, partition, item. Because a datum is always of a higher rank, the chain is a tree. It never loops and never stacks more than
   two or three links from a grid, which keeps tolerance from accumulating.
3. Group the locators that share a datum and a direction into one **chain string** on a shared line, so they read
   as a set rather than as scattered single dimensions.
4. Place strings in lanes clear of the drawing (the existing path and title-block logic).

Exterior strings work this way now: main strings within reach, short strings from the walls a deep run meets.
Equipment and items locate to the nearest grid. Interior partition strings start at the exterior wall each one meets before its first partition. CLEAR already measures within its own room.

## 10. What is built (first version)

| Part | State |
|---|---|
| Modeless window (`lib/autodim/assistant.py`, `assistant.xaml`), light / dark theme, position remembered | Built |
| Snapshot: plan the strings inside a transaction that is **rolled back**, so the preview writes nothing (`assist_io.snapshot`) | Built, tested in Revit 2027 |
| Backdrop layers (`scene.py`): walls (exterior heavy, structural, datum), rooms (circulation tinted, CLEAR marked), openings (major ones emphasised), outside-to-outside extent, grids with bubbles, existing dimensions, title block / annotation crop limit, model crop | Built |
| Planned strings in colour per rule kind, with ticks at each reference; values on demand; hover shows rule and values | Built |
| Rule checkboxes with planned counts; discipline switch; layer toggles; legend | Built |
| Click a string: leave it out (pending). Click a room: CLEAR on / off (pending, replans). Right-click a wall: datum on / off (pending, replans). Click an item: select it in Revit | Built |
| Coverage list **after Apply** (existing dimensions + grids + enlarged plans + the planned strings not left out), with today's counts; updates as strings are left out | Built |
| Apply: pending parameter edits and the strings, **one transaction, one undo**; string identities stable between plans | Built, tested in Revit 2027 |
| Dimension the missing (Dimension Check) from the window | Built |
| Dimension Check folded in (2026-12-10): elevations and sections open as a check-only view (requirements, located / one way / missing, click to select); *Set discipline of unsure elements* asks per family as Dimension Check did. The Dimension Check button is retired; Auto Dimension and Clean Up Annotations sit in one **Dimensions** pulldown | Built |
| **Themes** (Lean, Layout, Schematic, Enlarged, or the classic rules) driving the locate-everything engine (`03_Engine.md`): partitions, doors in partitions, columns and items located once each, with a score line (located n of m, strings, segments, lanes, short segments, not located) | Built, tested in Revit 2027 |
| **Alternatives**: the best other strings per target, drawn dotted; click to add (pending, part of the one-undo Apply) | Built, tested in Revit 2027 |
| Select + Delete, Ctrl+box select, Apply selected, drag a string's offset, corner-click datum, marker shows its strings, hover lists references, Verify only, Dimension it per row, Out of date banner, ask before closing, reconcile existing (any dimension, one undo, listed), Settings tab with presets in the project, raster underlay toggle, Add string in elevations (2026-12-11) | Built; pure parts checked in `verify_autodim.py`; presets, reconcile and Verify only tested in Revit 2027; the window's gestures not yet run by hand |
| Roofs drawn on roof plans (outlines, crickets marked; drains, curbs and the rest as coverage markers); curved walls drawn in the backdrop; the value check after Apply listed on its own line (2026-12-11) | Built; the readers tested in Revit 2027 |

## Open points

- Requirement tables for mechanical, electrical and enlarged plans beyond what 01_Rules.md lists (RCP and
  structural are in sections 6d and 6e).
- Which ODI Item Keys the roof and plumbing items use in your families (`roof_drain`, `floor_sink`, ...); today
  names are matched as well.
- Curtain grids of glass roofs.
- Raster underlay: off by default, with a toggle (decided 2026-12-11).
