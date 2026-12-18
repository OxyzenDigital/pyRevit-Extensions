# The ODI tool window: one look, one way of working

Every ODI tool that lays out a space (Coffee Station, Counter Space, Commercial Kitchen, ADA Restroom, Walk-In
Cooler) and every tool that reviews a drawing (Auto Dimension) should feel like one product: the same window, the
same words, the same way to place, arrange, check and fix. This is the standard, and `lib/odishared/ui` is the kit
that makes it cheap to follow. How a tool arranges a room, from the room selected to Place, is in
`LAYOUT_STANDARD.md`.

It takes the best of what is already built:

| From | What every tool takes |
|---|---|
| **Coffee Station** | The window layout: header with the one line that matters, settings column on the left, preview in the middle, result tabs on the right, status bar. Settings built from a short list, not hand-written XAML. |
| **Commercial Kitchen** | Arranging by hand without breaking the design: select an item, move it one step at a time, and its relations hold (tied neighbours, the hood over its line, utilities follow). Moves that break a rule are refused with the reason; others move as little as possible. Undo. |
| **ADA Restroom** | Clearance zones as real model elements (`odishared.clearance`), checked against everything in the room, and plumbing that is sized and checked (DFU, slope, trap arm, vent) before it is drawn. |
| **Auto Dimension** | The review layer: every problem is a marker on the preview at the item ("sprite"), coloured by severity, and a line in a list; clicking either selects the item in Revit and zooms to it, so the architect walks the problems one by one. The preview never writes to the model; Apply or Place is one undo step. |

## 1. The window

```
+--------------------------------------------------------------------------------------------------+
| Headline (17pt): what this is and its size        [Pick room or line...]  [Place...] (Primary)  |
| 2 to fix. 1 to look at.  (severity.headline, coloured by the worst)                              |
+-------------------+------------------------------------------------------+-----------------------+
| Properties        | selection toolbar: < > | kind | Take out | Arrange for  | Checks | Schedule |    |
| (form, 340 px)    | me | Undo | Fit                                         | Numbers | <tool's>  |    |
|  > Category       +------------------------------------------------------+ (tabs, 380 px)        |
|    Label | value  |                                                      |                       |
|    Label | value  |   Preview: plan (and elevation where it helps),      |  ✗ Aisle 36 in        |
|  > Category       |   markers at the items, zones, pipes                 |    ADA 403.5.1        |
|    ...            |                                                      |  ! Splash guard       |
|                   +------------------------------------------------------+  Met, and for the     |
|                   | view bar: layers (Pipes, Clearances...), legend      |  drawings             |
+-------------------+------------------------------------------------------+-----------------------+
| status bar: one line, coloured by severity                                                       |
+--------------------------------------------------------------------------------------------------+
```

- **Build left, work in the middle, checks right.** In every tool that lays out a space, in Create and in Check:
  the settings are on the left and only there, the preview is the centre stage with its selection toolbar above it,
  and the Checks are the first tab on the right. Checks and settings are never stacked in one column.
- **Modeless, one per tool** (`ui.window.launch`). A second click on the button brings it forward. Opening with a
  placed unit or a room selected goes straight to it.
- **Size** 1380 x 860, minimum 1040 x 600, centre screen. Columns 340 | * | 380 with 8 px splitters.
- **Two modes in the same window: Create and Check.** Create lays out a new one; Check reads a placed one (or a room)
  from the model and checks it. Tabs at the top of the window, named exactly **Create** and **Check**.
- **Look:** `ui.theme.apply(win)` in `__init__`, and nothing else: no style block, no colours in the XAML or the
  Python. It follows Revit's light or dark theme. Light is Coffee Station's look.
- **Settings:** `ui.form.Form`, categories in the order the designer thinks: what it is, its size, what stands in it,
  walls and finishes, plumbing, power and light, the space around it, what goes in the model. Every row has a
  tooltip; a code requirement names its section ("ADA 902.3: 34 in max").
- **Results stay in the window.** The status bar and the Checks list say what happened. A dialog only to confirm
  placing with checks that fail ("Place it anyway?"), or for an error that stops the tool.

## 2. Words

Sentence case everywhere. The same thing has the same name in every tool:

| Use | Not |
|---|---|
| **Place...** (the Primary button, Create) | Build, Create, Apply |
| **Update** (the Primary button when a placed one is open) | Update model, Sync, Apply changes |
| **Pick room or line...**; **Pick line...** in a tool that never fits to a room (Coffee Station) | Draw the wall line..., Pick room..., Pick room and wall, or a line... |
| **Arrange for me** | Arrange automatically, Auto |
| **Take out** | Remove, Delete |
| **Undo**; **Fit** where the preview zooms (a preview that always fits has no Fit) | |
| **To fix / To look at / Met / Note** (with ✗ ! ✓ i) | Fail / Warning / Pass / OK / Info |
| headline: "2 to fix. 1 to look at." / "Every check is met." | "N checks fail", "✓ N checks pass" |

## 3. Placing

1. **A room is best**: selected or picked, the tool fits the layout to it and asks nothing more.
2. **Else a line** (`odishared.placing.pick_base`): pick a **reference plane**, a wall or a line; or press Esc and
   pick two points. Draw the line first with Revit's own Reference Plane tool for every alignment and orthogonal
   snap (`placing.start_reference_plane` opens it; offer it next to Pick room or line...). Two picked points are
   kept as a reference plane "ODI <tool> line", visible to align to and pick again.
3. Then the side the space is on.

**Run shapes.** A run of casework (Coffee Station, Counter Space, a kitchen line) is straight or **L-shaped**, and
an L is set by three settings in the same words everywhere:
- **Turn**: Inside (the return turns toward the wall: an inside corner) or Outside (away from it: an outside corner);
- **At**: the start or the end of the run;
- **Return length**.
The corner gets a blind corner cabinet or a filler, a joined top, and nothing that needs its door or reach in the
corner. Casework and countertops are what these tools share: they belong in one shared module, not in each tool.

**Anchors.** An item the designer may want in one exact place (a floor sink, a hand sink, a door, a drain) has an
anchor row (`form.anchor`): *Where the tool puts it*, or *From the start* / *From the end* plus an offset along
the run and an offset from the back wall, to the item's centre. The checks still run on an anchored item.

## 4. Arranging by hand (after Commercial Kitchen)

- Click an item in the preview to select it; the selection toolbar names it. Click empty space to clear.
- Move it one step with the ◀ ▶ buttons or the arrow keys; Shift for 1 in. Delete or Take out removes it; Esc
  clears the selection.
- What moves with it is outlined dashed (its mates); tied neighbours move as one.
- A move that breaks a rule (overlap, off the wall, in the door swing, out from under the hood, aisle too narrow)
  is refused, and the status bar says why. Everything else moves as little as it can to make room.
- When nothing fits, say what would: "Make the room 6 in longer" as a button.
- A move is kept in the design (the tool's Config), so re-planning keeps it. Undo goes back one move.

## 5. Checks, clearances and plumbing (after ADA Restroom)

- Every rule returns a check: `severity` (fail / warn / ok / info), `text`, `ref` (the code section), and `keys`
  (the items it is about). `ui.severity` gives it one word, mark, order and colour in every tool.
- Clearances are `odishared.clearance` zones in the model, with their four kinds and colours (Work aisle, Keep
  clear, Accessibility, Information), whatever tool places them. The preview draws them the same way.
- Plumbing is sized and checked before it is drawn; its results go in the Numbers tab and the Checks list, not in
  a dialog after placing.
- A failing check offers its fixes where it can: "How to pass" lists fixes that were tried and pass, one click each.

## 6. The review layer (after Auto Dimension)

- Every check with `keys` puts a marker on the preview at its items (`ui.review.marker`, `ui.review.put`): round, in
  its severity's colour, with its mark; the tooltip says what is wrong and what is needed.
- Clicking a marker or its line in the Checks list selects the items and zooms to them (`ui.review.show` in Revit's
  context; Auto Dimension keeps its sheet-aware zoom).
- Layers in the view bar turn markers, zones and pipes on and off.
- The preview never writes to the model. Place or Update is one transaction group: one undo step.
- Check mode reads the model again when it changes, and the markers follow.

## 7. The kit: `lib/odishared/ui`

| Module | What |
|---|---|
| `theme` | `apply(win, dark=None)`: odi_theme brushes + the Kit* brushes + styles.xaml (Headline, Hint, Label, Group, Row, RowLabel, Cat, Chip, Primary, Tool, PalTitle, StatusBar ...); `brush`, `sev_brush`, `is_dark` |
| `form` | `Form(win, panel, changed)`: `cat`, `combo`, `check`, `length`, `num`, `count`, `compass`, `anchor`, `info`/`say`, `load`/`store` |
| `severity` | `of`, `rank`, `mark`, `word`, `rgb`, `headline`, `worst` (pure Python) |
| `checks` | `fill(win, panel, checks, on_pick)`: the Checks list |
| `review` | `marker`, `put`, `show` |
| `window` | `launch(envvar, make)`; `Bridge`: `run_in_revit(fn, done, status)`, `dispatch`, `say`, `busy`, `work(text)`, `idle()` |
| `working` | the moving bar under the status line, what the tool does and the seconds so far; `first_use(key)`, `ready(key)`, `first_text(what)` |
| `fmt` | `ft_in`, `parse` (pure Python) |

**Waiting.** A step that can take more than a second (laying out, comparing layouts, piping, anything sent to Revit)
shows it is working: a moving bar under the status line, what the tool is doing, and the seconds so far
(`Bridge.work(u"Laying out…")`, then `idle()` and the result; `run_in_revit` does it by itself). The first step after
Revit starts is slower while the tool's code loads: while `working.first_use(key)`, say why with
`working.first_text(u"the kitchen")`, then `working.ready(key)` once it has run. No warm-up at Revit start: the user
decided against background work at every start (17 Dec 2026).

Offline check: `dev_tools/verify_ui.py` (`python dev_tools/ipy_tests.py ui` also runs the bar on a real window). `commkitchen.form` stays until Commercial Kitchen moves to `ui.form`.

## 8. Adopting it, tool by tool

**Layouts.** Every tool that lays out a space uses the three columns of section 1, in Create and in Check: Coffee
Station, Counter Space, Walk-In Cooler, Commercial Kitchen and ADA Restroom. A ribbon of quick choices (presets,
placement order) may sit across the top, low enough to leave the height to the preview. Create and Check may share
one preview and Checks list, or each have their own.

**Testing a window.** Offline checks, then `python dev_tools/window_harness.py <package>`: it opens the tool's real
window outside Revit, on an empty model, and saves Create and Check in light and dark, at 1380 x 860 and 1040 x 600
(`dev_tools/out/windows/`). It fails on an error while the tool opens or lays out its defaults. A tool adds its own
clicks in `dev_tools/window_harness/cases/<package>.py`. Then in Revit only compile-and-import, kit controls built in memory, or a new
blank project closed unsaved. Never build a whole tool window inside an agent run and Close() it: its Closed handler
unregisters pyRevit handlers for a run that has ended, and that crashed Revit once. The window's first real opening
is by a person, after the merge.

One tool at a time, on its own branch (docs/DEVELOPMENT.md section 7). For each:

1. `ui.theme.apply`; delete the window's own style block and colour constants (SEV, GREY, brush()).
2. Window layout and sizes as in section 1; Create and Check tabs; words as in section 2.
3. Settings through `ui.form` (Walk-In Cooler: from hand-written XAML).
4. Checks through `ui.severity` and `ui.checks`; markers through `ui.review`; results in the window, not dialogs.
5. `ui.window` for launch, run_in_revit, dispatch and busy.
6. Placing through `odishared.placing` (with the Reference Plane button); run shapes and anchors where it has a run.
7. Its offline check still passes; add one that the window builds (in Revit, in memory: no clicks).

What each tool has to do besides:

| Tool | Starts from | Most of the work |
|---|---|---|
| Coffee Station | the model | kit swap; L-shaped runs and the floor sink anchor; Check mode; Update |
| Counter Space | Coffee Station's layout | kit swap; selection toolbar and arranging; shared casework and tops with Coffee Station; Check mode |
| Commercial Kitchen | the layout, two tabs | kit swap (form moves to `ui.form`); "Update model" becomes Update; markers; results out of dialogs |
| ADA Restroom | the layout, two tabs | kit swap; one Checks list for both tabs; zoom to the item in Revit; summary out of the TaskDialog |
| Walk-In Cooler | radio buttons, XAML form | Create and Check tabs; settings to `ui.form`; kit swap; words |
| Auto Dimension | its own review window | theme from the kit (keeps its canvas); severity words and colours from `ui.severity` |

## 9. Utility windows

The smaller tools (Hidden Items, Pipe Systems, Quantify & Measure, Select Unit, Manage Sheets, the Manage
pulldown, Import, Scan to BIM, the Site tools, the MEP Add Fittings and Join Elements windows...) have no preview
or layout to arrange. They take the parts of the standard that fit:

1. **Look:** `ui.theme.apply(win)`; no style block or colours of their own (DynamicResource Kit*), light and dark
   as Revit. A list or grid uses the kit's styles.
2. **Layout:** a headline (what it does, on what), the settings, the list or result, then the buttons at the bottom
   right with the Primary button last (Apply..., Run..., Export...); a status bar where the tool works for more than
   a moment. Sentence case.
3. **Words:** section 2, plus Cancel / Close (not Exit, Quit), Select all / Select none, and the action named on
   its button ("Renumber 12 sheets", not "OK").
4. **Feedback:** results in the window's status line, not an alert; a dialog only to confirm something that cannot
   be undone, or an error that stops the tool. Problems the tool finds use `ui.severity` words and marks; a row
   that is about elements selects and zooms to them (`ui.review.show`).
5. **Modeless** only where the user works in Revit while it is open (`ui.window`); a one-shot dialog can stay
   modal.
6. One Revit transaction per action: one undo step.

