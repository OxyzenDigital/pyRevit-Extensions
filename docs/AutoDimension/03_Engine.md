# Auto Dimension Engine: locate everything, once, then lay it out

Status: **first version built** (2026-12-09), `lib/autodim/lean.py`. Replaces the separate partition and
item-to-grid planners when a **theme** is picked in the assistant window.

The goal is lean documentation. Every architectural and structural element is located in each direction it can move,
by one dimension, from a datum a builder can find. Nothing is dimensioned twice, and the drawing reads as a set of
strings a person can trace.

Two separate passes:

1. **Decide what to dimension** (selection). The architecture is in this pass.
2. **Lay it out** (arrangement). This pass is only about reading: strings share lanes, chains run continuous,
   positions are predictable.

---

## 0. What a dimension is for (the judgement before the algorithm)

A dimension tells a builder where something is **relative to something more stable that is already there**. So the
engine answers three questions in order, before any geometry:

1. **Does this element deserve a dimension in this view at all?**
2. **What does it hang from?** Always something more stable, built earlier.
3. **Which face?** The one the person setting it out can see at that moment of construction.

Layout (lanes, chains) comes after, and only serves tracing.

### 0.1 The stability ladder

A dimension only ever runs from a more stable rung to a less stable one, never the reverse.

| Rung | What | Why it is stable |
|---|---|---|
| 0 | Survey control, grids | Defines the coordinates everything else is set out from |
| 1 | Exterior shell | Set first, fixed by the structure and the site |
| 2 | Structure (columns, bearing and shear walls) | Built before the fit-out, cannot move |
| 3 | Partitions | Set out from 0-2 |
| 4 | Openings (doors, windows) | Live in a wall; located along their host |
| 5 | Fixed equipment, fixtures | Set after the walls, against finished surfaces |
| 6 | Furniture, loose FF&E | On a furniture plan: rows / arrays and large free-standing pieces are set out; single movable pieces (carts, bins, stools, chairs, anything on casters, small pieces) are placed by the layout, not dimensioned (section 10.1). On every other plan: not dimensioned |

### 0.2 Construction order decides the face

Dimension what is **visible and buildable** when the trade reads the drawing. Anything later work hides, or that
already exists and will not be opened up, is not a reference.

| Element | Layout / construction plan | Finish, enlarged, interior plan | Demolition plan |
|---|---|---|---|
| New wall | Core or stud face (the framer sets out studs) | Finish face | - |
| Existing wall to remain | **Finish face** (studs are hidden; measure what you can see in the field) | Finish face | Finish face |
| Existing wall to be removed | Not dimensioned | Not shown | Only where removal is partial |
| Above-ceiling items in a floor plan | Not dimensioned | Not dimensioned | - |

So there are **never** dimensions to the studs of existing walls, and never dimensions from studs on a finish plan.

### 0.3 Dimension, or a rule that locates it

Many elements are located better by a system than by a string. The engine picks the cheapest **honest** way:

| Situation | How it is located | Not |
|---|---|---|
| Ceiling grid (RCP) | **One** dimension per direction setting the grid line from a wall (or "grid centred in room") | A string to every grid line |
| Light fixture or diffuser in a ceiling grid | **Cell count** from the set line ("3rd tile from N"), shown as a tag | A dimension per fixture |
| Equal spacing (fixtures, studs, toilet partitions) | EQ string or "n @ spacing" note | Every segment measured |
| Item centred in a room or wall | CL / EQ | Two dimensions |
| Door near a corner at the office standard | Typical note ("4\" from adjacent wall unless noted") | A dimension per door |
| Furniture | The furniture plan and tags | Dimensions |

### 0.4 Close to what it locates

A string sits on the nearest clear lane to the elements it locates: inside the room it serves for interior work,
outside the shell only for shell strings. A reader should find the dimension next to the thing, not at the edge of
the sheet.

---

## 1. The model: what needs locating

Per direction (each string measures along **n** and runs along **u**), everything is a **node**: a reference
line at a position along n.

| Node | Role | Rank |
|---|---|---|
| Grid | Datum from the start | 0 |
| Exterior wall (core exterior face) | Datum from the start (the exterior strings locate it) | 1 |
| Structural wall | Target; once located, a datum | 2 |
| Partition (core face looking toward its datum) | Target; once located, a datum for what is beyond it | 3 |
| Door / opening in a partition (center or jamb) | Target | 4 |
| Column, fixture, equipment (center plane) | Target | 4 |

A target is **located** when a dimension connects it to a datum of an allowed rank. Collinear nodes count as one, so
a wall in line with a located wall is located. That is the *align* convention.

The **theme** says which ranks each target may hang from. "Layout" ties every partition to grids, exterior or structure,
so a builder never chains off a stud wall. "Lean" lets a partition locate from the nearest located wall, which is
the recursive nearest-datum pattern.

## 2. Candidates: every dimension that could be drawn

A **lane** is a line position t along u where a string could run:

- midway between the walls a string would run along (the gaps between perpendicular walls)
- just off a partition, on each side (where door strings run)
- through each item's center

On each lane, the nodes the line crosses are sorted along n. The unlocated targets split into **runs** between
datums the theme allows. Each run gives two candidates: the run measured from the nearest allowed datum below it, and
from the one above it. Each target uses the face that looks toward that datum.

All these candidates are what the window can show as alternatives.

## 3. Selection: greedy weighted cover

Each candidate has:

- **value**: the summed theme weight of the targets it newly locates
- **cost**: string cost + per-reference cost + length (share of the plan) + datum-rank penalty + a penalty for each
  segment too short for its text at this scale

The engine repeatedly takes the candidate with the best value / cost and marks its targets located. The datum set
then grows: a newly located partition can anchor the next string, which is where the recursion comes from. Candidates
are rebuilt after each pick. It stops when nothing adds value. Whatever is left is reported as **not located**, with
the reason (no lane reaches it, or no allowed datum on any lane).

Greedy cover is a known good approximation for this kind of problem, and it is fast enough for an interactive window.
It never dimensions a located target again, so there are no closed loops.

## 4. Arrangement: strings humans can trace

1. **Merge.** Strings on the same lane that share a datum become one continuous chain.
2. **Snap to shared lanes.** A string moves to a lane another string already uses when it still crosses all its
   references there and doesn't overlap that string. The busiest lanes are tried first, so strings line up in rows
   across the plan instead of scattering.
3. The exterior and grid strings keep their stacked lanes outside the building (`01_Rules.md`).

## 5. Themes (what the set looks like)

| Theme | For | Character |
|---|---|---|
| **Lean** | Construction documents, small teams | Fewest strings; partitions from the nearest located wall; doors to center |
| **Layout** | Contractor layout | Every partition tied to grids, exterior or structure (no chaining off partitions); doors by jamb |
| **Schematic** | Design development | Structure and partitions only; no doors or items |
| **Enlarged** | Restrooms, kitchens | Items and doors from the nearest wall face; jambs; short strings welcome |

Each theme is a small table of weights, allowed datum ranks and costs (`lean.THEMES`). An office preset is a copy
with other numbers.

## 6. Scoring the result

The window shows, per run:

- located: n of m targets
- strings, segments, lanes used
- short segments
- not located

Comparing two themes on the same plan is a matter of switching the theme and reading these.

## 7. What the user does

- Pick a theme.
- The window shows the chosen strings, plus the best alternative candidates dotted.
- Click a chosen string to leave it out; click an alternative to add it.
- Coverage after Apply updates as you go. Apply is one undo.

## 8. Construction order: what is built (2026-12-09)

| Rule (section 0) | Built |
|---|---|
| View purpose from the plan type and name: construction, enlarged, furniture, finish, demolition, RCP (`rules.view_purpose`) | Yes |
| New walls to the office face (`RuleSet.wall_face`, "core" default; "finish" is an option); existing walls always to the finish face. Decided 2026-12-09: keep core faces as the ODI default, even though the venue sheets measure to finish faces | Yes |
| Existing walls to remain are datums from the start, never targets; demolished walls are left out | Yes |
| Furniture rung: only in furniture plans. Furniture systems, rows / arrays and large pieces are set out; single movable pieces never (section 10.1) | Yes |
| Furniture plans: walls are datums (built already), grids cost more than wall faces (hidden behind the finishes) | Yes |
| Dimension once, in the largest-scale view on a sheet that shows it (`lean.deferred`, `RuleSet.defer_to_enlarged`) | Yes |
| RCP: no wall or item strings; the ceiling grid set out from the nearest finish wall face, lights by tile count as text (01_Rules.md section 6e) | Yes |
| Selection is incremental (only lanes crossing what changed are re-scored) | Yes: 263-wall floor 44 s -> 1.5 s |
| **EQ strings**: a target centred between two located datums, or several evenly spaced between them, become datum - targets - datum with every segment reading EQ; cheaper than a measured string (`Theme.eq_factor`), so it wins when it applies | Yes |
| **n @ spacing**: four or more targets of one kind at equal spacing (within 1/8") on a string keep only the first and last reference; the segment reads "4 @ 6'-0\"" in the project's units; the ones between are located by count | Yes |
| **Align**: items of one kind on the same line (a row of lavatories, a grab bar on its toilet's centre line) are located by one reference; the rest align | Yes |
| Overrides are text only (Revit segment ValueOverride): nothing is constrained, the real value stays live | Yes, checked in Revit 2027 |
| **Construction tiers**: selection runs structural walls first, then partitions and toilet partitions, then doors, fixtures and furniture; each tier hangs only from what earlier tiers located (a panel is never set out from a toilet) | Yes |
| **Reach**: an item's witness line may run along the string's direction up to the first wall or panel across its path (at most 2" on paper), so one string passes several items in a room instead of one string each | Yes |
| **Field tolerance**: an item within 1" of a datum or of another item of its kind on the string is in line with it (against the wall, aligned) and gets no segment of its own | Yes |
| **Proximity cost**: witness-line length costs (`c_near`), so a string sits close to what it locates | Yes |
| **TYP.**: the same family at the same distance (to 1/8") off the same kind of datum, or centred the same way (EQ), in two or more places costs a quarter from the start; the drawn strings that repeat one relation collapse to one with a TYP. note below it, which locates the rest | Yes; the note reaches Revit as the segment's Below text |
| **Short segments**: a segment too short for its text costs more the shorter it is (min length / segment), and a string may stop at the targets nearest its datum, so a cramped pair of fixtures is split and the next one measured from the wall (only an element alone between its datums can be TYP.) | Yes |
| **Text moved out** of segments that still can't hold it, as a drafter drags it: first and last segment past the end of the string, inner ones above the line (staggered); values stay live (`revit_io.place_short_text`, after the one Regenerate in Apply) | Yes; checked in a blank Revit 2027 project |
| **Run caching**: a run's candidates depend only on its targets and its two datums, so they are built once and copied to each lane (only witness length and the TYP. discount are lane- or time-dependent); datum search uses one stability limit per run; plain loops in the inner functions (IronPython is slow with generators). Output identical on plans B and C and the synthetic floors | Yes |
| **Toilet partitions** (manufacturer cubicle arrays, urinal screens, pilasters; generic models or specialty equipment by family name): each panel read from the family geometry as a pair of opposite faces at most 3" apart, at least 3" long and 3 ft tall; located from the walls, then datums for the fixtures (`revit_io.read_panels`, `lean.Panel`) | Yes; references checked on a copy of the office's cubicle family in a blank project |

### Checked against a real project (event venue, 198 walls, read-only)

| View | Office | Engine | Notes |
|---|---|---|---|
| Dimension plan L01, 1:96 | 15 strings: shell and grids | 176 elements left to A-111A-D; 4 strings left over | Matches the office split |
| Dimension plan L02, 1:96 | 47 strings incl. partitions and mullions | 62 elements left to A-121A-D | The office dimensioned L02 on the overall plan instead: `defer_to_enlarged` is an office choice |
| Enlarged dimension plan L01-D, 1:48 | 6 strings | 19 strings, all 29 targets | Overlap 9 of 21 office references |
| Enlarged furniture plan L01-B, 1:48 | 36 strings, EQ strings, stall chains | First run: ~85 strings, 29 not located. With EQ, repetition, align and toilet partitions: 66 strings, 123 of 125 located. With reach, field tolerance, proximity and TYP.: 53 strings, 125 of 125 located, 8 EQ, 3 "n @ spacing". With short-segment splitting: 58 strings, 13 short segments (was 33), none under 12" | 59 of the office's 69 references covered; 4.2 s in IronPython |
| Enlarged furniture plan L01-C, 1:48 | 15 references | 32 strings, 35 of 36 located | 14 of the 15 office references covered |
| RCP L02 | Spot elevations only | Nothing | As intended |

## Not yet

- **String count in furniture plans** is still above the office's (58 vs 36 in L01-B). The remaining 13 short
  segments are fixtures 12-16" off a wall; their text is moved out in Revit, which the preview does not show yet.
- **Speed**: plan B takes 4.9 s in IronPython (0.25 s in CPython). Run caching (below) took it from 17 s; what is
  left is scanning lanes, about 2,700 lane scorings for 125 targets. Lanes that cross the same elements could be
  merged, but that changes where strings sit, so it was not done.
- **Grids in a linked model**: the office's grids live in the structural link; the engine reads them for planning
  tests, but placing dimensions to them needs link references.
- **The last 2 items not located in furniture plan B**: not diagnosed.
- **Lane distance** to the located elements as a cost (proximity).
- Room-tag and text avoidance as a cost (today tags move afterwards).
- Openings in curved walls.
- Learning weights from an office's past sheets.

## 10. Lessons from a hand-dimensioned furniture plan (2026-12-10)

A Claude session dimensioned FURNITURE AND EQUIPMENT PLAN LEVEL 01 - OVERALL (1/8") by judgement: 9 dimensions
and one note, all setting out the Great Hall tables, and it removed 18 building-shell dimensions that had no
meaning there. On the same view the engine draws either nothing (every item lies inside an enlarged plan on a
sheet, so all 281 defer) or, without deferral, 85 strings to grab bars, floor drains, exit signs, downpipes and
grids. What the session did that the engine does not:

| # | The session | The engine today |
|---|---|---|
| 1 | Chose by scale and room: the overall plan sets out the big open room (the Great Hall seating); dense rooms (kitchen, storage, restrooms) are left to their enlarged plans because at 1/8" they would not be legible | Defers by crop alone: whatever an enlarged view covers goes, so the overall plan is empty |
| 2 | Dimensioned what defines the room's use: tables and seating. Fixtures, drains, signs, downpipes are not furniture | Every item category weighs the same |
| 3 | Read each table array as a row: its centreline and its first table; the spacing along the row as a note, "TABLES AT 10'-0" O.C. ALONG EACH ROW, TYP." | An array is one point, hung from a grid |
| 4 | One chain through the pattern: south wall to north wall through all six row centrelines, cross aisle included | Rows located one by one, wherever a lane passes |
| 5 | Staggered rows: one dimension per row type (rows 1/6 and 2/5) | No notion of row types |
| 6 | Free-standing objects (the 10-seat rounds) located both ways to the nearest walls of their room | Nearest datum on whatever lane, often a grid |
| 7 | Datums are the walls of the room the furniture is in; no grids at all | 35 of 85 strings hang from grids |
| 8 | Reviewed the existing dimensions and deleted (after asking) the 18 that describe the shell | Leaves existing dimensions alone |
| 9 | Checked every value against the model, removed five with wrong references, and looked at the view to keep text clear of walls and stairs | Trusts the references; no value check, no look |
| 10 | Said what it left undimensioned and why (shelving with no front reference, kitchen to its enlarged plan) | Reports counts only |

Plan to close the gaps (in order): a legibility rule for deferral (size and density at the view scale, not crop
alone); item importance by category and size for each view purpose; arrays and rows as patterns (row lines, first
element, spacing note, one chain across the room); room-bounded datums (the room's walls, grids last); review of
existing dimensions by purpose; a value check after Apply.

**Built 2026-12-10 (gaps 1 and 2):**
- *Legibility*: in furniture plans an item defers to an enlarged plan on a sheet only when its room is crowded at
  this view's scale, more than 1 element per square inch of the room on paper (`lean.dense_items`). The Great
  Hall at 1/8" (about 0.1) keeps its layout; restrooms, kitchen and storage (2-3) go to A-112/A-113. Other plan
  purposes defer every item an enlarged plan shows, as before.
- *Importance*: `lean.importance` drops drains, floor sinks, faucets, downpipes and other MEP points, and
  anything ceiling-hosted or with its bottom above 7 ft, from floor plans (`not_this_plan` in the metrics and the
  report). Furniture plans now read loose furniture (tables) as well as furniture systems.
- Overall furniture plan L01: the engine now picks the same nine elements the session did (six table rows, two
  10-seat rounds) plus one L-shaped countertop, in 10 strings, and leaves 280 to the enlarged plans. Still wrong:
  8 of the 10 strings hang from grids, and each table array is one point (gaps 3, 4, 7).

**Built 2026-12-10 (gaps 3, 4 and 7):**
- *Rows*: `revit_io.read_rows` reads a line-based or ARRAY-named family as a row when its geometry has three or
  more solids of equal volume whose centres lie on one line at equal spacing (the table tops; the banquet array
  family flattens its nested tables into plain solids, so there is nothing else to read). `lean.Row` keeps the
  member centres, direction and spacing. Across the row the engine dimensions its centreline; along the row, its
  first (or last) member, with "@ 10'-0" O.C." written below that segment. Row centrelines are never noted TYP.
- *Row references*: family reference planes carry no readable position, so at Apply `revit_io.probe_reference`
  measures every reference of the instance against a temporary detail line in a sub-transaction that is rolled
  back, and keeps the one at the target position (to 1/64"). Cached per instance and direction. Checked in a blank
  project with the office's array family: values exact, O.C. note placed.
- *Room-bounded datums*: `item_context` reads each room's boundary walls. In furniture and finish plans a string
  hangs only from a wall of the items' own room; meeting another room's wall ends the search that way. Grids are
  passed over (they no longer split a run of targets) and serve as a datum only where no wall lies that way
  (outdoor equipment).
- Overall furniture plan L01: 6 strings (was 10), no grids. One chain from the south wall through all six row
  centrelines; the first table of each row type from the west wall with its O.C. note; the rounds and the
  countertop to their room walls. Plan B 40 strings (was 57), plan C 17 (was 23), all targets located.
  Still to do: gaps 5 (one dimension per row type is partly there through alignment), 8, 9 and 10.

**Fixed 2026-12-10 after the first Apply on the overall furniture plan:**
- A furniture plan keeps only its item rules (`app.FURNITURE_KINDS`): the exterior, grid and partition rules the
  floor-plan defaults turn on are left out, with a note in the report. The first Apply placed 17 such strings.
- Dimensions already in the view count (`revit_io.given_dims` -> `lean.plan(given=...)`): an element an existing
  dimension measures along a direction is located in it, so it is not dimensioned again and other strings may
  hang from it (`already` in the metrics). The first Apply repeated the hand-drawn row chain.
- No "@ s O.C." text when a note in the view already gives the spacing (`revit_io.oc_noted`).
- Overall furniture plan L01 now: 3 strings, the ones the hand-drawn set lacks (the staggered row type's first
  table, the L countertop both ways); 8 elements already located by the view's dimensions.
- The app's furniture plan reads the same categories as the engine tests (`app.FURNITURE_PLAN_CATS`: plumbing
  fixtures, specialty equipment, casework, furniture systems, furniture), whatever rules are picked. With only
  furniture read, Storage 112 did not look crowded and its shelving was dimensioned here instead of on A-112.
- Applied 2026-12-10: the first table of each staggered row (rows 2 and 5) from the west wall, 15'-2 5/16".
  Not placed: the L countertop (3656678); its family has no centre reference planes. Next: items without centre
  planes are measured at a face, the reference found by `probe_reference`.
- Items without centre planes (`revit_io.item_planes`): an element whose family lacks the centre left/right or
  front/back plane gets its plan outline (convex hull of its solids) and is measured at the face of that outline
  nearest the datum. At Apply `revit_io.face_reference` takes a family plane there (`probe_reference`) or else a
  vertical planar face of its geometry. Checked in a blank project with the office's L countertop: values exact.
- Furniture and finish plans measure from an exterior wall's inside face (both faces offered, as partitions do).
  The countertop's first string measured from the outside face (1'-0 3/4", the wall's thickness); with the inside
  faces it sits tight against both walls of its corner and needs no dimension, as a drafter would leave it.

### 10.1 Finished for furniture plans (2026-12-11)

The user's decisions of 2026-12-11, and the gaps the hand-dimensioned plan showed.

- **Loose furniture** (`lean.why_not`, `LOOSE_RE`, `LARGE_FT`). On a furniture plan the engine sets out repeated
  layouts (rows, arrays) and large free-standing pieces (4 ft or more). A single movable piece is left to the
  layout: carts, trolleys, dollies, bins, stools, chairs, anything on casters, trash and recycling, and any single
  piece of furniture under 4 ft. Other plan types are unchanged.
- **Row spacing** stays under the dimension: `n @ 10'-0" O.C.` below the first segment, not a text note, and it
  is still left off when a note in the view already gives the spacing.
- **Clear aisles** (`planner.aisle_dims`, rule `lean_aisles`, "Clear aisles" in the window). A CLEAR dimension
  across each walkway between two things that face each other in a room, face to face: chair back to chair back
  between seating (an array's outline is the extent of its solids, `revit_io.item_extents`), equipment face to
  equipment face in kitchens and storage rooms. One per walkway, at its narrowest; equal aisles between the same
  kinds of thing once, with TYP. A gap under 1'-6" or over 25' is not an aisle; nothing is measured across
  something standing in the way, across rooms, or across an element turned off the project axes. A clear width is
  written only to a flat face exactly at the element's edge (`Dim.exact`): never to a face near by, which would
  overstate it. Not covered: the aisle between a piece and a wall (the set-out strings give it).
- **Existing dimensions that are not this plan's** (`lean.off_purpose`, `revit_io.dim_kinds`,
  `assist_io.off_purpose` / `remove_dimension`). A dimension in the view that touches no furniture or equipment
  (overall lengths, door locations, wall jogs, grids) is flagged: a "To look at" line and a review marker. Picking
  it zooms Revit to it and shows **Remove this dimension** (one undo). The tool never removes one by itself. CLEAR
  widths and dimensions whose references cannot be read are left alone.
- **Values checked after Apply** (`planner.value_errors`, `revit_io.wrong_values`, in `app.write_plan`). Each
  placed string is read back and compared with the planned positions (`Dim.at_u`) to 1/32" (more where the
  reference was taken near, not at, the planned place). A string that reads something else is deleted in the same
  transaction and reported with both values. This is the guard against the nested-array references of lesson 3.
- **What was left out, and why** (`lean.left_out`, `left_out_lines`): the report groups what the plan did not
  dimension by reason and kind: set out on which enlarged sheet, on the plumbing drawings, ceiling-mounted, an
  accessory, movable, no wall to measure from.
- **References near the planned place** (`revit_io.NEAR_FT`, 3"): an item whose own centre plane or face lies
  within 3" of where the plan measures it (a desk under an overhanging top, a base cabinet whose centre plane is
  off the middle of its box) is dimensioned at that plane; the value check allows for the difference. Never for
  clear widths.
- **Flush valves**: a water closet or urinal named "Flush Valve" is a fixture; the word VALVE alone no longer
  sends it to the plumbing drawings.
- **Staggered rows** already got one dimension per row type; `verify_autodim.py` now tests it.
- **Reconcile on furniture plans** (the user's "any dimension", 2026-12-11; `app.reconcile_records`). A hand-placed
  dimension that measures what the tool would place is kept, moved onto the planned line or rebuilt, and not
  placed twice, as on every plan. The dimensions flagged as not this plan's stay out of it: reconcile neither
  moves, de-duplicates nor corrects them, the report says how many it left alone, and only the user's Remove
  takes one out.
- **Running again adds nothing** (`lean.in_line`). An item in line with one a dimension in the view measures (two
  counters at the same x) counts as located, as it does when the tool places that string. Before, the second run
  added a string to the second counter.

Checked in Revit 2027 in blank projects closed without saving (nine default families; a flagged wall-to-wall
string removed by `remove_dimension`; counters facing each other CLEAR 4'-11"). Not yet checked: these on the
office's Level 02 and enlarged furniture and kitchen plans (read-only runs, when that project is open), and the
window's new lines and button on screen.

## 11. Openings by edge, and dimension text placement (2026-12-10)

**Openings.** At 1/8" an interior opening is located by its centre: the jambs would crowd the string. In an
enlarged plan (purpose "enlarged", or any plan at 1/4" or larger) it is set out by its two edges, each a target,
so the string reads wall - edge - edge: where the opening starts and how wide it is (`door_ref = "edges"`).
The edge reference is the family plane at the opening's edge, found by `probe_reference`: in Revit's default
door family the Left / Right planes are the outside of the frame (34" apart for a 30" door), not the opening.
Checked in a blank project: wall to edge 7'-9 7/16", opening 2'-6", values exact. Families with no width
parameter fall back to the rough width.

**Text placement** (`textfit.py`, `revit_io.arrange_text`, run after every Apply). Each new segment's text is
measured (dimension type text size and offset; TextPosition is the foot of the text) and tried, in order: where
Revit put it; slid along its segment between the witness lines; the other side of the line; further off the line;
past the string's end (first and last segment). The first position clear of text notes, tags, other dimensions'
text and lines, and the text already placed, wins; others stay and are reported. Text-note boxes are measured
from the note's insertion point, width and lines: Revit's bounding box for a one-line note is far larger.
Not yet: model geometry (walls, stairs, door swings) as obstacles.

### Text clear of the model (2026-12-10)

Walls (straight ones, by footprint), plumbing fixtures, furniture, equipment, casework, doors with their swings,
windows, stairs and columns are soft obstacles (`revit_io.model_obstacles`): a text takes the first spot clear of
text, lines and the model; when there is none it takes the first spot clear of text and lines only, and the
Apply report says how many were left on the model. More spots are tried: further off on both sides, and past
either end of the string on both sides. Fixed on the way: Revit's TextPosition is the text's foot in its own
reading frame (up the sheet, or to the left for text along a vertical line) on either side of the line, and a
segment's Above / Below note (TYP., O.C.) stacks under its value, so both count in its box.

W/C plan: no text on text; 6 of the 14 strings' texts still sit on a wall line or fixture where no spot is free
(the shaft at the Women's lavatories, the exterior wall line above them, the Men's lavatory end wall).

### Near first; dimension text before tags (2026-12-10)

A crowded text moves the least it can, as a drafter would: slid within its segment; offset one text height off
the line; pulled aside by its own width, just past a witness line (the outer one first for an end segment); the
other side of the line. Only these near moves are used to get off a wall or fixture; past them a text moves only
to clear other text and lines - aside and lifted, then further left or right a width at a time - and takes the
nearest such spot, wall or not, so it never ends far down the string with a long leader. Tags are not obstacles
for dimension text: dimensions come first, and Manage Annotations moves tags off them (tags are rare on
dimension plans anyway).

## 12. Restroom plans (2026-12-10)

A plan named W/C, RESTROOM, TOILET, WASHROOM or LAVATORY (after the furniture and finish words, before
ENLARGED) is a restroom plan (`rules.RESTROOM`, `lean.PURPOSES["restroom"]`). Its intent is the accessibility
and fixture set-out, measured where the inspector measures:

| Rule | How |
|---|---|
| Datums are the room's finished wall faces | face "finish"; room-bounded datums (section 10); no grids at all (`no_grids`) |
| Stalls by their partitions | toilet partition panels are targets; equal stalls read "n @ spacing" |
| Fixtures by centreline | plumbing fixtures (category, or WC / urinal / lavatory / sink ... in the name) weigh 1.5 |
| A fixture centred in its stall, TYP. | an EQ string gets a TYP. key (family, datum kinds, width of the space) |
| Openings by edge | `door_ref = "edges"` (section 11) |
| Accessories not here | grab bars, dispensers, dryers, mirrors, shelving, bins, hooks, signs: importance 0 (`ACCESSORY_RE`); their mounting locations belong in the interior elevations |
| Located only by something as important | `_thin`: a target in line with another counts as located only if that one weighs as much (a WC is never located by the grab bar behind it) |
| One string per room | a run of targets breaks where the room changes (items and panels carry their room; `revit_io.panel_rooms`) |

The app reads plumbing fixtures, specialty equipment, casework and furniture on a restroom plan whatever rules are
picked, and leaves out the exterior and grid rules. Dimensions already in the view count by element, so a
cubicle family dimensioned by hand locates its panels.

ENLARGED PLAN - W/C, read-only: before, 29 strings, a third from grids, grab bars, shelving and bins dimensioned,
WCs and urinals never dimensioned (located through their grab bars). Now 15 strings on its own, 13 added to the
7 hand-drawn ones: the Men's stall chain (accessible stall 7'-0", the rest by count), WC and urinal centred in
their stalls TYP., the lavatories, the two openings by edge (5'-0" and 5 1/2" to the wall); 35 accessories left out.
Fixed after the first Apply:
- A fixture hung on a wall, or on wall backing (face-based), is located across that wall by its host; it is never
  dimensioned that way (`LeanItem.host_n`). Revit rejected the string to the lavatory's front/back plane.
- A centre plane is checked where the plan puts it before it is used (`revit_io.plane_at`); family planes are read
  from a temporary sketch plane, not a temporary dimension (that left failures that sank the commit).
- One string per set of fixtures (`one_family`): lavatories don't share a string with the urinal beside them, and a
  string reaching past a nearer wall of the room to a far one costs a string of its own. Lavatories now read
  "3 @ 2'-5 13/16"" and 1'-3 9/16" to the room's own end wall.
- An element counts as aligned only with one of the same room and at least its importance.
- Running again adds nothing already covered: a TYP. dimension locates every instance of that type, and an
  "n @" segment the elements of its category between its ends (`given_dims`).

## 13. Clean Up Annotations (2026-12-10)

A button of its own (Documentation panel) for any plan, section, elevation or detail view: dimensions, tags and
text notes free of each other and at legible distances. `tidy.py` is the logic (pure, tested offline), `tidy_io.py`
reads and writes Revit, `cleanup.py` is the preview window.

| Pass | What moves | How |
|---|---|---|
| 1. Strings apart | parallel linear dimensions over a common stretch | stacked out from what they measure (the side their references lie on), nearest stays, each next one at least the spacing (3/8" on paper; 1/4" or 1/2" in the window) beyond; only the line moves |
| 2. Dimension text | every unpinned dimension's segment text | `textfit`, as in section 11: clear of text and lines, of walls and fixtures where a spot allows |
| 3. Tags and notes | tags, room / area / space tags, keynotes, generic annotations, text notes | if on a line, text or another annotation: the nearest clear spot, ring by ring (1/16" steps, up to 1"); if only on a wall or fixture: moved only within 3/16"; a tag moved more than 3/8" gets a leader |

Pinned elements never move. With elements selected, "Only the selected elements" moves only those. A tag with a
leader is measured by its head (the leader switched off in a transaction that is rolled back). The preview draws
before (dashed) and after for every move and counts overlaps before and after; Apply is one transaction.

Blank project: three strings 0.3' and 0.2' apart and a note on a line: strings end exactly 3/8" apart on paper,
overlaps 9 -> 0, a second run moves nothing. W/C plan (preview only): 25 strings, overlaps 6 -> 0, 2 strings
moved apart, 9 texts moved; 6 texts stay on a wall or fixture for want of a clear spot.

### 13.1 Modeless window, zoom to an item, move by hand (2026-12-10)

- The window stays open: Apply writes in Revit's API context, reads the view back and shows what is left; Refresh
  reads the active view again (another view, or after editing).
- Moves list (left): every move, then items with no clear spot. Clicking one, or an item on the preview, centres
  the preview on it, zooms Revit to it (at least 4" of paper across, 1 1/2" around it) and selects it.
- Dragging an item on the preview moves it in Revit at once (one undo each): a tag or note anywhere, a string
  across itself only, dimension text anywhere. Clean Up leaves a hand-placed item where it was put, and the tag
  placer skips pinned or hand-placed tags.

### 13.2 What is annotated, what is missing, sheets (2026-12-10)

- The preview is the view as an annotation map: rooms tinted (click one to select it), each tag and note with its
  own text and a dashed line to the element it tags (outlined when element-sized), dimension values in place
  (vertical ones turned), and a red ring on each element the tag rules say still needs a tag. Hover shows what a
  tag says and what it is on. Clicking no longer re-zooms the preview; it zooms Revit.
- The list starts with the untagged elements, then the moves, then items with no clear spot. *Add the missing
  tags* places them as Auto Dimension's Tags tab does (one undo).
- Clicking a tag selects the tag and the element it tags (a TYP. note: the note and its tag's element).
- Sheets: on a sheet the window works on the selected viewport's view, the only view, or one picked from a list;
  clicking an item zooms the sheet to it (viewport projection to sheet). The window follows the active view
  (switching views reads the new one; a sheet with several views waits for a viewport to be selected).

### 13.3 Align, Add string, zoom (2026-12-10)

- **Align** (Clean Up): Ctrl+click dimension strings on the preview, then *Align strings*. They move onto the
  first one's line (`tidy.align`), one undo. Refused: strings at an angle, strings over the same stretch (they
  would sit on each other), a pinned string that would have to move. Aligned strings count as placed by hand.
- **Add string** (Auto Dimension): click walls, grids, fixtures or doors in order, then Done or Enter (Esc
  cancels). `planner.pick_string` measures each wall at its core face toward the rest of the string, a grid at
  its line, an item at its centre plane (LR / FB by its family axes); the line crosses the picks where their runs
  overlap, moved a string gap off any parallel string there. It joins the plan (rule `hand`) and previews, can be
  left out, and is written with Apply.
- **Zoom**: clicking an item in either window zooms Revit (the sheet, when the view is on the active sheet), not
  the preview (`cleanup.zoom_to`). Elevations and sections use Revit's own Show Elements.

## 14. Tags (2026-12-10)

The Auto Dimension window has two tabs: Dimensions (as before) and Tags. The Tags tab works out what the view's
plan type must tag, what has no tag yet, and places the missing tags all at once (Apply) or after the user leaves
some out (click a marker; "None" then click the ones wanted). `tags.py` is the logic (pure, tested offline),
`tags_io.py` reads and writes Revit.

| Mode | Rules | Needs |
|---|---|---|
| each | rooms, doors, windows, stairs, furniture, casework, specialty equipment, plumbing fixtures, beams, beam systems, columns, foundations, spaces, mechanical / electrical equipment, ducts, pipes, areas, curtain panels, generic models | every element its own tag |
| type per room | wall types, ceiling types, light fixture types, air terminal types, electrical fixture types, floor types | one tag per type in each room it is in or bounds, on that room's side (a wall between two rooms gets one in each) |
| type per view | railing types | one per type |

Which rules start on follows discipline and purpose (rules.view_purpose): an architectural construction or
enlarged plan tags rooms, doors, windows, wall types and stairs; a furniture plan furniture, casework, equipment and
fixtures; a restroom plan rooms, doors, wall types, fixtures and accessories (tagged here, located in the interior
elevations); a ceiling plan rooms, ceiling and light fixture types; structural plans beams, beam systems, columns,
foundations; MEP plans spaces, equipment, terminals, ducts, pipes. A rule with no tag family loaded starts off and
says so. "Tagged" means a tag of that category (or a multi-category tag) in this view.

Placement: the tag starts on its element (its middle for a run, inside the room for a type tag), with no leader;
then each new tag is moved clear of dimensions, dimension text and other tags (tidy, section 13). A tag may sit on
its own element; it moves off other walls and fixtures only if a clear spot is within 3/16". A tag moved more than
3/8" gets a leader. One transaction.

Blank project (two rooms, a door, a window): 6 tags (2 rooms, door, window, the wall type in each room); a second
Apply places none. Plans, read-only: W/C 76 (5 rooms, 2 doors, 14 wall-type, 29 accessories, 26 fixtures);
Furniture overall 125 (no furniture / casework tag family loaded); Area D enlarged 21; Dimension Plan L01 82.

### 14.1 Beside the element, and TYP. rows (2026-12-10)

- Fixtures, accessories, furniture, casework, equipment, generic models, columns and foundations (`beside`): the
  tag goes next to its element, not on it. Candidates ring outward from the element's box in 1/16" steps up to 1":
  right, above, left, below (centred, then slid), then the corners. The first clear of dimensions, dimension text,
  other tags, walls and fixtures, and inside the annotation crop, wins; else the one on the fewest walls / fixtures.
  Farther than 1/4" from its element: a leader.
- Rows (`typ`; not columns or foundations): identical items (same type, same room, centres on one line within 6",
  no more than 8' apart) get one tag and a "TYP." text note to its right (the view's default text type), placed as
  one block on whichever member of the row has the clearest spot nearest it. A row with any member tagged is
  covered.
- A rule whose tag category is hidden in the view (by the view or its template) starts off: "hidden in this view".
  A room partly in view is tagged on its part in view; a tag crossing the annotation crop is moved inside it.
- W/C plan: 76 tags on their elements -> 36 tags (10 with TYP.) beside them; 0 missing.

## 15. Placing tags: candidates scored, chosen together (2026-12-10)

`placer.py` (pure, tested offline) and `place_io.py` (Revit side) replace the first-fit ring search for tags,
in Auto Tag (Tags tab Apply) and in Clean Up Annotations. Method: point-feature label placement as in
Christensen, Marks & Shieber (1995): candidate spots per label, a cost, most-constrained first, then local search.

- Candidates: 8 positions around the element (sides centred and slid, corners) at 1/32", 1/8" and 1/4" with no
  leader; at 3/8" and 1/2" with a leader; on the element itself when it is bigger than the tag. A TYP. row's
  block (tag + note) is tried on every member. Clean Up also keeps the tag's current spot as a candidate (a small
  bonus to stay).
- Hard rules: inside the annotation crop; inside the element's room (wall-hung items: the room they face; doors
  and windows: none); clear of dimension text, notes and other tags; no tag on a dimension line (a leader may
  cross one); a leader crosses no room boundary, no text or tag and no other leader; at most 1/2" away.
- Cost: 10 per paper inch away; leader 2 + 4 per inch; 0.4 per 1/32" cell of model linework under the tag (the
  plan's real lines: wall faces, fixture / door / equipment geometry as drawn, not boxes); 0.1 per step down
  right / above / left / below; 3 when the tag is nearer another element of the same kind than its own.
- Nowhere allowed: the tag stays on its element and is listed "needs a hand", rather than sent far away.
- W/C plan, the 31 tags from section 14.1, Clean Up plan read-only: in the wrong room 5 -> 0; 1/4" or more away
  10 -> 5; farthest 0.91" -> 0.5"; leaders 8 -> 2; linework under tags 149 -> 102 cells.

### 15.1 Walls, stacked TYP., slides and a leader fallback (2026-12-10)

- Spots slide along every side in 1/16" steps (about 3x the spots of the first version).
- A TYP. block has two shapes: note right of the tag, or note under it (narrow stalls). Clean Up recognises both.
- Straight walls are hard obstacles: no tag on a wall, no leader across one. Angled walls stay in the ink grid.
- Room tags go through the placer, centred on their room point when it is free, never outside the room.
- Linework costs 0.4 a cell plus 4 for touching any at all, so one line through a tag is not "cheap".
- When no spot within 1/2" is clear of linework, leader spots at 5/8" and 3/4" are added.
- A tag with no allowed spot keeps the old ring move (off text and other tags) and is listed "needs a hand".
- Auto Tag ends with a second pass, as Clean Up: each new tag against where the others ended up.
- W/C plan, 36 tags re-placed: wrong room 0, leaders 0, farthest 0.39", linework under tags 81 -> 31 cells,
  no tag on a wall. Left for a hand: the Women's E55 TYP. (3'-1" stalls, every spot within 3/4" touches a toilet,
  partition or dimension) and the Men's PB-08 TYP. (the urinal side is taken by the "5 @ 3'-1"" string and EQ text).


## 16. Elevations and sections: the port (plan, 2026-12-10)

Same flow as plans: what the view must show, what is missing, place it, tag it, clean up, navigate. The engine
already works in 2D: an elevation or section is read in its own frame (`view_frame`: origin, right, up;
`to2d`), and its levels come in as datums with the grids (`read_datums`). Its requirements are already in the
rule tables (`elev_openings`, `accessory_heights`, `fixture_heights`, `device_heights`). What is plan-only:

- **Writing a string** (`revit_io.create`, `probe_reference`, `face_reference`): the line is built at the plan's
  z, and reference planes are probed in plan. In a frame, the line is `origin + x*right + y*up`, a level's
  reference is `Reference(level)` like a grid's, and a probe's direction is the frame's.
- **Reading**: walls and rooms are plan lines and loops. An elevation needs what it shows: floor, ceiling and
  roof lines (horizontal), wall ends and openings (their edges and heights), and items as boxes in the frame.
- **Preview, tags, Clean Up**: they read element and annotation boxes in plan X / Y.

### Phases

1. **Fix what is missing, in a frame.** `create` and the reference probes take the view's frame; levels join the
   datums a string can measure from. Then *Dimension the missing* works in elevations: each item's mounting
   height to the nearest level (edge items from their bottom or top), door and window heights, and their
   horizontal location to a grid. The check already lists them, so this closes the loop
   missing -> fix for elevations. Tests: a blank project with a level pair, a wall, a door and a wall-mounted
   item, in an elevation and in a section.
   *Done (2026-12-10).* `revit_io.create` and the probes work in the view's frame (`_n3`, `_pos`, `_pt3`); a
   level is a datum (`GetPlaneReference`); `coverage.suggest_frame` plans the strings; `check.dimension_missing`
   takes that path in elevations and sections, and the window's *Dimension the missing* is on there. Heights go
   to the family's own Bottom (sill) and Top (head) planes when they are within 3/4" of the box edge (the box
   takes in trim and frames), else the nearest plane across. Tested in a blank project, South elevation and a
   section: a window got level / sill / head and its place from the nearest grid, a door its place.
2. **Plan elevation strings like plan strings.** A level chain and the overall height at the side (the grid
   chain and overall logic with levels as a family), a string per opening (level, sill, head), mounting-height
   strings with TYP. for repeats, a horizontal chain of grids and opening edges at the bottom. Add string works
   in the frame too.
   *Done (2026-12-10).* `elev.plan` (pure) plans the level chain and overall, door / window heights (level,
   sill, head) and mounting heights, one per type and height with TYP., and the grids and opening sides along
   the bottom with the grids overall. `check.elevation_strings` reads what the check finds not located, takes
   doors and windows from their width, sill and head parameters (the box takes in frame and trim), leaves out
   types a TYP. string in the view already gives and strings whose references a dimension there already
   measures, and writes them (one undo). The window's Apply reads *Place N strings* on elevations and sections.
   Tested in a blank project, elevation and section: levels 12'-0", door 6'-8", windows 3'-0" / 3'-6" TYP.,
   across 10'-9" 2'-6" 5'-9" 2'-0" 4'-0" 2'-0" 7'-0" = 34'-0"; a second run adds nothing.
3. **Preview, tags and Clean Up in the frame.** Snapshot boxes and annotations read through `to2d`; clicking
   zooms through the frame; tags place by the same scoring with the frame's boxes.

Each phase stands on its own and is tested in a blank project before the user's model.
   *Done (2026-12-10).* Clean Up, tags and the preview read and write through the view's frame
   (`revit_io.box2d`, `at2`, `frame_of`, `_n3`): dimension texts (`dim_texts`), note boxes, obstacles, the ink
   grid (wall edges as the view draws them), the visible region, tag targets and moves. In elevations there are
   no rooms: "one per type per room" tag rules become one per type in the view; doors, windows, casework,
   specialty equipment, plumbing and electrical fixtures are tagged there (`tags.ELV`). Auto Dimension draws
   the elevation: walls and required items as outlines, levels and grids trimmed to what the view shows
   (`check.content_box`), the dimensions there and the planned strings - click one to leave it out; *Place N
   strings* places the rest. Elevation strings sit beside what the view shows, not at the crop's edge.
   Tested in a blank project, elevation and section: tags found and placed beside their door / window, Clean Up
   read 5 strings and 3 tags with their hosts, moved 2 texts, and a second pass moved nothing.

### 16.1 Dimension type (2026-12-10)

The window's *Dimension type* picker (bottom bar) sets the linear type every string is placed with in this
project (saved per project in the pyRevit config; *Default* = the rule set's type, else the project's
default). Beside it, *Select N other* selects the view's dimensions in another type, to change in Properties
(its tooltip lists them by type). `revit_io.find_dim_type` reads the pick; `dim_type_usage` reads the view.

### 16.2 Located in other views (2026-12-10)

A plan's required item counts as located by a dimension in another plan of the same level only when that
plan is at a larger scale, cropped, on a sheet, and sets things out: a construction or enlarged dimension plan
(walls, doors and items), or a furniture / equipment plan (items only, never walls or doors) - the same plans
`lean.deferred` leaves them to. Working copies, unplaced views, RCPs, finish and demolition plans count for
nothing (`revit_io.enlarged_dim_records`, `OWNER_PURPOSES`).

The window says where: items located only through another view are blue, their row reads "located - in
VIEW (sheet)", and the summary counts them. Picking one shows *Open VIEW*: it opens that view, zooms to the
item and selects the dimension. *Count other views* (on by default, lean) off makes the view stand alone:
everything must be dimensioned in it. For a drawing that must carry it all, *Copy N dimension(s) and their
tags here* copies those dimensions, and those views' tags of anything this view shows that is not tagged here
yet, into the view (Revit's view-to-view copy, one undo; `check.copy_from_views`); Clean Up then spaces them.

### 16.3 Phase, spacing and nudge (2026-12-10)

Everything follows the view's phase: only its rooms; existing walls drawn grey (references still), demolished
left out; only elements new in the view's phase are required, set out or tagged (`revit_io.is_new`,
`room_in_phase`, `tags_io.targets`). Discipline hints in view names match at the start of a word only
("CONSTRUCTION" is not structural).

Clean Up spaces strings in two passes: `tidy.respace` stacks strings that face the same way outward from what
they measure; `tidy.separate` then pushes apart any parallel strings over a common stretch still closer than the
spacing - strings facing each other or with an unknown side - half each, or all of it on the one not pinned.
Strings end to end on one line stay. For the last touch, the arrow keys nudge the picked string, dimension
text, tag or note by 1/16 in on paper (Shift: 1/4 in); presses add up and go to Revit once they stop, as one
undo, and Clean Up leaves the item there.

## 17. Manage Annotations: room and door numbers

Clean Up Annotations is now **Manage Annotations**: the same window, plus room and door numbers for a plan's
level (`numbering.py` pure, `numbering_io.py` Revit).

- **Street.** The corridor is the street: a room named corridor / hall / hallway / aisle / circulation /
  passage / gallery / concourse (at the start of a word), else the room most rooms open off.
- **Base.** The level's base number: the first number in its name (LEVEL 01 -> 100, L2 -> 200), else its
  place among levels with rooms. Editable in the window. The street takes the base number.
- **Left odd, right even.** The walk starts at the street's entrance (its widest outside door) and runs along
  its long side. A room opening off it on the left takes the next odd number (101, 103...), on the right the
  next even one (102, 104...), in the order the doors come along the walk. A room reached only through another
  follows it on the same side. Rooms no door reaches come last, in reading order.
- **Keep room numbers** instead: rooms are left as they are and the doors follow them (syncing marks after a
  room is renumbered by hand).
- **Doors.** A door belongs to the room it leads into from the street side (an outside door to its one room).
  The room's main door - the one it is entered by, widest first - takes A (101A), the others B, C... by
  distance from it (no I or O). Doors with no room are left alone; doors built before the view's phase keep
  their marks unless "Existing doors too" is on. Mark and Number vary per group copy, so doors and rooms in
  groups are numbered too.
- **Write.** One undo, two passes (temporary values first), so numbers that swap never clash; a mark another
  door already has is listed as a clash before Apply.

### 17.1 Markers, wrapped notes and room between annotations

- **Markers** (`tidy_io.markers`). Elevation markers and each end of a section line (its head and tail) are
  "heads": no tag, note or dimension text sits on one, and a dimension string running through one moves
  outward off it (`tidy.off_marks`), then strings are spaced apart again. Section lines and callout outlines are
  "lines": text and tags step off them only when a clear spot is within 3/16 in, like walls. Markers never move.
- **Text notes** are measured with their wrapped lines (`textfit.wrapped_lines`: words wrapped at the note's
  width, by a per-character width estimate and the type's width factor), not one line per paragraph.
- **Between annotations** tags and notes keep 3/32 in on paper (`annot_gap_in`); walls keep the placer's own
  1/32 in, so wall tags stay against their wall.

## 18. Wall ends and openings along a wall (`planner.wall_ends`)

With a partition or callout rule on, every wall line is also located along its run:

- **Lines.** Walls on one line - collinear walls, and walls whose faces touch (a tile finish on its partition) -
  share it. Curtain walls join lines too; they stop other walls' ends and carry their doors and panels, but
  are not measured to.
- **What is located.** Each free end (an end face Revit has - `revit_io._end_faces` - that does not sit in or
  against a wall across or continuing the line; a wall running alongside does not count), and both edges of
  every door, window and curtain wall door / panel on the line (`read_wall_openings`; curtain panels by their
  origin and panel width, as their box takes in the swing). Exterior walls' openings stay on the exterior
  strings; with the locate-everything engine on, only curtain wall openings are added (it locates the rest).
- **Bays.** Walls across the line split it into bays; each bay with something to locate gets one string, from
  the finish face of the wall across behind to the one beyond, so no string runs through a wall.
- **Placement.** The string runs one string offset off the assembly, on the side the walls across reach into.

Free ends come from the wall's own geometry: Revit removes the end face where walls join, so a joined end
has none.

### Curtain walls and storefronts: the total opening only (2026-12-10, changed 2026-12-11)

A door or panel in a curtain wall is not located by its own edges (that measures the mullions: 2 1/2" slivers).
The curtain wall's ends - the outer faces of its border mullions, which hold a dimension - give the total
opening on the line's string. Since 2026-12-11 (the user's decision) that is all: no bay count and no
grid-to-grid string; the storefront shop drawings set out the mullions.

## 19. Casework to the nearest wall faces (`planner.casework_dims`)

With a partition or callout rule on (and the locate-everything engine off), casework is located:

- **Units.** Pieces that touch or overlap (base cabinets in a row, the countertop on them) are one unit,
  measured to its outer edges; joints between pieces are not dimensioned.
- **Backed units** (a wall within 1' behind; in a corner, along the longer side): units on the same wall share
  one string along their fronts - the wall across behind the first, each unit's ends, the wall across beyond.
  A wall across more than 6' beyond the far end is left off when the near one locates the run; a single unit
  wall to wall gets no run string. One depth string, wall face to front edge, per depth.
- **Free-standing units:** along each axis, the nearest wall face across that axis to the near and far edges,
  on the side with more room.
- **References** (`"cedge"`): the family plane at the edge, else the face there, else the family's own plane
  within 3" (doors and pulls stand proud of the box), else its Left / Right plane. Extents come from the
  solids: a cabinet's box also takes in its door swing lines.

Blank project: cabinet 2'-6" with 1'-6 1/2" to each wall across, depth 2'-0". Level 01 preview: 25 pieces in 4
units, 8 strings.

## 20. Finish plans: tile set-out and floor finish edges (`planner.tile_dims`)

On a finish plan (view name with FINISH), floors whose top layer material has a model (tile) pattern are set out:

- **Tile grid.** Per floor and pattern direction, one string from the wall face at the floor's edge to the first
  full joint off it: where the grid falls, i.e. the cut at the wall. The tile size is in the pattern; lean, so no
  more joints are dimensioned.
- **Floor finish edges.** An edge that is not under a wall (more than 3" off any wall face across it) is a
  transition to another finish: one string from the nearest wall face across to it. Where two floors meet,
  one string.
- **References.** A pattern line is the floor's top face reference + `"/k"` (stable representation). Line k of
  grid g: k = 2j + g, j = 0 the pattern's origin line, j = 2m and 2m + 1 the lines m steps either side (which
  side is which depends on the grid). `revit_io.read_tile_floors` finds where the origin line falls and the
  step by measuring k = g and k = 4 + g from a floor edge with throw-away dimensions (rolled back); a grid
  parallel to the measuring line reads -1 and is skipped. Floor edges are the slab's vertical faces.

Blank project (12" x 24" pattern, room 20' x 12', floor ending mid-room): wall to first 12" joint 9 1/2", wall to
first 24" joint 1'-10 3/4", floor edge 7'-9 1/2" from the far wall - all real dimensions. Level 01 finish plan
preview (edges only - measuring the pattern needs throw-away dimensions, not made in the project): 6 tile
floors, 6 edge strings.

## 21. Linked models (`revit_io.LinkedElem`)

Grids, walls, doors and windows, structural columns and framing, and any family a rule reads from a loaded Revit
link the view shows are dimensioned like the host's own. A hidden or unloaded link is skipped.

- **Which elements.** Revit's host-view-plus-link collector. Where it finds nothing (a view Revit has not drawn
  yet), the link's elements inside the view's crop and view range are used instead. Linked grids are datums:
  all of them are read. A linked grid on the same line as a host grid (copy / monitor) is left to the host's.
- **Ids.** A linked element's id is `(k + 1) * 10^12 + its id in the link` (link k in the view). Strings,
  rows and planned references use that id. `revit_io.element(doc, id)` finds the element from it.
- **Geometry and references.** Points, directions and boxes are moved into host coordinates with the link's
  transform. Every reference is the link's own one made a link reference (`CreateLinkReference`). A linked
  grid needs its line's reference (`<link ref>:0:LINEAR`): its plain `Reference(grid)` cannot hold a host
  dimension. Wall core faces are `{UniqueId}:-9999:{idx}` read in the link, then made a link reference.
- **Phases.** A linked element is judged in the link's phase with the view's phase name (Revit's default phase
  mapping). With no such phase, it counts as new.
- **Coverage and Dimension Check.** Linked items a requirement row asks for (partitions, exterior openings,
  columns, footings, fixtures...) are required like the host's own, in plans. A dimension's link reference counts
  for the linked element it measures (`revit_io.ref_id`: the same synthetic id), in this view, in other views
  and for "already dimensioned" (TYP. and n @ spacing notes included). Linked grids are datums, in plans and, as
  the vertical line where their plane cuts the view, in elevations and sections. A linked element of a shared
  category with no discipline is left out, not listed as unsure: its discipline is set in its own model.
- **Curtain walls, casework, tile floors, panels.** Read from links too. A linked curtain wall's mullion faces
  and grid lines, a tile floor's edge faces and pattern lines (`tile_line_ref`: the top face's stable
  representation + "/k" parsed in the link, then made a link reference) and a toilet partition's faces are the
  link's own references, their positions moved into host coordinates.
- **Picked by hand, selected, zoomed to.** Add string takes linked walls, grids and items. `revit_io.element`
  finds a linked element again from its id alone (link k = id // 10^12 - 1), so a later run (Apply) needs nothing
  read before. Clicking a linked item selects it by its link reference (`Selection.SetReferences`).
- **Not from links:** linked grid ends are not moved to make room for strings; they belong to the link.

Core face index, host and linked walls: Revit numbers only the layer boundaries its geometry keeps. A rainscreen
wall's outer layers have none, so the index worked out from the layer list can miss. The worked-out index is
tried first, then every other boundary, each checked with a throw-away dimension, once per wall type and side.

Blank project with Snowdon Towers Structural linked (Structural rules): 15 linked grids, 4 grid chains, 4
overalls, 2 off-grid column strings, all on linked references. With Snowdon Towers Architectural (Architectural
rules): 191 linked walls, 28 openings, 88 strings, none failed. Core faces found for every wall type except the
soffit beam wraps.

Coverage, the same projects: Structural, 15 linked datums; the linked column not located before, located both
ways after. Architectural, 133 linked partitions and exterior openings: none located before, 110 after the 88
strings. A new elevation reads the linked grids as datums (9 of 11, 18 of 18).

Curtain walls, tiles, casework, hand picks, the Architectural sample: 24 linked curtain walls (12 grid lines),
5 linked tile floors with their pattern lines found, 2 strings picked by hand on linked grids and a wall placed;
on its L4 (an enlarged plan at its height), 65 linked casework items read and 35 located by 132 callout strings,
none failed. The sample has no toilet partitions: linked panels are not tested yet.
