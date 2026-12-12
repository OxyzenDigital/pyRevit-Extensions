# Auto Dimension — ODI Rulebook

The rules the **Auto Dimension** button follows. Code lives in `ODI.extension/lib/autodim/`; the values
below are in `rules.py`. Status: **agreed 2026-12-09; the user's 15 answers of 2026-12-11 are built** (sections 6a-6g, marked
"decided 2026-12-11").

Background: AIA Best Practices, *The lost art of dimensioning* (Schmalz) — dimension from the column lines,
round to 1/2", open strings, locate each element once per direction, fewest strings.

---

## 1. Which rule set a view gets

1. **ODI Dim Rules** (view parameter, text) — if filled in, it decides: `Architectural`, `Structural`,
   `Mechanical`, `Electrical`, `Plumbing`. This is how automation runs without questions.
2. Otherwise, a plan **dedicated to one discipline** (view Discipline / Sub-Discipline / name) follows that
   discipline's rules.
3. **Coordination views** (or anything unclear): the user is **asked** which rules to apply, and can save the
   answer to *ODI Dim Rules* on the view (the tool offers it; shift-click to change it later).

The three ODI Dim parameters are in the ODI shared parameter file (`odishared/params.py`) and are added to the
project the first time Auto Dimension runs: *ODI Dim Rules* on views, *ODI Dim Clear* on Rooms, *ODI Dim Datum*
on walls.

## 2. Scale decides how much detail

Typical ODI plans are 1/4"; larger buildings are 1/8" or 1/16". All of those are **Plan** tier.

| Tier | Views | Exterior | Interior |
|---|---|---|---|
| **Small** — smaller than 1/16" (key plans) | `scale > 192` | Wall edge to wall edge and overall; **openings not dimensioned** | None |
| **Plan** — 1/16", 1/8", 1/4" | `scale <= 192` | Three strings (§3) incl. column to openings and opening sizes | Partitions to datum / grid |
| **Enlarged** — a view that refers back to a **parent view at a smaller scale** (callouts) | parent scale > view scale | Three strings | From **one side of the datum wall** (§5) |

## 3. Exterior strings (outside the building, inside to outside)

1. **First (innermost): openings and details** — opening sizes, column to opening.
2. **Second: edges** — wall edge to opening, and the corners / jogs that form the exterior.
3. **Third (outermost): overall** — visible extent to visible extent, so the strings tally.

4. **Grid strings outside the overall** — grid chain, then the overall grid dimension. Grid ends and bubbles
   move out to make room, and no string bleeds past the **title block edges** when the view is on a sheet.

**Which side, and from what.** Each wall and opening is dimensioned on the side it faces, from its nearest datum:

- The **main strings** sit just outside the side's outermost face and take everything within **reach** of it
  (`reach_in`, 1" on paper: 8'-0" at 1/8", 4'-0" at 1/4"). A shallow jog or bump-out still reads from the main strings.
- A run of wall **deeper than reach** gets its own **short strings** just outside its own face, between the
  walls it meets. Examples are a recessed leg, the inside of a notch or U, and the flank of a bump-out. Its witness lines never cross the plan to
  the far side.
- **Nothing is measured whose witness line would cross another wall.** A short string's witness lines only need to
  reach that string, so a window facing into a notch is dimensioned inside the notch.
- The **overall** runs between the outermost corners whose witness lines reach it without crossing a wall.
- A short string that only measures between corners is dropped when a parallel string already has the same points.
  For example, the two sides of a notch measure the same depth: it is kept once, on the side with the opening.

Strings are **chain** dimensions wherever possible, spaced `string_gap_in` apart on paper. When the view is on a
sheet, the title block's drawing area (less `tb_margins_in` - set the title strip width there) and the annotation
crop are the limit: the spacing tightens to fit, never below `min_spacing_ratio` (60%); strings that still don't fit
are placed and reported, so the viewport or crop can be moved.

## 4. What a dimension measures to

| Case | Reference |
|---|---|
| Walls, default (framing layout) | **Core boundary** (face of stud / face of masonry / face of concrete) |
| Egress corridors, stairs, accessible toilet rooms, spaces with strict clearances | **Finish face to finish face** |
| Any string that uses finish faces | The **first string carries the note `CLEAR`** on the dimension |
| Columns, grids | Centerline |
| Openings | Per tier: size + location (Plan / Enlarged) |

Strict-clearance spaces are found from: Room name (CORRIDOR, EXIT, STAIR, TOILET, RESTROOM, ...), ODI
clearance zones in the room, or an override on the Room (*ODI Dim Clear*, yes/no).

## 5. Where a string starts (datum)

1. **The nearest exterior wall the string meets** — each string starts at the exterior wall it crosses before its first partition (core exterior face), so a string never runs out through open air past a bump-out to reach the far corner. In a plain rectangle that is the **bottom-left** building corner, so every string in that direction starts there.
2. If that is not possible, the **nearest grid line**.
3. **Callouts / enlarged plans**: from **one side of the datum wall** (marked *ODI Dim Datum* on the wall, or the
   longest core wall of the room).
4. Not every wall ties to the building grid; a wall that does not is located from the datum, not forced to a grid.

## 6. MEP

| Discipline | What | Measured to | From |
|---|---|---|---|
| Mechanical | Equipment | **Edge** of equipment | Two references (one per direction) |
| Mechanical / Plumbing | **Roof penetrations** (roof plans): vents, RTUs, fans | Center | Two references |
| Mechanical | **Roof curbs** (roof plans): ODI Item Key `curb` or "CURB" in the name | **Edge** nearer the grid | Two references |
| Plumbing | Fixtures | **Center** of fixture | Two sources (one per direction) |
| Plumbing | **Floor drains, floor sinks, cleanouts**: ODI Item Key `floor_drain` / `floor_sink` / `cleanout` or the name, in any category they are modelled in (fixtures, accessories, pipe fittings, generic models) | **Center** | Two sources |
| Electrical | Equipment | **Edge** | Two references |
| Electrical | **Lights** (lighting plan / RCP) | **Center** | Two sources |
| Mechanical | **Duct mains**: the larger side 12" and up | **Centreline** to the nearest parallel grid, one string per run | One reference |
| Plumbing | **Pipe mains**: 4" diameter and up, underground included (floor and roof plans) | **Centreline** to the nearest parallel grid, one string per run | One reference |

Mains: straight, level pieces only; collinear pieces with a fitting between them are one run, dimensioned once
across its longest piece. No inverts. Revit gives a centreline to dimension to only for mains in the host model:
a linked main is reported, not dimensioned.

## 6a. Architectural roof plans (decided 2026-12-11)

| What | Measured to | Rule |
|---|---|---|
| **Roof edge**, outside to outside, each way | The roof's outermost vertical edge faces | `arch_roof_edge` |
| **Crickets** (a roof named cricket / saddle) | Size each way, and the edge nearer a grid to that grid | `arch_roof_edge` |
| **Parapet / coping width** | Face to face across the wall, once per width; TYP. when more than one wall has it | `arch_parapet` |
| **Roof drains, overflows, vents (VTR), ladders, scuppers, downspouts** | **Center** to grid | `arch_roof_points` |
| **Curbs, skylights, walk pads, roof hatch** | **Edge** nearer the grid | `arch_roof_edges` |
| **Roof equipment** (RTUs, fans, other mechanical equipment) | **Edge** nearer the grid | `arch_roof_equipment` |
| **Roof piping runs**, any size | **Centreline** to grid | `arch_roof_pipes` |

Items are found by ODI Item Key or name, as the MEP rules are. Ridges and valleys are not dimensioned. A
glazed roof's curtain grid is not dimensioned (the skylight is, by its edges).

## 6b. Notes instead of strings (decided 2026-12-11)

- **Typical doors.** A door whose jamb is 4" from the finish face of the wall it is next to (or 6", allowing a
  2" frame) gets no string; the plan gets one note, **DOORS 4" FROM ADJACENT WALL U.N.O.**, at the lower left
  inside the crop (once per view). Doors at any other distance are located as before.
- **± on existing.** A segment that ends on an existing wall (to remain) reads with ± after its value.
  Nothing else gets it, and the tool never writes VIF (left to the user).
- **Curtain walls and storefronts**: the total opening only (03_Engine.md).

References are the datum (§5) first, the nearest grid second, and a core wall face when it is closer and in
the same room.

## 6c. Stairs, shafts, demolition (decided 2026-12-11)

- **Stairs** (enlarged plans only, `arch_stairs`): each straight run's side edges, from the nearest grid,
  across the foot of the run (where it starts and how wide it is), and its **first nosing** (the first riser
  face; the first tread's nosing when the risers are open) to the nearest grid across the run. Winders and
  curved runs are left out. Overall plans leave stairs to the enlarged stair plan.
- **Shafts** (enlarged plans only, `arch_shafts`): shaft openings and rooms named shaft. The wall faces around
  the shaft, finish face to finish face each way, from the nearest grid. A shaft with no walls round it is
  reported.
- **Partial demolition** (demolition plans, `arch_demo`): a demolished piece of a wall that otherwise stays,
  its ends along the wall, from the nearest grid across the line. A wall demolished entirely is shown, not
  dimensioned.

## 6d. Structural plans (decided 2026-12-11)

- **Dimension style:** the project's linear dimension type with STRUCT (or S-) in its name, unless one is
  picked in the window.
- **Beams** (`str_beams`): centre plane along the length to the nearest parallel grid. A beam within 1/8" of a
  grid needs none.
- **Beam systems:** located once, by the beam nearest a grid, with "n @ s O.C." below when the spacing is equal.
- **Cantilevers:** a beam end with no column, wall or other beam within 1'-0" is a cantilever. Its free end
  is dimensioned from the nearest grid along the beam, with **CANTILEVER** below.
- **Moment and cantilever connections:** shown by Revit's own symbols (the beam's moment connection). The
  report counts them, and lists cantilevers with no Cantilever Moment set, for the engineer to look at.
- **Slab / deck edges** (`str_slab_edge`): each way, one string: nearest grid, edge, edge, nearest grid.
  **Openings in the slab** (sketch holes and openings cut in it) are located from the grid and sized at the
  slab faces round them. "On the grid" for structure is 1/8" in the model, not on paper, so a deck edge 9"
  past the grid is always dimensioned.

## 6e. Reflected ceiling plans (decided 2026-12-11)

- **Ceiling grid** (`arch_ceiling_grid`, `elec_ceiling_grid`): a ceiling whose finish has a model pattern
  (acoustical tile) is set out from the nearest finish wall face, to the first full joint off it. There is one
  string per grid direction, the same way tile floors are set out.
- **Lights in a gridded ceiling** are located by **tile count**, as text, not by strings. Each row of lights is
  counted from the first full joint ("3 TILES"), then light to light. The lights' own strings leave them out.
- **On a line or in a tile:** by its type. Linear, slot, strip and pendant fixtures sit on a grid line; lay-in
  troffers and downlights sit in a tile's centre. A light that does neither (within 1") is reported and is not
  counted: it keeps its strings, like a light in a plain ceiling. One tile reads "1 TILE".
- Lights in a ceiling with no pattern (gypsum board) keep their strings from two sources.

## 6f. Elevations and sections (decided 2026-12-11)

Besides what the requirements table locates (openings, mounting heights), each discipline gives these heights
from the level below. There is one string per kind, type and height; more of the same get TYP.

| Discipline | Heights | Label |
|---|---|---|
| Architectural | Ceiling underside (ceilings at more than one height show the jog) | CLG. |
| Architectural | Top of parapet walls (type name has PARAPET); top of roof | T.O. PARAPET, T.O. ROOF |
| Architectural | Shelves (name has SHELF), checked against the reach range | T.O. SHELF |
| Architectural, Electrical | Clearance under lights | CLR. |
| Structural | Top of beams; a wall a beam bears on, its top | T.O.S., BRG. |
| Mechanical | Equipment bottom, and its top when it is over 4 ft tall | |

- **Reach range:** a shelf whose top is over 48" above the floor, or that sits entirely under 15", is reported
  (ADA 2010 308.2 forward reach and 308.3 side reach).
- **Wall jogs** (sections): walls the section cuts whose faces step by no more than 2 ft get a face-to-face string
  along the bottom.

## 6g. Curved grids and walls; links; other views (decided 2026-12-11)

- **Arc grids:** concentric arc grids get one string along a radial line, arc to arc (Revit measures concentric
  arcs radially). Straight grids through the arcs' centre (radial grids) get an angular string between each pair
  next to each other, just outside the outermost arc. It needs an angular dimension type in the project.
- **Curved walls:** their radius, to the interior face (the exterior face when Revit takes no radius there).
- **Rooms from the architectural link:** when the host model has no rooms on the view's level, the rooms of the
  links the view shows at that level's height are read instead (CLEAR strings, room names).
- **Linked grid ends** that sit inside the strings are reported ("To look at"), not changed: they are the link's.
- **Already shown elsewhere:** dimensions in larger-scale plans of the level on a sheet count (construction,
  enlarged, furniture plans), and so do **plan detail views** (detail callouts looking down, cut between this level
  and the next) on a sheet. Schedules and drafting views do not: they reference no model.

## 7. Space and clearing the path

Priority for space on the sheet, highest first:

1. **Dimension strings** — first choice of space.
2. **Grids** — grid ends / bubbles move out to make room for the strings.
3. **Annotations** (tags, text, keynotes) — give up their place and **scoot over** out of the string's path.

Before placing, every string is checked against the others and against tags / text so nothing overlaps.
Strings are spaced evenly (see `string_gap_in`).

## 8. Always

- Round to **1/2"** (1/4" only where stated); no 1/256" values.
- **Chain** strings; one string per direction per element; don't repeat what enlarged plans, schedules or
  details already show.
- Re-running adds nothing already dimensioned; one undo takes a run back.

---

## Decisions (2026-12-09)

- **A.** Grid strings go **outside the overall**, kept inside the title block edges.
- **B.** Finish-face note: **CLEAR**.
- **C.** 1/4", 1/8", 1/16" plans are all Plan tier; enlarged = a view whose parent view is at a smaller scale.
- **D.** Building corner: the tool picks the bottom-left exterior corner.

## Build status (2026-12-11)

| Piece | Status |
|---|---|
| Grid chain + overall, outside the building overall; grid ends move out to make room | Built, tested in Revit 2027 |
| Exterior strings 1-3 on every facade, core exterior face references | Built, tested in Revit 2027 |
| Locate-everything engine with themes (`03_Engine.md`): candidates on lanes, greedy weighted cover from the nearest allowed datum, merged and lane-aligned strings; doors in partitions and columns included | Built, tested in Revit 2027 |
| Assistant window (Auto Dimension button): preview over a plan backdrop, rule / string / room / datum choices pending, coverage after Apply, one-undo Apply (see 02_Assistant.md section 10) | Built, tested in Revit 2027 |
| Exterior: nearest side within reach, short strings for deep walls, no witness line across a wall, overall between visible extremes, repeated depths dropped | Built, tested in Revit 2027 |
| Elements center to nearest grid (columns, plumbing fixtures, lights, roof penetrations) | Built |
| Roof curbs edge to grid (`mech_curbs`); floor drains, floor sinks and cleanouts by their own rule (`plb_drains`), left out of the fixtures rule; a rule takes items by ODI Item Key or name (`Rule.keys` / `words`, `not_keys` / `not_words`) | Built, tested in Revit 2027 |
| Title block edge (and annotation crop) check: spacing tightens to fit, down to 60%; what still doesn't fit is reported | Built, tested in Revit 2027 |
| Tags, text, room / area / space tags scoot across a string: **outward** (away from the building) unless that leaves the title block, then the shorter way; moved tags don't land on each other; pinned ones stay | Built, tested in Revit 2027 |
| Interior partitions: chain strings from the exterior wall each string meets before its first partition (core exterior face; the bottom-left corner in a plain rectangle), else the nearest grid; each partition located once per direction, to the stud / core face looking toward the datum; walls in line with one already located are not repeated; strings sit midway between the walls they run along, inside the crop | Built, tested in Revit 2027 |
| Callouts (enlarged plans): same strings from one side of the datum wall (*ODI Dim Datum*, else the longest wall), the side facing the room | Built, tested in Revit 2027 |
| CLEAR: egress / clearance rooms (name words or *ODI Dim Clear*) get finish face to finish face across the room with **CLEAR** below the dimension; corridors (2:1 or longer) only their width | Built, tested in Revit 2027 |
| Structural walls (Structural rule set): same strings, only walls marked Structural | Built |
| Requirement check (was the **Dimension Check** button; now in Auto Dimension: plans in the window, elevations and sections as a check-only view, *Set discipline of unsure elements* button): what the plan / elevation / section type requires (`rules.REQUIREMENTS`), covered / one way / missing per item; a dimension, a grid or level the item sits on, or an enlarged plan that shows it counts; then dimension the missing (centers to nearest grid), select it, or mark the discipline of unsure elements | Built, tested in Revit 2027 |
| Discipline of shared categories: *ODI Discipline* (element), *ODI Family Discipline* (written into the family), ODI Item Key; category otherwise (see `02_Assistant.md` §4a) | Built, tested in Revit 2027 |
| Equipment edges (mechanical, electrical, plumbing equipment; interceptors and water heaters in Dimension Check): one dimension per grid direction, from the nearest grid to the **nearer edge**; an edge on a grid needs none; the line runs just past the unit. Edges are the family's **Left / Right / Front / Back** reference planes when it has the pair, else its **outermost faces**; each is checked with a throw-away dimension, and a dimension Revit drops after regenerating is reported, not counted. Elements marked for another discipline are left alone | Built, tested in Revit 2027 |
| Pipe / duct mains (4" pipe, 12" duct and up) centreline to grid; arch roof plans (edge, parapet, drains, curbs, equipment, skylights, hatch, ladder, pads, crickets, roof piping); the typical-door note; ± on existing; curtain walls total opening only | Built, tested in Revit 2027 |
| Doors in partitions, edges to a wall face or the corner datum (no grid) | Built in the locate-everything engine (03_Engine.md) |
| Ceiling grid set-out and tile counts on reflected ceiling plans; elevation / section heights (ceilings, parapet, roof, shelves and reach range, light clearance, top of steel, bearing, equipment, wall jogs) | Built, tested in Revit 2027 (wall jogs checked offline only) |
| Stairs (run edges, first nosing) and shafts on enlarged plans; partial demolition extents; structural beams, beam systems, cantilevers, slab edges and openings, structural dimension style | Built, tested in Revit 2027 |
| *ODI Dim Rules* (views, text), *ODI Dim Clear* (Rooms, yes/no), *ODI Dim Datum* (walls, yes/no): ODI shared parameters with fixed GUIDs, added to the project the first time the tool runs; after a discipline is picked the tool offers to save it to the view | Built, tested in Revit 2027 |

Core faces: Revit's API has no core-face reference; the tool uses the `<wall UniqueId>:-9999:<n>` references the
dimension tool itself picks, works out `n` from the wall type's layers and checks it once per wall type with a
throw-away dimension. A wall type that does not check out is dimensioned to its exterior face and named in the
report.
