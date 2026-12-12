# Auto Dimension — guide

**ODI tab → Documentation → Dimensions → Auto Dimension.** It plans the dimension strings a view needs and
shows them over a drawing of the view before anything is written. Nothing changes in the model until **Apply**,
and Apply is one undo. Shift-click runs the quick rule picker without the window.

The rules are in [01_Rules.md](01_Rules.md), the window in [02_Assistant.md](02_Assistant.md), and how strings
are chosen in [03_Engine.md](03_Engine.md).

## What it dimensions

| View | What it places |
|---|---|
| Floor plans | Grids (chain and overall), exterior strings 1-3, partitions, doors, columns, items to the nearest grid; CLEAR across egress rooms; mains (pipe 4" and up, duct 12" and up) centreline to grid; one typical-door note; ± on existing only; curtain walls total opening only |
| Enlarged plans | The same from the callout's datum wall, plus stairs (run edges, first nosing) and shafts (face to face) |
| Roof plans | Roof edge outside to outside, parapet width, drains, overflows, curbs, equipment, skylights, hatch, ladder, walk pads, crickets, roof piping |
| Reflected ceiling plans | The ceiling grid from the finish wall face; lights by tile count as text ("3 TILES") |
| Structural plans | Off-grid beams, beam systems ("@ 6'-0\" O.C."), cantilevers, slab edges and openings, in the project's structural dimension style |
| Demolition plans | Partial demolition extents to grid |
| Elevations, sections | Opening and mounting heights; ceiling heights, top of parapet / roof, shelves (checked against the 15"-48" reach range), light clearance, top of steel, bearing, equipment; wall jogs in sections |
| Curved grids and walls | Arc grids radially, radial grids by angle; curved walls by radius |

Dimensions already in larger-scale views (enlarged plans, plan details on a sheet) count as shown: they are not
repeated. Rooms are read from the architectural link when the host model has none.

## Using the window

1. Open the view, click **Auto Dimension**. The discipline comes from the view; change it at the top.
2. Tick the rules on the left. The preview replans at once.
3. Edit the plan on the drawing (all pending until Apply):

   | To | Do |
   |---|---|
   | Pan / zoom | Drag / wheel |
   | Select a string | Click it; Ctrl+click adds; Ctrl+drag boxes an area; Esc clears |
   | Leave strings out | Select, then Delete (Delete again puts them back) |
   | Move a string | Select one, drag it across its line |
   | Set the datum | Click a wall corner (both walls), or right-click a wall |
   | CLEAR across a room | Click the room |
   | See what locates an item | Click its marker; hover a string for what it measures to |
   | Add a string by hand | Add string, click what it measures to, Done |

4. **Apply** places it all (one undo); **Apply selected** places only the selected strings. Tick **Reconcile
   existing** to move, de-duplicate and correct the dimensions already in the view as well; every change is
   listed.
5. **Verify only** places nothing: it reports what the view's dimensions locate and what is off.
6. **Dimension it** (a row on the right) places one item's missing directions.

**Settings tab:** every setting, in groups. *Save preset...* keeps them (and the rules and window choices) in the
project; the saved preset is used by the window and by shift-click. **Raster underlay** (Show list) puts an image
of the view under the drawing; off by default.

If the model changes while the window is open, an **Out of date** banner asks for Refresh before Apply.

## Hand test (not yet run by hand)

The window's gestures are checked offline but not yet by hand in Revit. In a copy of a project, on a floor plan:

- [ ] Click a string: it highlights and the status bar lists what it measures to.
- [ ] Ctrl+click a second string; Delete: both grey out; Delete again: back.
- [ ] Ctrl+drag a box over part of the plan; Apply selected: only those strings are placed.
- [ ] Select one string and drag it outward; Apply: it lands at the new offset.
- [ ] Click where two walls meet: both become datums and the plan redraws.
- [ ] Click a red marker: the strings that locate it (if any) highlight.
- [ ] Settings tab: change "First string from the building"; the preview moves. Save preset..., close, reopen:
      the preset is selected and the value kept. Take out removes it.
- [ ] Tick Raster underlay: the view's image appears under the drawing (crop on).
- [ ] Move a wall in Revit with the window open: the Out of date banner shows.
- [ ] Make an edit, close the window: it asks before dropping the edit.
- [ ] On a section: Add string, click a level and a fixture, Done; Place: the string is placed.
