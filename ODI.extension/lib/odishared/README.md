# odishared

Pieces any ODI tool can reuse. Nothing here depends on a particular tool.

## UI kit (`ui/`)

The window every tool shares (`docs/UI_STANDARD.md`): `ui.theme.apply(win)` for the look, light or dark as Revit;
`ui.form.Form` for the settings column (with `anchor` rows); `ui.severity` and `ui.checks` for the Checks list;
`ui.review` for markers on the preview and select-and-zoom in Revit; `ui.window` for one modeless window per tool and
work sent to Revit. Offline check: `dev_tools/verify_ui.py`.

## Moving a room's walls (`roomwalls.py`)

Step 5 of `docs/LAYOUT_STANDARD.md`: the room is too small, and one of its walls can go out.

```python
from odishared import roomwalls as RW
sides = RW.read(doc, room)                  # each: label, a, b, out, fixed (why not), limit and why, effects()
sides = RW.move(doc, room, [(sides[1], 0.5)])   # feet; after the user confirmed, inside the tool's TransactionGroup
```

`move` reads the room again and undoes itself when the outline is not the one planned; ValueError says why, for the
user. Sides that face a direction: `roomoutline.facing(sides, dx, dy)`. Offline check: `dev_tools/verify_roomwalls.py`.

How little they have to move for a layout to pass: `leastmoves.find(ok, tops, pairs)`, where `ok(moves)` is the tool's own
test of the room with `{side: inches}` moved out. Offline check: `dev_tools/verify_leastmoves.py`.

## Identification parameters (`params.py`)

Instance project parameters, bound to the model categories in `item_categories()`
(equipment, plumbing, mechanical, electrical, lighting, fire alarm, furniture, casework, generic models, doors...):

| Parameter | What it holds |
|---|---|
| ODI Item Key | What the element is: `fryer`, `hand_sink`, `clearance`... Tools write it; type it on your own families so the checks recognize them. |
| ODI Item Source | The tool that placed it (`Commercial Kitchen`, `ADA Restroom`). Empty: placed by hand. |
| ODI Item Parent | Element Id of the item it belongs with (a suppression cabinet's hood). |
| ODI Item Offset | Where it sat from that parent when placed: `dx, dy, dz, turn` (inches, degrees) in the parent's axes. |
| ODI Restroom ID | The restroom the element belongs to (ADA Restroom only; also on walls, floors, ceilings, pipes and Rooms, see `adarestroom/track.py`). |
| ODI Family Item | What item a family is (`wc`, `lav`, `tp`...). A type parameter inside the family, written by Prepare Family; it is not bound in the project. The restroom tools recognize the family by it. |

```python
from odishared import params as P
P.ensure_item_params(doc, app)          # binds them (own transaction unless one is open)
P.stamp(inst, "grab_bar", u"ADA Restroom")
key = P.get_text(elem, P.ITEM_KEY)
```

All definitions live in `ODI_SharedParameters.txt` (group `ODI`, fixed GUIDs). Load that file in Revit
(Manage > Shared Parameters) to put these parameters on a tag label or in a schedule by hand.

## Units (`params.py`, `units.py`, `unitselect.py`)

A placed unit (walk-in cooler, restroom, kitchen) is not a Revit group. Everything it is made of carries `ODI Unit ID`
(`WIC-...`, `RR-...`, `CK-...`) and `ODI Unit`, its name. A tool that places a unit calls `P.ensure_unit_params(doc, app)` once and
`P.stamp_unit(elem, unit_id, name)` on every element; the **Select Unit** button then lists it.

```python
from odishared import units as U
for u in U.read(doc):                       # units copied by hand are listed one by one
    U.select(uidoc, u.ids(["arch", "systems"]), add=True)
```

The parts are in `U.PARTS`; `U.part_of` sorts an element by its category. Coolers and restrooms placed before
the parameter are found by their older tags. Reference planes and room separation lines cannot carry a parameter:
`U.mark(elem, unit_id, name)` stores the ID in them, and sets the parameters on everything else.

**Remove Unit** (`unitremove.py`) is the reverse of placing. `remove(doc, units, clean)` runs in the caller's
transaction and deletes everything the units are made of. It also removes the groups they are in (a group that holds
only the unit goes whole, a mixed one is ungrouped first), their group types, a cooler's calculation view, and the pipe
and duct systems, circuits and selection sets left empty. Anything another unit still needs is kept and marked as that
unit's: a shared wall that bounds its Room, or a host of its elements. `clean` also purges what nothing uses any more:
`ODI ...` types, families, materials and patterns, and the families in the tools' `_Resources` folders. When the last
unit is gone, it also removes the ODI materials Revit keeps for leftover subcategories, and the `ODI Clearances`
schedule. The ODI shared parameters stay: every ODI tool uses them.

## Where the waste water goes (`flow.py`, `compass.py`, `flowdraw.py`)

Every tool that builds a drain takes the same direction. `flow.py` holds it as a plan angle in the model (degrees
counter-clockwise from the project X axis) and turns it into each tool's terms: `row_outlet(world, U, V)` gives a
restroom row the end its main leaves from and the bend after it, `exit_wall(world, walls)` gives a kitchen the outside
wall its sewer leaves through and the bend outside. A bend is rounded to the fittings there are (`snap_turn`: 0, 22.5,
45, 90 degrees), and `Exit.note()` says when that is not exactly the way asked. `to_world` / `to_view` convert
between that angle and a bearing on a compass drawn as the active view shows the plan (`VIEW`, kept by
`refresh_view(doc)` in API context).

`compass.Compass(panel, on_change)` is the WPF control (click a point, drag for any angle, Shift 5-degree steps, type
the bearing, Auto); `flowdraw.draw(canvas, runs, out)` draws a drain with arrows the way it flows and the leg to the
sewer. `dev_tools/verify_flow.py` checks the rules and a kitchen's sewer in CPython.

## Placing a space in the model (`placing.py`)

Every tool that lays out a space asks where it goes in the same way:

1. **A room.** Selected before the tool starts, or picked. The tool reads its size and fits the layout to it.
2. **No room: a line and a side.** The insertion point, a second point along the line (both with Revit's snaps), then the
   side the space is on. The line follows the wall it is drawn on, or the view's horizontal and vertical when it is within
   4 degrees, and the space starts at the wall's face.

```python
from odishared import placing
room = placing.selected_room(uidoc) or placing.pick_room(uidoc, u"kitchen")      # Esc: None
if room is None:
    b = placing.pick_base(uidoc, u"kitchen", u"hood wall")      # Esc: OperationCanceledException
    origin, U, V = b.frame(length_ft)                           # right-handed, never mirrored
```

`placing.base(p, q, side, walls, axes)` is the same without the picks. Revit's API shows the snaps but not the rubber-band
line that Detail Line draws.

## Clearance zones (`clearance.py`)

`ODI - Clearance Zone` is the one family every ODI tool uses for clearances. It is an unhosted, level-based Generic
Model, built from the Generic Model template on first use and cached in `_families/`.

- **Looks:** a transparent solid in 3D views and a dashed outline in plan.
- **Origin** is at the zone's centre on its base. Width runs along local X, Depth along local Y and Height up
  (80" unless the tool sets it). `ODI Clearance Round` = Yes makes a cylinder whose diameter is the Width.
- **Types** only set the colour: Work Aisle (green), Keep Clear (red), Information (grey), Accessibility (blue).
- **Instance parameters** (shared, so you can schedule and tag them): Name, Kind, Owner, Owner Key, Owner Id, Link,
  Code, Status, Item Source, Width, Depth, Height, Round, and Area and Volume (formulas).
- **Mark** numbers the zones CL-001, CL-002 and so on.
- **`ODI - Clearance Tag`** shows the Mark. It is made from a tag in the project that has a Mark label (Door
  Tag). To also show the name or size, edit that tag and add labels for the ODI Clearance parameters.
- **Schedule `ODI Clearances`** lists every zone.

```python
from odishared import clearance as CL
kit = CL.get_kit(doc, notes)                                # outside a transaction
t = Transaction(doc, "Clearances"); t.Start()
CL.remove(doc, source=u"ADA Restroom", where=lambda z: room.IsPointInRoom(CL.centre(z)))
zs = [CL.Zone(u"WC clearance", "ada", (x_ft, y_ft), 60.0, 56.0, owner=u"Water closet", owner_id=wc.Id,
              code=u"ADA 604.3", source=u"ADA Restroom")]
CL.place_all(doc, kit, level, zs, notes)                    # places, links and tags
t.Commit()
```

Positions are in feet in model coordinates, sizes and offset are in inches, and the angle is in radians from model X.
Kinds: `work`, `keep`, `info`, `ada`, or a type name.

### Staying with the owner (`follow.py`)

`ODI Clearance Link` stores where the zone sits from its owner and where the owner was. Nothing runs in the
background: `CL.refresh(doc)` (the **Update Clearances** button) does the work when asked.

| What happened | What refresh does |
|---|---|
| The owner moved or turned | The zone moves with it |
| You moved the zone | Your position is kept |
| You resized the zone | Your size is kept |
| The owner was deleted | Status becomes `Owner deleted`; the zone stays |

The owner can be a family instance or a reference plane. Place zones outside model groups.

### Turning them off

`CL.set_shown(doc, views)` (the **Show / Hide Clearances** button) hides or shows the zones and their tags in the
given views. It uses Hide in View > Elements, so view templates do not block it. The `ODI Clearance` subcategory
of Generic Models also works in Visibility/Graphics and in view templates.

### Saving

The tools run SaveAs to cache the family and to make the tag. Agent runs block SaveAs, so there the tag is skipped and
the family is rebuilt on each run.

## Pipes and ducts (`mepkit.py`)

Used by the Commercial Kitchen and the Walk-In Cooler, inside the caller's transaction.

- `pick(types, words, need)` and `copy_type(doc, src, name)` choose a type that has fittings and copy it under an ODI name.
- `connectors(elem)`, `nearest(elem, point)` and `join(doc, connectors, directions)` connect pipe ends with an elbow or tee.
- `quiet(transaction)` commits without dialogs. A piece too short for its fittings is removed and listed in `DROPPED`.

## Pipe sleeves (`sleeves.py`)

Where a pipe passes through a wall, roof, floor or ceiling, a sleeve is modelled round it. For any tool that draws
pipes:

```python
from odishared import sleeves
made, count = sleeves.place(doc, pipes)          # inside your transaction
# made: [(element, description)], count: {"wall": 2, "roof": 1}
```

The bore is the pipe with its insulation plus 1 in, up to the next 1/2 in; the sleeve reaches 1 in past each face and
8 in above a roof. It is a DirectShape in Pipe Accessories with its size in Comments and does not cut the host. The caller
marks the sleeves as its own and deletes them with its pipes.

For pipes no tool owns, `sleeves.refresh(doc, pipes, remove_only=False)` brings the sleeves of those pipes up to date (one that is still right is left as it is) and
removes the ones whose pipe is gone; `sleeves.summary(result)` says what it did. This is the **Pipe Sleeves** button
(Modeling > MEP). A sleeve stamped with a unit (`params.stamp_unit`) is left to that unit's tool. A pipe that runs
inside a wall or slab (more than 3 ft, or 3 times a wall's thickness) gets no sleeve there. Every sleeve carries
`APP_ID` and its pipe's id (`DirectShape.ApplicationId`, `ApplicationDataId`).

## 3D elevation budget, pipe routing & MEP clash engine (`mepbudget.py`, `piperoute.py`, `mepclash.py`)

Tool-agnostic spatial coordination shared across ODI piping and MEP tools:

- **`mepbudget.py`** (pure Python, zero Revit imports): defines the 6-band elevation and chase clearance budget above
  `ceiling_h` (`plan_bands`, `bands_overlap`, `chase_spacing_ok`, `GAP_IN`, `WATER_INSULATION`, `BELOW_SLAB_MAX_Z`,
  `BAND_*`, `*_CENTER`, `*_OFFSETS`, `VENT_HEADER_ABOVE`), 3D segment geometry helpers (`segment_closest`,
  `segment_distance`, `joint_clearance_ok`, `_collinear_overlap`), and `dedupe_issues` for spatial deduplication of
  routing conflict points.
- **`piperoute.py`** (pure Python, zero Revit imports): 3D double-45° obstacle-avoidance solver (`route_segment`,
  `Zone`, `plenum_zone`, `below_slab_zone`, `Obstacle`, `BoxObstacle`, `RouteResult`, `min_segment_45`,
  `fitting_takeoff_45`, `fitting_hub_pad`). Supports:
  - **Plenum water** (`service="water"` inside `plenum_zone`): vertical and horizontal double-45° detours respecting
    pipe OD, insulation (`WATER_INSULATION`), fitting takeoff, and `0.25"` clearance.
  - **Wall-core water** (`service="water"` inside tight chase/wall-core `Zone` bounds): enforces wall-core containment
    and flags unresolvable clashes with `clash_pt` when no dodge fits inside the stud cavity.
  - **Below-slab gravity DWV** (`service="dwv"` inside `below_slab_zone`): restricts detours to the horizontal plane
    so every segment maintains strictly falling gravity slope (`slope_ipf`) below slab cover (`-6"` default).
- **`mepclash.py`** (Revit API, zero tool-specific imports): runs conservative 3D clearance checks (`check`,
  `check_detailed`) across straight pipes, round/rectangular ducts, conduits, fittings, ceiling housings, and
  host/loaded-linked structural & MEP obstacles, provides `run_elevation_trials(doc, offsets, build_fn, label)` for
  bounded `SubTransaction` elevation retries, and places/clears 3D red sphere `mep_issue` DirectShape markers
  (`place_issue_markers`, `clear_issue_markers`) when conflicts remain on a partial commit.
