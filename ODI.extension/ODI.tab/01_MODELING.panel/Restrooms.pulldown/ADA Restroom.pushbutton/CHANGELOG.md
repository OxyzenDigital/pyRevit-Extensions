# ADA Restroom — Changelog

## Unreleased

### Added
- **Every wait shows what the tool is doing.** A moving bar under the status line, the step, and the seconds so far: while a
  room is laid out, the stalls are arranged, the WC looks for its next corner, an item looks for room in a larger room,
  the tool works out what would make it pass, Check reads a room, and while anything is placed or updated in Revit. The
  first step after Revit starts says why it is slower. The warm-up while the window opens stays: the first room shows
  about 0.3 s sooner with it (4.2–4.5 s against 4.6–4.8 s from the click, three cold starts each).
- **The compass goes one step at a time.** South, then west: the drain leaves at the south end and then turns west, and
  Place builds it that way. Auto starts again.
- **A baby changing station in a multi-user room**, when its box is ticked: on a wall of the walkway, never in a stall
  row, its clear floor space free and out of the entry door's way. Where no wall has room, the walkway gets deeper for it.
  It moves, changes wall and comes out like a lavatory.
- **What you click in the plan, its properties come forward**: the Selection tab opens. A multi-user room's item shows
  its offset (type one and press Enter) and its type.
- **Items move to the next place, and the others make room.** The arrows over the plan take the selected item past its
  neighbor, to the end of the wall and round the corner; a fixture never gives way to an accessory, and the soap, mirror,
  receptacle, switch, napkin disposal and seat covers stay by what they serve and go along with it. The status line says
  what made room, or why nothing moved. Shift: 1".
- **Fixtures push in order: WC, lavatory, urinal, changing station.** The one you move gets the nearest place that can be
  cleared: what hangs on the walls goes round it, then the fixtures after it move too, to another wall if they must. The
  smallest room grows by the least that makes the move work; in a room that stands, a fixture with no other place goes along
  its own wall. The status line names any check a move costs. The emergency light stays with the door.
- **Multi-user rooms show at once and fit the selected room.** Stalls, urinals and lavatories are drawn as soon as
  Multi-user is picked, with no occupant load typed yet, within the walls of the selected room, round its own door and
  what stands there. Place builds in that room and Update leaves its door alone.
- **Stalls in a room that is too small get offers**: the wall that has to move least (two when one is not enough), or a
  fixture less, each tried first. The plan shows where the wall stands now, Undo takes it back, and Place asks before it
  moves a wall.
- **Stall setup**: how many stalls, urinals and lavatories, an ambulatory stall, the stall width and depth. What is left
  open follows the fixture count.
- **Occupancies by IBC 2024 group** (A-1 to A-5, B, E, F, M, S), with the event center by name: under A-3 as a community or
  exhibition hall, under A-2 with food and drink.
- **Urinal privacy**: a partition at each side of every urinal, 18" from the wall or 6" past the urinal, and a warning when
  a urinal is in view from the corridor with the entry door open. New arrangements keep it out of view where they can.
- **Men's and women's rooms as a mirrored pair**: back to back on one wet wall, or side by side at the left or right wall.
  The plan shows both, a click goes to the other one, and Place builds both. The wet wall's pipe space follows the fixtures
  on it, or what you type.

- **The WC moves from corner to corner.** With the WC selected, the arrows take it to each corner that works, on either
  wall, and lay the room out again round it. What cannot move says why instead of doing nothing. In a restroom the tool
  placed it goes too: the room, its door and what is yours in it stay, and Update builds the rest there. Only a WC that
  stood in the room already stays where it is.
- **A room that is too small offers the least change that makes it pass.** Another arrangement first, then the one wall that
  has to move least (two when one is not enough), then something to leave out; each was tried and passes every check. The
  plan shows where the wall stands now. Place asks before it moves a wall, says what goes with it, and one Undo puts
  everything back. Exterior walls and walls that cannot move are never offered; the window says why.

### Changed
- A selected room is arranged three to five times as fast, with the same layouts.
- The first room after Revit starts is arranged as quickly as the rest: the engine warms up while the window opens.
- A baby changing station goes behind the open door of a single-user room first: the window tries the 8" hinge side offset
  it needs, and keeps it when the room stays within 5% of the smallest.
- The WC, lavatory and urinal are placed first; outlets, the switch and everything else go round them and then keep their
  places. An outlet or switch no longer stops a lavatory or a urinal.
- "Hold a given size" says why it cannot be ticked when a room is picked: the room's walls hold the size.
- How to pass tells the truth about the walls of a picked room: a wall that could not be read stays, and says so; the text
  names only the walls that were tried; and when a wall that cannot be moved from here would make it pass, it says which
  and how far, to move it in Revit.
- A selected room always opens on Create, with its arrangement. Check only checks what stands in the room, and no longer
  asks for a WC or a lavatory in a room the tool did not place.
- The layout no longer puts the soap dispenser or the receptacle away from the lavatory in a room you pick: an
  arrangement that has no place for them there ranks after one that has.

- With no room given, the smallest layout wins. Wet fixtures together, the sewer's side and a square room only choose among
  layouts within 5% of it; a larger one is listed beside it with its area. In a room you have, wet fixtures together still
  comes first.
- "Together" now means near along the walls, round a corner too (96" or less of wall), not on the WC's own wall.
- Accessories give way to the WC: the napkin disposal, soap, receptacle and switch go to another place when the usual
  one would cost the WC a corner.

### Fixed
- A pipe, duct or family name with a letter like é, ½ or ° in it no longer stops Place, Update or Prepare Family when the
  restroom's settings are saved.
- With a door in the middle of the wall, the corner beside its hinge was never tried for the WC.
- The smallest men's rooms were missed: 47.7 sf instead of 60.7, and 60.7 with a baby changing station.
- **Create stays with the room you select.** A room selected while the window was open reached only Check, and Create
  showed a layout of its own. Now Create lays out within that room's walls, around its door and what stands there, and
  follows when the walls move. A room it cannot use says why instead of showing another layout. After Place in a room, Create goes on with the restroom placed there.
- **The waste-water compass lays the room out.** It only turned the drain's arrow, and showed nothing before a room was
  picked. Now the WC's wall goes to the sewer's side where a layout passes, at once, and Undo takes it back. On a placed
  room Update moves the cut-offs to the other end; before, they stayed where they were.
- **Multi-user rooms**: typing the occupant load arranges the room; the drain shows in the plan; Hold a given size holds
  the size shown, not the last single-user one; settings a multi-user room does not use are grey.
- **The arrows over the plan** move an item the way they point, also when the plan is turned as the Revit view.
- A corridor too narrow for the door is shown failing, not as an error. With no layout, the one before no longer stays up.
- The floor drain shows in the plan. Arrange for me works in a room you picked. A target area, the WC's side distance and
  the door family are grey where they would do nothing.

### Changed
- **Three columns**, like Coffee Station and Walk-In Cooler, in Create and in Check: settings left, the plan in the
  middle, results right (Checks first, then Selection, Systems, and Numbers or Items). A toolbar over the plan moves the selected item,
  takes it out, and undoes, now in single-user rooms too. The clearances can be hidden in the plan. The ribbon is lower,
  and gives way in a multi-user room.
- **Basic rough-in, one engine.** Drain, cold and hot water, ducts and conduit are planned together and drawn with the
  project's own pipe and duct types and their fittings: standard connection points at each fixture, one main per system,
  no pipe through another. It draws no vents, cleanouts or wyes of its own any more.
- **Vents stay.** Update never deletes or moves a vent that stands, drawn by an earlier version or by you, and new pipes
  go clear of it. Where the new drain comes right under a vent, the two meet again at a tee; otherwise the vent is listed
  in Check, "Vent not joined to the new drain: check it". A cleanout in the drain main goes out with that main.
- **Cut-offs.** Each system ends at a cut-off your own pipe or duct joins. Check > Systems shows them; pick another open
  end for a system, or go back to the row's end.
- **Update first.** One **Update systems** replaces Update systems…, Rebuild systems… and the pipe type dialog. Only what
  changed is drawn again, your pipes keep their place and length, and an update that would connect fewer fixtures than
  now leaves the row as it stands and says why.
- **Floor drain** takes its trap primer's cold water from the nearest cold pipe, always.
- Rooms are placed without the loose pipe stubs of before.

### Added
- **Clean plumbing on Update.** Each network's tie-in (the drain's outlet end, the vent riser's top, each water
  main's feed end) is stored with the room; older rooms get theirs found from the pipes. Update removes only what
  lies inside the tie-ins (never another room's pipes or yours going on past them), builds the network again and
  routes its end to the tie-in, joined to what continues there. A pipe you lengthened past a tie-in is cut there.
  After every build, and in the Check tab, each system is checked: open ends, fittings left open, zero-length or
  overlapping pipes, ends not joined, separate networks, fixtures not reaching the tie-in.
- **Revit's own pipe types**: "PVC - DWV" and "Standard" (copper), with their fittings, are copied from Revit's
  Plumbing template when the project lacks them.
- **Vents that fit**: two vents meeting the header or a vent line too close for their fittings no longer leave a
  failed tee and open ends: the one that would not fit jogs 45 deg along the header / line, above the flood rim.
- **Trap primer joined**: the floor drain's primer is teed off the lavatory's cold-water riser and joined to the
  drain, part of the cold-water network (it was three loose pipes).
- **Every fixture in its system**: a fixture's pipe joined but left out of the piping system (Revit drops one when a
  system is folded away) is put back in it after the build, and the pipe check counts such a connector as not clean.
- **Vents between two junctions**: a vent squeezed between two junctions on the header no longer bounces between
  them into a failed tee; it takes the nearest spot clear of both with room for its 45 deg jog.
- **An existing WC stays put**: in a room you select (a remodel), a WC that already stands there is the fixed point:
  only arrangements with it on their wet wall, at its own centreline, are offered, and Place keeps it (no second
  WC). Where it fits no arrangement, it is planned around as before.
- **Wet fixtures together first**: the options are ranked with the lavatory and urinal on the WC's wall first, then
  on the walls next to it, the wall across the room last (after passing and the in-swing door; before area).
- **A selected room sets the bounds**: with a room the tool did not place selected, Create lays the new restroom out
  within its walls (the corridor wall is the one its door is in, else its longest wall) and Check reads it; no free
  default layout.
- **Opens the room as built**: with any part of a placed restroom selected, both buttons open it as it stands in
  the model (Create in edit mode, Check reading its room); the Restroom Check button shows Check. A new layout (the
  optimized solutions) only when nothing of a restroom is selected. Since placed restrooms got their own Room, the
  window had taken them for plain rooms and opened Create on a new default layout.
- **Revit's wye**: the drain uses Revit's own `Wye 45 Deg - PVC - Sch 40 - DWV` when it is in the project or in
  `_Resources` (else the ODI wye, with a note); the wye's sizes are read from the family itself.
- **Room numbers in system names**: the names now carry the room's number and name ("SAN L1-104 MEN'S
  RESTROOM"); the Room the tool places is not in the restroom's group, so it was missed and the name had the level only.
- **System names** after the rooms: "SAN L1-104 MEN'S RESTROOM", "DCW L1-104/105 RESTROOMS"; one system per network.
- **Multi-user (multi-stall) rooms.** Under Room type, set Users to Multi-user and pick Men or Women. The room comes
  from the fixture count: the accessible stall in a corner, an ambulatory stall when 6 or more WCs and urinals are
  needed, the other stalls, then urinals with screens along the back wall; lavatories and the entry door on the
  corridor wall; a 60" turning space. Arrange it by hand: click a stall, urinal, lavatory or the entry door, step it
  with ◀ ▶ or the arrow keys (Shift: 1"), put a lavatory or the door on another wall, flip, take out, add, undo
  (Ctrl+Z). What you add goes where no check fails, the others giving way if they must; else the status bar says
  there is no room and why. What you move stays where you put it. When a move leaves something in the way, the other things give
  way as little as it takes; when they cannot, the move is refused and How to pass shows the moves that would make
  room. **Arrange for me** is the only thing that starts again. Placed with toilet partitions from the generated
  `ODI - Toilet Partition` family (panels, pilasters, stall doors, urinal screens, 12" off the floor), grab bars,
  base walls, the entry door and a Room; the drains and water serve its fixtures.
- **Check and edit a placed multi-user room.** Select it and the Check tab reads it as it stands: stalls, urinals,
  lavatories and the entry door where they are now (moved or deleted in Revit), checked with the same rules, and
  what changed since it was placed. **Edit layout** opens that arrangement in Create; **Update** keeps the walls,
  the Room and the ID, places the contents again as arranged, and rebuilds the drains and water.
- **Fixture count** (Create, first in the settings): pick the occupancy and type the occupant load, and the tool says
  how many water closets, urinals and lavatories the men's and women's rooms need (IPC Table 2902.1, occupants split
  evenly, IPC 2902.1.1; urinals for up to half the men's WCs, two thirds in assembly and schools, IPC 419.2), whether
  one single-user restroom may serve everyone (IPC 2902.2), and when an ambulatory stall is needed as well
  (ADA 213.3.1). Saved with the restroom.
- **Domestic water as a connected network**, like the drains. Cold and hot water mains run above the ceiling along
  the wet wall of the row, and a branch goes down the wall to every fixture, connected to it with the project's
  pipe type and its fittings. Every piece of main is sized for what it carries (water supply fixture units, Hunter's
  curve, IPC E103.3; 8 fps cold, 5 fps hot); back-to-back fixtures of mirrored rooms share a riser. The mains end
  open at the row's end (the drains' outlet end) for the building supply. This replaces the loose stubs at each
  fixture; Update and **Reconnect pipes** rebuild it, and the summary under Placed last lists the sizes.
- **Waste-water compass** (Options > Plumbing, DWV). Say which way the waste water leaves: click one of the eight
  points, drag the arrow round for any angle (Shift: 5° steps) or type the bearing. Up is up in the Revit view. The
  drain main then runs to that end of the row, and once past the end it bends toward the sewer: 22.5°, 45° or 90°,
  the bends there are, with a note when that is not exactly the way asked. **Auto** keeps the end chosen below it.
  The direction is saved with the restroom, and **Reconnect pipes** rebuilds the drains the same way.
- **The plan as Revit shows it.** Once it is known where the restroom stands (a room picked, a line drawn, or a
  restroom being edited), both tabs draw it turned as in the active Revit view, with the drain and arrows showing
  where the waste water flows. Until then it is drawn from the corridor, as before, and says so.
- **Pick room or line…** Press Esc at the room (or set a row of several) to pick the corridor wall's line now
  (a reference plane, wall or line; Esc again: two points); Place then builds along it. **Reference plane** opens
  Revit's own tool to draw that line with its snaps first.

### Changed
- **The window follows the ODI UI standard** (`docs/UI_STANDARD.md`), like Commercial Kitchen and Coffee Station: the
  same look, light or dark as Revit, and the same words. The tabs are **Create** (first) and **Check** (were Create
  new / Check room); one status bar under both.
- **One Checks list** in both tabs and in the selection's panel: what is to fix first, then what to look at, then
  what is met under a grey line, each with its code section under it. The headline says "2 to fix. 1 to look at."
  or "Every check is met." Click a line to select its item: in the plan on Create, in Revit on Check.
- **Smallest passing room** is now **Arrange for me**, as in the other tools.
- **Check markers** on both plans: a round marker at every item a check is about, red to fix, amber to look at; its
  tooltip says what is wrong. Click one to select the item: on Check it is selected in Revit and the view zooms to it,
  as a click on a line of the Checks list does. **Check markers** in the bar under the plan turns them off.
- **Results stay in the window.** What was placed or updated (size, checks, plumbing, families, drains) shows under
  **Placed last** instead of a dialog, and the status bar says how it went; so do Reconnect pipes, Select whole
  restroom, a family swap, and a place that cannot go ahead (no floor plan, no level, a room that cannot be used).
  Dialogs are left only for "Place anyway?" and "Rebuild the drains?".
- **Settings in the order you decide them**, in label | value rows as in the other tools: Restroom, Size, Door and
  corridor, Fixtures, Accessories, Walls and finishes, Plumbing, Power and light, Placement in the model, In the
  model. Every fixture row names its ADA section in its tooltip. The settings are the same and saved the same way:
  restrooms placed before read back as they were.
- The tab stays **Create** while a placed restroom is being edited; the headline says "Edit:" and the button Update.
- **Prepare Family** follows the other tools' look (light and dark as Revit) and does its work from its own window:
  Prepare and Use the ODI family again say how it went in the window's status line, with the details where the
  notes were, and Cancel becomes Close. Prepare is the last button.

### Removed
- The three restroom-only clearance families (`ODI - ADA Clear Floor Space`, `ODI - ADA Clearance Detail`,
  `ODI - ADA Turning Space 60 Detail`) are gone from `_Resources`: clearances have been `ODI - Clearance Zone` since
  1.4.0. Old ones still in a project are left alone by Check, and Update replaces them.
- `ODI - ADA Turning Space 60` (the 3D one) is gone from `_Resources` too: the 60" turning circle is an
  `ODI - Clearance Zone`.

### Documentation
- **`docs/ADARestroom/01_Design.md`**: what the tool makes, every check with its code section, placing, plumbing,
  and the limits as they stand now. Two of the 1.0.0 known limits no longer hold: out-swing doors are checked on the
  corridor side (ADA 404.2.4 pull side, IBC 1005.7.1), and the 3-point pick was replaced in 1.4.0.

## 1.4.0 — 2026-12-07

### Added
- **Unit marker.** Everything a restroom is made of carries `ODI Unit ID` and `ODI Unit`, like the walk-in coolers:
  walls, finishes, door, Room, fixtures, pipes and clearances. Restrooms already placed get it when updated.
- **Select Unit** button (Modeling panel): select a restroom, cooler or kitchen, or only its architecture, equipment,
  electrical, systems or clearances; add them to the selection, or save them as a Revit selection set. It also finds
  units placed before the marker.
- **Placing asks the same way as the other ODI tools.** A Room first: the one selected, or pick it. No Room (press Esc),
  or a row of several: pick the insertion point, a second point along the corridor wall and the side the restroom is
  on, with Revit's snaps. The line follows the wall you draw on and starts at its face. This replaces the 3 free
  points; Pick the corridor wall, with offsets is still there.
- **Place in an existing room.** Select or pick the Room, then its wall along the
  corridor. The layout is made for the real size between the walls, with the door that stands there and around
  anything already in the room, and goes in aligned to those walls. Place without picking first does it in one go
  when the layout passes; when it does not, the failing checks and fixes are shown before anything is placed.
  - No base walls and no Room are made; a door is added only when there is none.
  - The room must be a closed rectangle with its door, if any, in the corridor wall.
- **Prepare Family** button. Select a vendor family: the tool measures it, adds the parameters the ODI families have,
  saves it in `_Resources/Standards` and makes it the standard for that item, in every project. Layouts are planned
  for its real size and mounting height. Optionally swaps it in the restrooms already placed. **Use the ODI family
  again** goes back.
  - A floor-standing family that is work-plane-based is made level-based like the ODI families, so Revit's Type
    Selector can swap them. Face-based families cannot be changed: Revit refuses that swap (different host type).
  - **Swap placed items, whatever the host type**: select them and click Prepare Family, or pick your standard in
    the Family : type list of Check room.
  - **Pipes stay connected when you swap.** The family gets its drain and water connectors at the points and sizes the
    ODI family has them, with the vendor's fixture units and flow settings (can be switched off).
  - Says when a product cannot meet ADA in any room (seat height, rim height, projection) or lacks connectors.

- **Reconnect pipes** (Check room): joins the fixtures to their pipes again after a swap or a move. When a drain no
  longer lines up it offers to rebuild the drains and vents of the row.

### Fixed
- **Cold and hot water pipes are connected to the fixtures**; before, they ended at the wall, for the WC and urinal
  beside the connector. Restrooms already placed get this when updated.
- **Phases.** Demolished elements, and Rooms of another phase, are no longer read as part of the restroom.
- **Drain piping left reducers behind.** Reducers Revit adds at the vent tees were not removed when the piping was
  rebuilt, so every update doubled them. Those left by earlier updates stay: Revit warns about identical
  instances; delete them from that warning.
- **A door more than 3'-0" from the corner** is no longer moved when the restroom is edited and updated.

### Changed
- **A restroom is no longer a group.** Its elements are ordinary elements: move, swap, delete or add anything
  without opening a group, and the tool judges what really stands there.
  - Every element placed carries **ODI Restroom ID** (one per room) and **ODI Item Key** (`wc`, `lav`,
    `finish_wall_back`...), real parameters you can schedule and filter by. Comments is yours again.
  - Each element also remembers where it was placed, which way it faced and its family. Check room lists what
    changed under **Changed since placed**: moved (how far), turned, swapped, removed, added, walls moved.
  - **Edit layout starts from the room as it stands**: size measured between the real walls, the real door,
    accessories you removed left out. Items you changed stay when they pass. Your own elements are never deleted:
    your lavatory is used as the lavatory, anything else is something the layout works around.
  - **Objects the tool does not recognize count as obstacles** for the turning circle, the clear floor spaces and
    the door, in Check room and in Edit layout, and are named in the result.
  - **Select whole restroom** (Check room) selects everything that belongs together, to move or copy it. A copied
    restroom gets an ID of its own when it is updated.
  - **Update all restrooms built alike** replaces group copies: a row, or copies of one, can be updated together.
  - Finish walls that are already right are not rebuilt, so dimensions to them survive an update.
  - Restrooms placed as groups by earlier versions are no longer converted: ungroup them first. A restroom inside a
    group, yours or an old one, can be checked but not updated; the tool names the group to ungroup.
- **Clearances are 3D zones**, the same `ODI - Clearance Zone` family the kitchen tools use, instead of the two
  restroom-only 2D detail items. They are transparent in 3D and dashed in plan, numbered, and listed in `ODI Clearances`.
  - Zones are linked to their fixture, door or room. After moving items, run
    **Clearances > Update Clearances**. **Show / Hide Clearances** turns them off in the active view.
  - Updating a restroom replaces its old 2D clearance items with zones.
- **Placement steps, in the order things are placed.** A row across the top of Create new sets them, seen
  from the corridor: 1 Door (left or right end of the corridor wall), 2 Water closet (facing the door, on a
  side wall, on the door wall), 3 Lavatory (beside the WC or a wall), 4 Urinal (none, or a wall). Each is Auto
  or set; changing one re-arranges everything after it, and the room is the smallest that passes with your
  steps. Under each step it says what Auto chose. The layout chips now list only layouts that keep your steps,
  and clicking one sets all four steps to it.
- **Fixed Properties palette.** Room settings always stay in the top part (Identity Data, Dimensions, Door and
  corridor, Placement in the model, Accessories, Model settings, checks, notes). The clicked item, door or wall
  shows in the Selection part below (resizable), always with the same rows - Include, Family : type, Host wall,
  Offset, If no room; rows that don't apply are greyed, not hidden.
- **Tabs stay where you put them.** Place and Update no longer switch to Check room (the new room is loaded
  there for when you want it). Running the button again with nothing relevant selected keeps the tab and its
  work; a selected room or placed restroom still opens it. The window opens on the tab you used last.
- **Lavatory centred** in the wall left free between the clearance lines (packed toward the WC only when the
  urinal still needs the same wall); the urinal is centred in what is left.
- **Light switch** sits 6" from the latch edge of the door opening, latch side, top 47" AFF; never more than
  18" away (otherwise it is reported as not placed).
- **Floor drain** goes in the least-travelled spot: never in the door swing or maneuvering space or against a
  fixture, out of the fixtures' clear floor where the room allows, away from the door, near the WC / urinal.
- **Corridor scan lines** in Check room are drawn only where they reach an obstacle.
- **Hinge side offset** (Door and corridor): side wall to the hinge jamb, 2" to 3'-0", 4" by default. A bare
  number is inches.
- **Baby station behind the door.** With an in-swing door and an offset of 8" or more, the station goes on the
  side wall behind the open leaf first: folded (4") it is outside the door maneuvering clearance, with 4" left
  for the handle; it is opened with the door closed. Check room warns when a station there is closer to the leaf.
- **Smallest passing room** button at the end of the Placement order row: every step back to Auto, no size
  held, hand-placed items let go, in one click. Shows the smallest room that passes every check out of all
  door, WC, lavatory and urinal arrangements. With a baby station it also tries an 8" hinge side offset and
  keeps it when the room comes out smaller (the status line says so).
- **Held size capped at 30'.** A held size typed without units (120 reads as 120 feet) no longer freezes the
  window for minutes; the floor drain search also coarsens in very large rooms.
- **Turning circle checked more strictly.** It may run under a lavatory only as far as real knee and toe
  space reaches (17" in from the front edge, ADA 306.2.3); the strip against the wall behind the trap no
  longer counts. In Check room a room that is not rectangular is tested against its real outline, so the
  circle can no longer sit in a notch or past a chase. Out-swing unisex: 87"×70" → 88"×70".
- **Size search about 4× faster again.** A trial size is dropped at the first thing that cannot work instead of
  being furnished, checked and described in full. Same rooms. In Revit with the baby station: unisex about 6.5 s
  → 1.7 s, men's with urinal about 17 s → 4.5 s. With an out-swing door in a corridor too narrow for it, more
  alternative layouts are offered (the old search skipped their turning circle check and then lost them).
- **Smallest-room search about 3–5× faster.** Depth is found by halving instead of stepping, widths are scanned
  coarse then refined, layout options are searched in parallel, and the lavatory wall scan is coarse-to-fine.
  The rooms found are the same as before. In Revit: unisex about 12 s → 4 s, men's room with urinal about
  31 s → 6 s; with placement steps set about 1 s; repeat settings come from the cache instantly.

## 1.3.0 — 2026-12-05

### Changed
- **One window, two tabs: Check room and Create new.** ADA Restroom and Restroom Check open the same
  modeless window; what you have selected picks the tab. A Room (or anything in one) opens **Check room**; a
  generated restroom group opens **Create new** in edit mode; nothing selected opens **Create new**. Running
  either button while the window is open re-routes it instead of opening a second one. After Place or Update
  the window switches to Check room on the new room.
  - Both tabs draw the plan with the same renderer: corridor at the bottom, items labelled, overall dimensions,
    the selected item's centerline offset, and its clearance highlighted. Anything that fails a check is red.
  - Click an item in the plan (or in the list, or select it in Revit) to see its size, clearances and checks.
    On Check room a **Family : type** picker lists the model's types of the same category and host kind;
    picking one swaps that element's type. On Create new it picks the family to place for that item.
- **Revit-style window.** Both tabs use a Properties palette: a type selector at the top (what is selected,
  and its Family : type), then the same category bars every time - Identity Data, Constraints, Fixtures,
  Dimensions, Placement, Accessories, Model settings, Code checks, Analysis for the room; Constraints,
  Dimensions, Code checks for an item; Dimensions and Hosted on this wall for a wall. Layout and preset chips
  sit in ribbon-style panels; Place is the blue primary button; a status bar runs along the bottom.
- **Zoom and pan the plan.** Mouse wheel zooms about the cursor, right- or middle-drag pans, double-click empty
  space (or Zoom to fit) fits; + / - buttons in the view control bar under each plan.
- **How to pass.** While a check fails, the palette shows the failures and a list of fixes, each one tried on
  the rules first: let the layout place an item you moved, leave out what is in the way, swing the door the
  other way, use another arrangement at this size, or resize to the smallest room where your choices pass.
  Click one to apply it.
- **The size follows your choices.** When the size is not held, items you place are part of the search: the
  room is the smallest where the chosen arrangement and your placements pass (e.g. a dispenser moved to the
  back wall grows the room just enough). Placements hold their distance from the corner you measured from
  when the room is resized.
- **Create new works like Check room: one large plan, options for what you click.** The decisions column is
  gone; the plan is as big as on Check room, and the panel on the right shows what the selection needs:
  - **Nothing selected - Room settings:** room type, corridor and door, WC side, lavatory, urinal, size,
    placement, all items, model settings, and why the size is what it is.
  - **An item:** include it or leave it out, its Family : type, its **host wall and centerline offset** (ft-in)
    for the lavatory, urinal, mirror, baby station and wall accessories, "If no room", Reset to optimal, and
    its checks. The WC, its grab bars and the toilet paper stay in the ADA corner (pick a layout to turn them).
  - **A wall:** type the room's length or depth and press Enter: that wall moves, the size is held and the
    layout re-flows inside it with the same arrangement. Lists what is on the wall.
  - **Left-out items are drawn grey and dashed** where they would go; click one and tick Include to add it.
  - **Layout chips** above the plan switch the whole arrangement at once (WC orientation, lavatory / urinal
    wall, door swing) with the area each one costs; **preset chips** set the room type and the accessory set
    (Basic accessories, Full commercial kit).
  - Anything you place that breaks a rule turns red in the plan and in the item's checks.
- **Place against a wall with offsets.** Besides picking 3 points, pick the corridor wall, then a point on the
  room side near the end to measure from; the room starts the "along" offset from that end of the wall's
  location line and the "off the wall" offset from its room-side face.
- **Lengths in feet and inches.** Corridor clear width, size along the corridor and depth take Revit length
  input (`7'-4"`, `7' 4`, `88"`, `7.5'`) and show in the project's units. Saved settings from older versions
  (plain inches) are converted.
- **New dialog, in decision order.** Plain step-by-step panel instead of the ODI card layout:
  1. Corridor and door: corridor clear width, door leaf, swing (Auto / In / Out), rooms in a row.
  2. WC left or right of the door (as you stand in the corridor).
  3. Lavatory beside the WC, or wherever is smallest.
  4. Urinal (men's room).
  5. Accessories: each wall item says what to do when it has no room - **Grow room** or **Drop**.
  - Model options (products, finishes, ceiling, base walls, pipes, DWV, your own families) sit in one fold-out.
  - The plan preview is drawn as seen from the corridor (corridor at the bottom). The result panel gives the
    size along the corridor x depth, **why each dimension is what it is** (the rule that fails 1" smaller), the
    alternatives with their extra area (click one to use it), and the checks.
- **Staged layout engine.** Door first, then WC, grab bars and dispensers, the switch at the door latch, the
  lavatory, the urinal (where it costs least area), then accessories. The engine picks the WC orientation from
  the corridor wall: facing the door, side-on in the far corner, or on the door wall.
  - **Door swing**: in-swing whenever it complies; out-swing only when it is smaller and the corridor allows
    it. The note under the swing choice says why, and flags a corridor violation when you force out-swing.
- **Rules, not hard-coded steps.** Every item is a sprite (footprint, heights, clear zones, where it may sit);
  the ADA / IBC / IPC checks are a list of rules run on the placed sprites. The same rules check a plan and a
  room read back from the model.
- **Door matches the planned leaf.** The door family you pick is placed at the leaf width the layout planned
  (36" by default): the build and edit use a type of that family with that width (same height preferred), or
  make one (e.g. `42" x 84"`); families with an instance width get it set. Before, the first type of the family
  was placed as-is (often 30"), so the clearances assumed a door wider than the one in the model.
- **Clearances are 2D detail items**: dashed outline, no fill (`ODI - ADA Clearance Detail`,
  `ODI - ADA Turning Space 60 Detail`), placed in the floor plan of the room's level and kept out of the
  group (detail items cannot be grouped). Row copies get their own; editing a restroom replaces them.
  The old generic-model pads are no longer placed.
- **Placing**: pick the start corner on the corridor wall, a point along that wall (the way the room or row
  runs), and a point inside the room.

### Added
- **Target area**: enter the area you want; the tool says whether everything fits and, if not, which single
  change gets there (leave out the urinal, lavatory on any wall, out-swing, drop an accessory), or all of
  them together.
- **Fit a given space** (along the corridor x depth): checks the layout in a space you already have.
- **Edit keeps your changes.** On edit the placed room is read from the model (real footprints of the ODI
  families and your own). Items you moved or swapped for your own family that still pass the rules are kept
  where they are, and the update plans around them; items that break a rule are put back, with the reason.
  "Keep the built size" (on by default) replaces the old Fixed size mode; untick it to re-optimize.
- Baby changing station: the open table must stay out of the WC clearance and the other clear floor spaces;
  the folded table is what counts for the door maneuvering clearance and the turning circle.

## 1.2.0 — 2026-12-05

### Added
- **Edit a placed restroom.** Select a restroom group (or anything inside it) and click the button: the dialog
  opens with that room's settings, the size fixed to the built size, and **Update** rebuilds it in place.
  - Change fixtures, arrangement, door, accessories (tick / untick to add / remove), finishes, picked families,
    pipes - or the size (type it, or switch to Optimum).
  - **Walls move with the size**: walls standing past the room (side partition, end wall, front wall when the
    depth changes) are moved; rooms after it in the row shift along (mirrored ones included), with their doors
    and Room elements. A front wall shared with rooms that are not being updated is left alone (note).
    Untick "Move the walls around it" to keep walls where they are.
  - The room's door (tool-built or yours, in its front / side wall) slides to the new door position, or is
    re-hosted when the door moves to another wall.
  - **Update every copy** of the group (default; keeps each copy's place, rotation and mirroring) or only the
    selected one (it gets its own group type).
  - **Check before editing**: items missing from the group (deleted / excluded) and items moved by hand since
    placing are listed; Update puts them back.
  - Elements you added to the group yourself are kept in the new group.
  - Restrooms placed before this version have no saved settings: size, room type, fixtures and accessories are
    read from the model; the rest comes from the last-used dialog values.
  - A row always grows away from the end where its first room was placed, whichever room (mirrored or not)
    is edited; the replaced group type is removed once no copy uses it.
  - A door shared by two rooms of the row (side-wall door in a partition) is adjusted once, with a note.
- Each new group stores its settings (on the group type) and two frame-marker reference planes ("RR xxx -
  frame U / V"); both copy with the group.
- **Corridor** (Arrangement card): which walls face the corridor (front only, or front + the side wall opposite
  the WC) and its clear width (default 60"). New checks:
  - **Door opens onto the corridor** (IBC 1020). Rooms in a row share both side walls, so their door is always
    in the front wall; a side-wall door in a row fails ("opens into the next room"). The preview shows the
    corridor and, for a row, the shared side walls.
  - **Corridor-side maneuvering clearance** (ADA 404.2.4): 48" deep push side for an in-swing door, 60" pull
    side for an out-swing one, drawn in the corridor on the preview.
  - **Out-swing door into the corridor** (IBC 1005.7.1): fully open it may take 7" max from the 44" required
    width (a 36" leaf needs a 73" corridor or an alcove); mid-swing it must leave half.
  - Replaces the old "verify corridor" warning.
- Editing a restroom whose door stands in a side wall shared with the next room flags it before the dialog;
  Update moves it to the front wall and gives each room its own door (same door type).
- **DWV network** (Plumbing card, on by default): after placing or updating, the drains and vents of the whole
  row are built as connected Revit pipes and fittings, outside the groups, ready to tie into the building sewer.
  - Read from the model, not the dialog: every fixture's sanitary connector in the row's groups (single rooms,
    rows, mirrored rooms, edited rooms) gives the outlet and direction.
  - **Drain main** under the slab below the wet wall, sized for the row's DFU (IPC 710.1(2); 3" with a WC,
    4" past two), never reduced downstream (704.2), sloped 1/4" or 1/8" per ft toward the chosen end
    (704.1, 1/8" only for 3" and up). The open end is marked "Connect to building sewer" with its size and
    invert; type the invert you have, or leave it blank to get the shallowest one that works.
  - **Joins** (Table 706.3): risers over the main drop in through a wye and 1/8 bend; risers in a side wall
    share one under-slab line that leaves the main through a wye in plan, each riser joining it by its own wye;
    fixture drains enter their riser through a sanitary tee (horizontal to vertical only).
  - **Trap arms** (909.1 / 909.2) checked for length and fall; a riser too close to the fixture for the tee is
    set deeper into the wall, with a note to check the wall cavity. Back-to-back fixtures share one riser
    through a double fitting (common vent, 908.2; never two WCs); a partition too thin for it fails with the
    depth it needs.
  - **Vents**: each riser continues up as the fixture's vent to a header 6" min above the highest flood rim
    (905.4), graded to drip back (905.2), and one vent riser to the building vent / VTR sized by Table 906.1
    (the developed length to the VTR is an input).
  - **Cleanouts** (708.1): at the upper end of the main and near the building-sewer connection, with plugs.
  - **System settings**: picks the project's DWV pipe type (or the one you choose), checks its routing
    preferences (bends, sanitary tee, reducer, plug), adds the 1/8" and 1/4" per ft slopes to Pipe Settings
    when missing, and makes the Sanitary / Vent system types if the project lacks them. When back-to-back
    fixtures need a cross the type does not have, a copy "ODI - DWV" adds one (your type stays unchanged).
  - **Systems**: drains form one Sanitary system and vents one Vent system. Revit cannot keep a loop
    (riser - main - riser - header) in one system, so the vent pipe starts on the top hub of each sanitary tee
    without being connected to it. Everything is tagged `ROLE=dwv_*` in Comments.
  - Wyes are a generated parametric family, **ODI - Wye - DWV** (45 deg, reducing branch), placed and turned by
    the tool - Revit's routing preferences cannot use a wye as a junction.
  - Updating a room rebuilds its row's network. The rough-in option keeps the CW / HW stubs; sanitary and vent
    stubs are only drawn when the DWV network is off.
  - Supply rough-in pipes now use a water pipe type (copper / PEX / domestic) rather than the first type found.

### Fixed
- Rooms placed in a row (with or without mirroring) could get a side-wall door in the shared partition,
  opening from one restroom into the other, and still pass every check.

## 1.1.0 — 2026-12-05

### Added
- **Supply air grille** option (ceiling, Air Terminals category, 8" duct connector). Sized at 80 % of the
  exhaust so the room stays negative (IMC 403.2.1); placed near the door, away from the exhaust fan and lights.
- **Fire alarm visual strobe** option (Fire Alarm Devices, lens 80"-96" AFF per NFPA 72 18.5.5).
- **Room element** per restroom (named RESTROOM, upper limit at the ceiling), outside the groups.
- **Ceiling occupancy sensor** option (dual technology; sees past an in-swing door).
- **Emergency light** option: battery unit over the door; IBC 1008.3.3 check (required over 300 sf).
- **Baby changing station rule**: the wall above it stays clear (nothing mounted over the table) and the hand
  dryer stays 18" min to the side; new check "ADA 308 / mfr". The old allocator only checked heights, so a
  dryer could land directly above the station.
- **Floor drain rough-in**: 2" waste below the floor to the wet wall, vent stub, and a 1/2" trap primer line
  from the lavatory cold water; the drain family has a trap-primer inlet connector.
- **Power connectors** on the hand dryer, GFCI, switch, ceiling sensor, emergency light, troffer and exhaust fan.
- Notes: receptacle and dryer circuits, lighting control, exhaust interlock, floor slope 1:48 max at the drain.
- **Mirror privacy rule** (on by default, checkbox under Accessories): the mirror may not sit on the wall
  opposite the door within 12" of the door opening. The optimizer plans around it (default unisex room goes
  from 7'-7" x 5'-6" to 5'-10" x 7'-4", +1.1 sf, lavatory and mirror on the side wall).
- **Family reuse**: a family already in the project is used without reloading; `_Resources` is read only when
  the project lacks it; generation happens only when neither has it (or after a version bump). Families whose
  Manufacturer is not `ODI Generic` (manufacturer content, or an ODI family you edited and re-marked) are
  always used as-is and never overwritten, in the project or in `_Resources`.
- **Family picker** ("FAMILIES - use your own"): for every family the current layout uses, choose any loaded
  family type (same category, Specialty Equipment or Generic Models) instead of the ODI one. Choices are saved
  by family and type name, so they carry to other projects that have the same families.
  - Level-based families are rotated to face the room; wall-hosted ones go on the finish wall (flipped to face
    in); face-based ones on the finish-wall face, or on a reference plane at the wall face when there is no
    finish wall.
  - Each is then fitted from its real geometry: centred on the planned spot, back on the wall face, bottom at
    the planned mounting height (fixtures keep their own heights; ceiling items are centred).
  - Notes when a pick is wider or deeper than planned, projects over 4" (ADA 307.2), sits recessed in the wall,
    or needs a host that isn't there.
  - Picked families are not generated or loaded from `_Resources`; the run summary lists them.
- Revit's `.0001.rfa` backup copies are removed after a generated family is saved to `_Resources`.
- Notes: exhaust not recirculated, make-up air, in-wall blocking (ADA 609.8), cleanouts (IPC 708),
  pipe insulation (ADA 606.5), tempered water (IPC 416.5).

### Changed
- Generated families are now **parametric**:
  - wall-mounted accessories (dispensers, mirror, dryer, hook, baby station, switch, GFCI, sign, strobe):
    `Width`, `Projection`, `Height` (type) and `Mounting Height` (instance, bottom AFF);
  - ceiling devices (troffer, exhaust fan, supply grille): `Width`, `Length`, `Height` (type);
  - grab bar `Length` and clear-floor-space `Width` / `Depth` as before.
  Fixture bodies (WC, lavatories, urinal, floor drain) stay fixed placeholders - swap in manufacturer families.
- Families carry `ODI Family Version` (= 3). Older loaded or `_Resources` families are rebuilt and reloaded
  over the old ones on the next run (placed instances stay; type values reset to the new defaults).
- Exhaust fan has a 6" exhaust-air duct connector.

## 1.0.0 — 2026-12-05

First release, in the new **Restrooms** pulldown (01_MODELING panel, next to Walk-In Coolers).

### What it does
- Single-user restroom: **unisex / family**, **men** (optional urinal), **women** (napkin disposal).
- **Optimum** mode finds the smallest-area layout that passes every check, across lavatory positions
  (wet wall / facing the WC), door positions (front far / front WC side / side wall) and swings (in / out).
  **Fixed** mode checks a given clear size and picks the best arrangement.
- Live dialog: plan preview (fixtures, WC clearance, lavatory/urinal clear floor, door swing +
  maneuvering clearance, 60" turning circle), ADA check list with section numbers, plumbing and MEP notes.
- Builds one Group per room: thin **finish walls** set inside the picked base-wall faces (finish + base
  walls form the finished room), floor finish, ceiling, fixtures with pipe connectors, grab bars, accessories,
  ADA clearance pads (subcategory `ADA Clearance`), 60" turning circle, named reference planes, lights,
  exhaust fan, plumbing rough-in (sanitary, vent, CW, HW) sized from the IPC calculation.
- **Rooms in a row**: copies the group (same group type) along the wet wall at finish + partition pitch,
  optionally mirroring every other room. Optional base walls + doors for fresh models are built once for the
  row, outside the groups.
- Families: 24 basic ODI families are generated from the Generic Model template on first use and saved to
  `Restrooms.pulldown/_Resources`; later runs and other projects load them from there.

### Rules engine
- `lib/adarestroom` (pure Python, CPython-testable): `catalog.py` (ADA/IPC/IMC values),
  `layout.py` (templates, checks, optimizer), `plumbing.py` (DFU, WSFU, pipe sizes, pressure).
- Tests: `python dev_tools/verify_adarestroom.py`.

### Known limits
- Single-user rooms only; multi-stall rooms (60"x59" accessible stall + ambulatory stalls) are not built yet.
- Rough-in pipes are separate segments (no fittings); connect them with Revit's routing tools. (1.2.0: drains
  and vents are a connected network; supplies are still stubs.)
- Out-swing doors: the corridor-side maneuvering clearance is flagged as a warning, not checked.
- Pick order: 1) wet-wall / grab-bar-wall corner at the base-wall faces, 2) a point along the wet wall,
  3) a point on the room side.
- Verify all values against the adopted local code and manufacturer cut sheets before issuing drawings.
