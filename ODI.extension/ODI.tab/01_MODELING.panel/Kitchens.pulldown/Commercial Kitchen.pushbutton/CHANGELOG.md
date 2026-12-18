# Commercial Kitchen — Changelog

## Unreleased

### Added
- **Waste-water compass** (12 Gas, water and drains; and the Check tab's design settings). Say which way the waste
  water leaves, as in the Revit view: click a point, drag the arrow round for any angle (Shift: 5° steps) or type the
  bearing. The sewer, and the grease interceptor with it, go out through the outside wall that faces that way most,
  and the leg to the sewer bends toward it (22.5°, 45° or 90°) past the sanitary line's tee. **Auto** keeps "Sewer
  leaves through".
- **The plan as Revit shows it.** With a room picked, or the hood wall drawn first (**Pick room or line…**), the
  plan is turned as in the active Revit view; so is the Check tab's. Drains show arrows the way the waste water flows,
  through the interceptor to "TO SEWER", and the drawing is fitted to them. The arrow keys move the selected item the
  way they point on the screen.
- **Prepare Family** (Kitchens menu): use a vendor family in place of an ODI one. Select it and say which item it is.
  The family keeps everything it has, including its types, nested parts and connectors. It gets **ODI Family Item**,
  so the tool knows what it is without going by its name. It also gets **ODI Width / Depth / Height** for each size a
  parameter changes one for one; the tool tries each parameter to find out. It is saved to
  `_Resources/Standards`, and every kitchen laid out from then on places it and plans with its real size. Loads,
  pipe sizes, hood rules and clearances stay in the tool, by item.
- A placed family whose **ODI Family Item** names a kitchen item is read as that item, whatever it is called.
- **Ceiling grid.** Lights, supply diffusers, return grilles and ceiling makeup-air diffusers sit in the tiles of a 2x4
  grid, and the 2x4 troffers run with it. The grid runs the long way of the room unless you choose **across**, and its
  lines are placed so the border tiles are at least 6" and the most lights fit clear of the hood. The Revit ceiling's
  grid is lined up to match (an ACT type for that position is made from the ODI ceiling type). **None** gives a
  gypsum board ceiling and places lights freely. The plan shows the grid; the Ceiling check reports small border
  tiles and anything not in a tile.
- **Floor sinks by the fixture.** Every bowl of a 3-compartment sink drains through its own air gap to a floor sink
  right under it. A longer sink gets wider bowls and as many floor sinks as its outlets, DFU and reach need. The dump
  sink, ice machine and other indirect wastes share a floor sink only when it has room for their lines and DFU. Each
  floor sink's DFU is counted once, and the interceptor is sized from it.
- **Hand sinks within 20 ft walking**, around the equipment rather than straight across, and placed for the cook
  line first, then the entry and prep.
- **Inspection / sampling chamber** after the grease interceptor (on by default). The interceptor and the chamber
  can be moved and turned in Revit; the pipes follow them.
- **Drains and vents sized by DFU** (IPC 709, 710, 906.2, 915.2.2). Each size is checked, required against used.
  The combination waste-and-vent's dry vent rises 6" over the flood rim before it turns (915.2.3).
- **Code fittings** (IPC 706.3). Branches enter the horizontal drains at 45° in the direction of flow, as
  **ODI - Wye - DWV** (shared with ADA Restroom). Where a branch must come in square, a combination wye and 1/8 bend
  is used if the project has one. A long sweep turns vertical to horizontal under 3". Sanitary tees are used only
  where a level arm meets a vertical pipe.
- **Cleanout check** (IPC 708.1.1, 708.1.4): the most horizontal drain from a cleanout (100 ft max) and from a change
  of direction over 45° (40 ft max). The interceptor and chamber manholes count as access.
- **ODI DFU** in the families. The ODI families carry their DFU, and their vent size where they drain directly.
  **Prepare Family** writes ODI DFU into a vendor family that has none and keeps the value of one that has. A
  value edited in Revit is what the tool sizes from.

### Changed
- **The window shows what it is doing.** A moving bar under the status line, what it does (laying out, planning the
  pipes, ducts and circuits, looking for changes that make it pass, reading the room, checking it, placing or updating
  in Revit) and the seconds so far. The first time after Revit starts it says why it takes longer: the tool is getting
  ready. The Check tab's status has the bar too while it checks.
- **A selected room is arranged in under a second.** The ways a kitchen can stand in the room (where the way in and the
  cleaning sinks go) are laid out on the processor's cores together, a few first and then more each time, and taken in
  the same order; hood walls that give the same kitchen are laid out together. IronPython, 768 rooms (three kitchens,
  four door places), every layout the same as before: median 0.84 -> 0.38 s and slowest 10.4 -> 1.1 s on a busy machine;
  the slowest standard room 0.87 s on a free one.
- **The plan frames the room**, in Create and in Check, so the kitchen fills the middle of the window. **Fit all**, or a
  double-click on the plan, shows the grease interceptor and the sewer too; **Fit** goes back to the room. Your own zoom
  and pan stay while you change the kitchen; another room, layout or preset is framed again.
- **Names on the plan no longer overlap.** They shift to a free place in or beside their item. A small device without
  one (GFCI, SF...) shows its name when you point at it, or when you zoom in.
- **Three columns, in Create and in Check**, as in Coffee Station and Walk-In Cooler: the settings on the left, the plan
  in the middle, the results on the right, with **Checks** open first. Drag the bars between them to resize.
  - A toolbar over the plan has the arrows, 1" moves, the kind, Take out, Undo and Arrange for me for the selected item.
    The arrow keys keep working after a click on it. A refused move says why there and in the status bar.
  - Wall, Keep together with, Wired direct and Add another are in the **Selection** tab. A click on the plan no longer
    changes the tab you have open.
  - The placement order, layouts and presets take less height, and fold away with a click on their title. In a small
    window they start folded and the side columns are narrower.
  - Check lists the missing equipment, what Update will change and the checks under **Checks**; what is in the room and
    what was not recognized are under **Items**.
- **The window has the ODI look** shared by every ODI tool (Coffee Station's too), in light and dark themes. The
  tabs are now **Create** and **Check**, and both use the same words:
  - **Update** (was Update model)
  - **Arrange for me** (was Arrange automatically)
  - **Take out** (was Remove)
  - **Numbers** (was Calculations)
- **Check markers.** A round marker on the plan, in both tabs, sits on every item a check is about: ✗ to fix,
  ! to look at. Point at it to read the check; click it to select the item. In Check, a marker or a line in the
  Checks list also selects the item in Revit and zooms the view to it. Turn them off with **Check markers** under
  the plan.
- **Checks** are listed To fix, To look at, Met, under a line that counts them ("2 to fix. 1 to look at.").
- **Pick room or line…** lays out in the room selected in Revit, or asks for the hood wall's line (it replaces
  **Draw the hood wall now…**). **Reference plane**, beside it, opens Revit's Reference Plane tool to draw the
  hood wall's line first, with Revit's snaps.
- **Results stay in the window.** What Place and Update made, and what they could not, is in the status bar at the
  bottom and in **Numbers** ("Placed last", "Updated last"), not in a message box. The only question left is
  **Place it anyway?** when checks still fail.
- **Delete** on the plan takes the selected item out, as **Take out** does; **Esc** lets it go.
- **Exhaust in units of 2,500-3,000 cfm**, as typical practice has it. The hood's exhaust is the IMC 507.13 rate for
  the heaviest duty under it, per foot of wall canopy (light 200, medium 300, heavy 400, extra-heavy 550 cfm/ft; a
  charbroiler makes it heavy). Up to 3,000 cfm it is one unit. More than that is split into equal units, each with its
  own collar, grease duct and upblast fan, rather than one oversized fan. "Grill, larger" (14 ft, heavy duty,
  5,600 cfm) is now two units of 2,800 cfm, collars 7'-0" apart.
- **Grease duct and collar sized from the cfm**: the smallest round duct at 2,000 fpm or less for each unit's cfm,
  inside the 1,500-2,500 fpm design range and over the 500 fpm minimum (IMC 506.3.4 / NFPA 96). It was a fixed 20".
  The hood family is made with that many collars of that size (**ODI - CK Type I Hood 18in**, **...2x18in 84in
  apart**), and the fan family with a matching inlet (**ODI - CK Upblast Exhaust Fan 18in**). **Numbers** shows the
  rule, the units and each duct's speed. Update re-sizes the hood and adds or keeps a fan over each collar. A hood
  you prepared yourself keeps its own collars.
- **A second hand sink on its own.** When a station of your own arrangement is more than 20 ft walking from a hand
  sink, the plan adds one, with a note, as it already did for an automatic layout.

### Fixed
- **Update keeps the routes.** Update could move the building's water connection (4 ft in a 15'-0" x 15'-0" room) and
  swap the water heater's relief and condensate lines with nothing in the room changed. The routing now gives the same
  answer every time: the search for cleaner routes stops after a count of tries, never by the clock (a busy computer
  cut it short at 20 s); positions and connectors read back from Revit are taken on a fine grid, so they are the
  numbers Place planned; and the routing choices, the order the items were routed in and what each floor sink takes
  are stored with the room, so Update starts from them (it gave one sink's lines to two floor sinks, and took the items
  and their connectors in the order Revit lists them). A kitchen placed before this keeps its water, gas, sewer and vent
  connections where they are built; where keeping one would make the piping clash, Update says it moves.
- The line over the plan said the hood wall is at the top; before a room is picked it is drawn at the bottom. The drawing
  was right: the kitchen is placed the way the plan shows it.
- **The largest cook line as a galley.** "Grill, larger" with both ends open found no room and fell back to
  40'-0" x 35'-0", with cook items out of a hand sink's reach. A deeper room is not always easier (across a wide
  aisle the hand sinks are too far), so when nothing fits the search also tries the shallower rooms. It is now
  26'-8" x 11'-0" with nothing to fix. Kitchens that fitted before keep their room.
- With every wall full and the way in an open side, the **Class K extinguisher** goes on the outside of the built
  wall at that end, with a note, as it already does beside a closed door.
- **A drain close beside the interceptor outlet line** (an L with its left side open) left a 7" piece between the
  wye and its 45. Where the drain runs less than a fitting's length beside the line, it now comes in from above on a
  rolled wye, still at 45 degrees (IPC 706.3), with room for both fittings. A plain 45 is kept wherever one can be
  had.
- **Diffusers in one column** ("Grill, larger" as an L): the supply branch to the far one crossed the flex of the near
  one. Where a straight main cannot reach them apart, they now share a branch: it runs to the far diffuser, and the
  near one is fed by a round takeoff on it and a flex. Kitchens whose ducts were already clear keep their routes.
- **The combination waste-and-vent riser** left no pipe between its elbow and the reducer to the dry vent in Revit,
  so the vent was not connected. The planner now allows for a DWV reducer's real length (about its larger
  diameter).
- **P-traps in the pipe clash check.** A drain could run under a floor sink's trap with no clearance; the routes now
  keep clear of the trap's body.
- **"Could not lay out the kitchen"** on every kitchen with a hand sink: the walking distance shown beside step 4 failed
  and stopped the Create tab.
- **Kitchen Check** read a duct takeoff as a clash with the duct it sits on. A takeoff now counts as a joint.

### Known
- The pull station is shown at the door, with a note, where the door is closer than 10 ft to the hood.
- Hood types other than the wall canopy (island, back shelf) are not offered, so only the wall-canopy rates are used.

## 1.5.0 — 2026-12-07

### Added
- **Unit marker.** Everything of a kitchen carries `ODI Unit ID` and `ODI Unit`, like the restrooms and coolers: walls the
  tool drew, finishes, door, Room, equipment, pipes, ducts and clearances. The **Select Unit** button selects all of it or
  one part. A copied kitchen gets an ID of its own when it is updated.
- **Equipment list.** Untick an item to leave it out, pick another kind to swap it, or add one. In a kitchen you arranged,
  what does not fit says why and offers the larger room that would do.
- **No Type I hood.** The hood, its fire suppression, exhaust and makeup air and the appliances that need them go away.
- **12" between cleaning sinks and cooking, prep or refrigeration.** A splash guard where the 12" cannot be had, or
  everywhere if you choose it. The distance can be set.
- **Drying shelf** above the 3-compartment sink.
- **The way in.** One 36" leaf swinging both ways, on any side, or a pair.
- **Walls, side by side.** Wall, wall behind the equipment only, food display counter, or open. The hood wall stays.
- **Layouts with these choices**: straight and L, hood at either end, each with its area. Presets: No hood, Open front
  counter, Galley, L-shaped.
- **In a room that is there**: its own door is read, the hood goes on the best wall, and its area is compared with the
  smallest that would do.

### Changed
- The kitchen starts as a rectangle. The steps are hood and cook line, prep, cleaning, hand sinks, cold, aisle, the way in,
  walls, and the bend last.
- The L is the rectangle bent: equipment on both sides of both wings, the longer outer side included in the size.
- Hoods come in 4, 6, 8, 10 and 12 ft and on in steps of 2 ft. Prep goes opposite the cook line first; the cleaning sinks
  stay together, the mop basin at the edge.
- The default kitchen is 171 sf (was 190).
- **Place** without a room: pick the insertion point, a second point along the hood wall, then the side, all with snaps.
  The line follows a wall it is on. Walls already there are used. The picking is in `odishared/placing.py`, for the other layout tools to use too.

### Fixed
- Updating a copied kitchen no longer leaves the copied pipes and ducts under the new ones.
- An error while the piping is drawn no longer deletes the fixture it names, and a failed update takes itself back whole.
- Update no longer takes a nearby kitchen's grease interceptor or roof units for its own.
- The hinge side of an existing door is read correctly.

### Known
- A few layouts keep a duct or pipe clash warning (Galley, some L and open-front kitchens). The largest cook line with open
  ends or a counter cannot always be planned.

## 1.4.0 — 2026-12-07

### Added
- **Arrange it yourself.** Click an item in the plan, then its arrows (or the arrow keys).
  - **Move left / right** changes places with the next item. At the end of the wall it goes round to the other end and
    the others close up. Under the hood, appliances change places inside the cook line.
  - **1"** moves it an inch (Shift + arrow key) and pushes what it touches.
  - **Wall** sends that one item to another wall; the items there make room.
  - **Keep together with** makes neighbours move as one. The hood and its cook line always do.
  - Every move is checked first: work aisles, door, hood, corners. Without clearance the item goes on to the next place
    that has it, or nothing moves and the reason is shown, with the larger room that would do.
  - The room keeps its size while you arrange. Outlets, floor sinks, fire devices, pipes, ducts and circuits follow.
  - **Undo**, and **Arrange automatically** to give your arrangement up.
- **Open L.** Two walls in a corner and no other wall: the kitchen is the two wings along them.
  - Floor tile, ceiling, lights, cooling and area cover the L only. Both hands, hood at either end.
  - The four open edges stand on named reference planes, with room separation lines on them. Move a plane and the room
    follows; Update then redraws the floor, ceiling and devices.
  - *Its two walls are there*: Place asks for the hood wall, the other wall and a point inside, and makes no walls.
  - L-shaped rooms are read as an L, in Create new and in Check room.

### Changed
- The wall under Selection now moves the selected item only. The walls under Properties still apply to all of a kind.
- The plan has the hood wall at the bottom, left and right as in a Revit plan. It was drawn as a mirror image of what was
  built.

### Fixed
- Placing from the other end of the hood wall built the mirror image, and gas and drain lines missed their appliances.
  Pick either end now. Two existing walls that make the other corner get a message naming the layout to choose.
- Water risers beside the water heater use narrow gaps in the wall they used to pass over.

## 1.3.0 — 2026-12-06

### Added
- **New window, like ADA Restroom.** One window stays open while you work in Revit, with two tabs.
  - **Create new**
    - Ten numbered steps in placement order: hood and cook line, prep, cleaning, hand sinks, access, refrigerator and
      freezer, fire protection, power, gas / water / drains, finishes. Each shows what the layout made of it.
    - Chips compare the layouts (rectangle, L, galley, hood left or right) by area.
    - When a check fails, **How to pass** lists changes that were tested.
    - The plan zooms and pans. Click an item to move it to another wall, add or remove one, or wire it direct.
  - **Check room**
    - Follows the room and every change you make in Revit.
    - Lists the missing equipment and what an update would change. Switch the plan between **As built** and
      **After update**.
- **Update model.** Move, add or delete equipment in Revit, then click Update model. One undo step:
  - the hood takes the next stock size over the cook line;
  - outlets, switches, fire devices, floor sinks and stainless follow;
  - items required by code are added;
  - the tool's pipes, gas, ducts and circuits are drawn again from the connectors.
  Your own equipment is not moved. The design settings are stored with the room.
- **Hood length: Auto.** Cook line plus 6" each side, next stock size (4 to 16 ft). New 36" six-burner range, in the
  default line.
- **Layouts.** L (hood wall and one side wall) and galley, besides the rectangle. Each side can be a wall, open, or a
  counter with food display. Open sides get room separation lines.
- **Power.**
  - Every powered item has a GFCI outlet, or a disconnect when wired direct, on its own circuit.
  - Volts, poles, load and breaker are scheduled and made as Revit circuits on the panel you pick.
  - GFCI outlets over tables, a light switch at the door and a hood switch.
- **Gas.** Each unit has its own regulator and shutoff. The main runs above the ceiling or under the floor, sized from
  the meter.
- **Fire.** Suppression size (flow points and tanks); fuel and power shutoff with reset by the hood.
- **Finishes.** Stainless wall at the hood, 18" past each end; 6x6 red quarry tile floor.

### Changed
- Required items now include a refrigerator (by code) and a freezer, the shutoff, switches, lights, and an outlet or
  disconnect for each powered item.
- Hand sinks are moved or added when a station is out of reach.
- Pipe and duct routing tries other lines when the first one clashes.
- The equipment is no longer grouped by default, so items can be moved on their own.
- Routing is 4 to 7 times faster, with the same results. Place builds the routes the window shows, planned for the
  wall type picked. Check room reads only what is near the room.

### Fixed
- Circuits go on the panel with their volts, poles and load. Families made by an older version are made again.
- Update keeps circuits that did not change and clears the spare breakers it leaves, so new circuits find a slot.
- Drain fittings are spaced by the size Revit makes them, so short pieces no longer leave open ends.
- Check room works in a room with no hood.
- The water heater stays above the mop sink when a hand sink stands beside it.

## 1.2.0 — 2026-12-06

### Added
- **3D clearance zones.**
  - Clearances are now `ODI - Clearance Zone` instances, a Generic Model shared with the other ODI tools, instead
    of dashed detail lines.
  - Each zone has a name, a kind, the item it belongs to, the code section, a status (Clear, or what stands in
    it), its size and its area.
  - Zones are numbered CL-###, tagged in the plan, and listed in the `ODI Clearances` schedule.
  - Kitchen Check replaces the zones it placed in the room before.
  - Zones are transparent solids in 3D and dashed outlines in plan, and report their volume.
  - Each zone is linked to its item. **Clearances > Update Clearances** moves it after the item moves; zones you
    moved or resized yourself are kept.
  - **Clearances > Show / Hide Clearances** turns them off in the active view (Shift+Click: every plan and 3D view).
  - The dashed-line fallback is gone; if the family cannot be made, the notes say so.
- **Identification parameters.**
  - The build writes `ODI Item Key` (what the item is) and `ODI Item Source` on everything it places.
  - Kitchen Check reads the key first, so a renamed or replaced family is still recognized. Type the key on your
    own families to have them checked.
- **Assemblies.**
  - Companions are linked to the item they belong with: the suppression cabinet, pull station and Class K
    extinguisher to the hood; the water heater to the mop sink; each floor sink to what drains into it.
  - Each link is stored as `ODI Item Parent` and `ODI Item Offset`.
  - Kitchen Check lists companions left behind when their parent was moved, and **Bring companions back** moves
    them back beside it.
- **Required items.**
  - Kitchen Check lists what the room needs and does not have:
    - by code: hand sink, 3-compartment sink, service sink;
    - by what is in it: the hood's suppression, pull station and Class K extinguisher; floor sinks for indirect
      waste; the mop sink's water heater; a hood over grease-producing cooking;
    - by its design: items in the line that are no longer there.
  - Each missing item gets a suggested spot. Spots follow the build's own placement rules and order: floor items
    first, wall devices around them. A suggested sink brings its floor sink.
  - Suggested spots show violet in the Kitchen Check plan. **Show suggested spots** places them in the model as
    Information zones.

- **Built MEP checks.** Kitchen Check now reads the pipes and ducts actually modeled. It follows the connectors from
  the kitchen's items and from pipes and ducts over the room, out to the interceptor and the roof units. It checks
  them in a new **Built MEP** group:
  - equipment connectors left unconnected and pipe ends left open (vents through the roof, indirect waste over a
    receptor, and service connections outside the room are recognized);
  - drain slope (IPC 704.1);
  - traps at floor sinks and the mop sink;
  - indirect-waste air gaps (no direct connection);
  - grease receptors draining to the interceptor, and hand sinks not draining to it;
  - venting to a vent through the roof;
  - pipe sizes against the connectors and the planned gas and water mains;
  - hood to exhaust fan and makeup-air unit;
  - cooling terminals;
  - clashes.
  The Kitchen Check plan draws the networks as built. If nothing has been modeled yet, it draws the planned ones.

### Fixed
- The P-traps set straight on a floor sink or mop sink outlet are now connected to it. They were placed in line
  but left unjoined.
- Kitchen Check reads the buried grease interceptor and the roof units outside the room. It no longer reports
  the interceptor as not placed.

### Changed
- Indirect waste lines from the 3-compartment sink and the ice machine now fall 1/4" per ft to their floor sinks.
  They were level.
- The companion steps of the layout (water heater, floor sinks, suppression, pull station, Class K
  extinguisher) are separate functions, shared by the build and the suggestions. Layouts are unchanged.
- MEP P-traps are no longer listed as "not recognized" in Kitchen Check.

## 1.1.0 — 2026-12-05

### Added
- **Piping, modeled as connected Revit pipe networks.**
  - **Grease waste.** Every grease receptor (floor sinks, mop sink) has its own 3" P-trap. The receptors drain
    through a 4" combination waste-and-vent line below the slab at 1/4" per ft. Branches enter the side of
    the line. It has a floor cleanout and a 2" dry vent at the upper end, and a two-way cleanout outside.
  - **3-compartment sink.** Each bowl drains separately, through its own air gap, into a floor sink.
  - **Hand sinks.** They drain to a separate sanitary line that does not pass through the interceptor. It joins
    the interceptor's outlet line outside.
  - **Venting.** Vent risers run in the walls to a vent header above the ceiling and up to one vent through the
    roof, at least 10 ft from the air intakes.
  - **Water.** Cold and hot mains are sized by fixture units (WSFU). The hot main starts at the tankless water
    heater above the mop sink. Its T&P relief and condensate drain to the mop sink.
  - **Gas.** The gas main, a manifold behind the cook line and the water-heater line are sized from IFGC
    Table 402.4(2). Every connection has a 3" sediment trap.
- **Grease interceptor.** A precast concrete gravity unit, buried outside the building; it is never placed
  inside. Its size comes from the DFU of everything that drains to it (IPC 709.1, 709.2 and 709.4), looked up in
  UPC Table 1014.3.6. The minimum is 500 gal and can be changed, or the size can be set directly. The unit is set
  deep enough that its inlet sits at the invert of the building drain.
- **Exhaust and makeup air.**
  - An upblast exhaust fan on the roof is connected to the hood collar by a welded grease duct. The fan's cfm,
    static pressure and duct velocity are calculated and checked.
  - A rooftop makeup-air unit is ducted to the hood's supply plenum, or to ceiling diffusers.
  - Both roof units are kept at least 10 ft from the exhaust fan.
- **Kitchen cooling.** The cooling load is calculated to size a rooftop unit. The unit has its own supply and
  return duct networks, with flex connections to the diffusers and grilles.
- **Ceiling.** A dedicated 2x4 washable ceiling, with sealed 2x4 LED troffers sized by the lumen method for
  50 fc (FDA 6-303.11).
- **Kitchen Check.** New checks cover:
  - the fan's cfm and static pressure, and the duct velocity;
  - 10 ft separation between the exhaust fan and the intakes, and between the vent through the roof and the
    intakes;
  - trap arms and combination-waste drops;
  - gas and water sizes;
  - the cooling unit and its terminals;
  - light levels;
  - clashes and pieces too short for their fittings.
- **Dialog.**
  - New options: cooling, lights, receptacles, the building-sewer side, roof height, the interceptor minimum
    and a forced interceptor size.
  - The model options now include **Piping and ducts** and **Kitchen ceiling**.
  - The plan view draws every network, and the outside interceptor and roof units.

## 1.0.0 — 2026-12-05

### Added
- **Kitchens pulldown with two buttons.**
  - **Commercial Kitchen** lays out a compact convenience-store kitchen (7-Eleven / QuikTrip scale) and models it.
  - **Kitchen Check** reads a Room that already exists and checks it against the same rules.
- **Layout engine (sprites + rules), the same approach as ADA Restroom.** Every item has a footprint, heights,
  a mount type (floor, wall, high wall, ceiling, under-counter, in-floor, exterior, on the hood) and the clear
  zones it carries. The layout steps are:
  1. Place the door.
  2. Place the hood and the cooking line centred under it.
  3. Pack the floor items along the walls.
  4. Add the plumbing items: grease interceptor, tankless water heater near the mop sink, floor sinks shared
     within 48", a floor drain in front of the hood, and a receptor for the water heater relief line.
  5. Add the fire devices: hood suppression pull station, Class K extinguisher, horn/strobe, heat detector.
  6. Add makeup-air diffusers.
- **Smallest room.** With **Optimize**, the engine finds the smallest room within a maximum length:width ratio
  that still passes every check. It also tries each door position when the door is set to **Auto**. With
  **Fixed size** it lays the items out in your room and reports anything that does not fit.
- **Default kit.** Includes:
  - an 8 ft Type I wall canopy hood over 2 fryers and a 36" griddle;
  - a prep table and a ventless oven;
  - a 3-compartment sink, 2 hand sinks, a dump sink and a mop sink;
  - a 1-door reach-in refrigerator, a 1-door reach-in freezer and an ice machine;
  - floor sinks (pan type), a grease interceptor and a tankless water heater;
  - hood suppression with a manual pull, a Class K extinguisher, a horn/strobe and a heat detector;
  - makeup air.
  Every item can be added, removed or swapped in the dialog.
- **Code checks.** Each check is listed with its section. Check the requirements of your jurisdiction; local
  amendments and health departments vary.

  | Area | Checks |
  |---|---|
  | Hood | IMC 507.12 6" overhang; IMC 507.13 exhaust cfm per ft by duty; IMC 506.3.4 duct velocity ≥ 500 fpm; IMC 508.1 makeup air (85 % by default). |
  | Cooking line | NFPA 96 12.1.2.3 fryer 16" from open flames, or a steel baffle (added automatically). |
  | Hand sinks | FDA Food Code 5-203.11 / 5-204.11 hand sinks within reach of each station (20 ft by default, editable). Splash guard when a sink is within 18" of food prep or a ware sink. |
  | Indirect waste | IPC 802 indirect waste to a floor sink within 48". |
  | Water heater | IPC 504.6 relief to a receptor; 30" access in front. |
  | Fire alarm | IFC 904.13.1.1 manual pull 10–20 ft from the hood on the egress path; NFPA 10 Class K extinguisher within 30 ft; horn/strobe; heat detector. |
  | Aisles | 36" minimum, 42" work aisle and 48" between opposed lines; the door keeps its egress clearance. |
- **Calculations** shown beside the plan:
  - hood exhaust cfm, duct size (round and rectangular) and velocity;
  - makeup air, transfer air and number of diffusers;
  - tankless water heater peak gpm and number of units, using use temperatures and diversity;
  - grease interceptor size (PDI G101);
  - plumbing fixture units and gas / electric load totals.
- **Modelling.** The tool places the following into the model and groups them:
  - walls (exterior face out);
  - the door, with its swing and hand;
  - a KITCHEN room;
  - every item as an **ODI - CK ...** family, generated from the Generic Model template on first use and
    saved to `_Resources`, with pipe connectors;
  - the hood, sized by instance parameters;
  - an exhaust duct riser;
  - dashed clearance lines in an "ODI Kitchen Clearance" line style.

  Lay out the kitchen either in a selected Room or at three picked points.
- **Kitchen Check.** Reads the Room's walls, door and the families inside it, including your own families
  recognised by name (fryer, 3-compartment sink, hand sink, floor sink …). It turns the plan so the hood is on
  the back wall, then runs the same rules. Click a check or an item in the plan to select the element in
  Revit. Pull stations just outside the room are read as well.
