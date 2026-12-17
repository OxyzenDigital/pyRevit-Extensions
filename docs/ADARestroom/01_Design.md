# ADA Restroom: design basis

What the ADA Restroom tool (Modeling > Restrooms) builds and checks, and why. Every value below is in
`lib/adarestroom/catalog.py`, with the code section beside it; the checks are in `rules.py`, `layout.py` and
`plumbing.py`. Each rule is marked:

- **Code**: the 2010 ADA Standards (ADA), the International Plumbing, Building or Mechanical Code (IPC, IBC, IMC) or
  NFPA 72. Check the edition and the amendments your jurisdiction adopted.
- **ODI**: a choice of this tool where the codes say nothing, kept so the rooms come out the same each time.

Verify every value against the adopted local code and the manufacturers' cut sheets before issuing drawings.

For the Dallas, Texas project, the city's [construction-code page](https://dallascityhall.com/departments/sustainabledevelopment/buildinginspection/pages/know_code.aspx)
lists the 2021 IPC with Dallas amendments. The permit date and applicable electrical edition are not yet confirmed:
the city page's electrical listing is inconsistent with its linked amendments, while
[TDLR adopted the 2026 NEC](https://www.tdlr.texas.gov/news/rulemaking/2026/09/01/commission-adopts-rules-12/)
as the state electrical code effective September 1, 2026. Confirm the permit's edition and amendments with the AHJ;
these references do not establish that the tool checks all applicable provisions.

## 1. What it makes

A single-user toilet room: one water closet, one lavatory, a urinal in a men's room, grab bars, the accessories
and the door, laid out to pass every check below in the smallest room it can, or in a room you already have.
Several can go side by side in a row, sharing their side walls and one drain main.

In the model, as you choose (Create tab, In the model):

- the fixtures and accessories (ODI families from `Restrooms.pulldown/_Resources`, or your own made the standard
  with **Prepare Family**);
- base walls and the door (a fresh model), or nothing of the kind when it is placed in an existing Room;
- finish walls, floor finish and ceiling;
- the clearances as `ODI - Clearance Zone` (the family the kitchen tools use): WC clear floor space, lavatory clear
  floor space, the 60" turning circle;
- reference planes, a Room per restroom;
- the basic rough-in of drain, cold and hot water, each up to a cut-off the building's pipe joins (section 5);
- lights, switch, sensors, exhaust fan, supply grille, strobe and emergency light, and the ducts, power circuits and conduit stub-ups as chosen (section 8).

Everything carries `ODI Unit ID` and `ODI Unit`, so **Select Unit** finds the whole restroom.

## 2. The window

One window, two tabs, under `docs/UI_STANDARD.md`. Both have the same three columns, with splitters between them:
**Properties** on the left (settings only), the plan in the middle with a toolbar above it and its view bar below, and
the results on the right: **Checks** (open first, How to pass on top), **Selection**, **Systems**, then
**Numbers** in Create and **Items** in Check (what stands in the room, what changed, what was not recognized).

The **ADA Restroom** ribbon entry opens this unified window (with **Prepare Family** alongside it in the Restrooms pulldown). With nothing selected, the
window starts a new smallest-room search using the current fixture and accessory choices.

**A room selected, both tabs work on it** (`app.route`, `createtab.open_room`, `follow_room`), whether it was selected
before the window opened or after. It opens on Create with the arrangement in that room, also when something stands in
it. **Check** only checks what stands in the room; it asks for a missing fixture only in a restroom the tool placed.
Create opens the restroom the tool placed there as it stands; in any other room it lays out within the walls, around the
door, a WC that stands and whatever else is there, and lays out again when the walls or the door change in Revit. A room
it cannot use is named with the reason, and no layout of another size is shown for it. What was arranged by hand is let go
for another room only after asking.

- **Create** lays out a new restroom or edits a placed one. The Properties column is in the order you decide:
  Restroom, Fixture count, Size, Door and corridor, Fixtures, Accessories, Walls and finishes, Plumbing, Ventilation
  (HVAC), Electrical & lighting, Placement in the model, In the model. The **placement steps** row sets door, WC,
  lavatory and urinal one by one; **Arrange for me** sets them all back to Auto and finds the smallest room that
  passes. Click an item in the plan, then use the toolbar: the arrows move it to the next
  place (see "Moving an item"; Shift: 1"; the arrow keys too), **Take out** (Delete) leaves it out, **Undo** (Ctrl+Z) goes back one
  change. Its family, wall and exact offset are under Selection. When placing in an existing Room or editing a
  placed restroom, **Existing systems audit** (Systems) displays the per-discipline scan (`DWV`, `Water`, `HVAC`, `Electrical`)
  and lets you keep the `Auto (Keep if sized)` recommendation or override to `Keep & Tie-In`, `Rebuild`, or `Skip`.
- **Moving an item** (single-user rooms, `arrange.py`). An arrow takes the selected item to the next place it can stand:
  it changes places with its neighbor, goes to the end of the free wall, then round the corner onto the next wall, going
  on the same way round the room. The others make room, in this order:
  1. What takes floor (lavatory, urinal, changing station) never gives way to what hangs on a wall. When one of them
     moves, the others keep their place if they can, else go to the nearest one. Where that does not clear a place, what
     hangs on the walls is let go and placed round it anew, then the fixtures after it in the order WC, lavatory, urinal,
     changing station (`arrange.levels`), on another wall if they must.
  2. What serves something stays by it and goes along: the mirror over the lavatory, the soap within 12" of its side and
     the receptacle within 30" (round a near corner too), seat covers and napkin disposal by the WC, the switch by the
     door's latch, the emergency light over or beside the door.
  3. The rest (towels, dryer, hook, strobe) goes to the nearest free place on its wall, else where the
     layout would put it.

  The **WC** goes from corner to corner, on either wall of each (eight places), its centerline 16"-18" off the wall beside
  it, its bars and paper with it, and the room is laid out again round it: the door stays at its end when it can, then your
  lavatory and urinal steps hold when they can. In a room you pick the walls stay, and a corner that
  fails a check is passed over; where the room fails already, each corner is shown with what is to fix there. With the size free the room takes the size that corner needs. In a
  placed restroom the WC goes to the other corners too: the room, its door and what is yours in it stay where they are, and
  Update builds the rest in the new corner (`createtab._turn`, `edit.update(turned=True)`: the same room, its frame turned).
  Only a WC that stood in the room before stays. Selecting the door, the sign, a bar or the paper and pressing an arrow says what moves it.

  A place that would make a check fail, or leave an
  item out, is passed over, and the status line says why and what made room. When no place works in the smallest room, the
  room grows by the least that gives it one; within walls that stand it goes along its own wall as far as it can (`arrange.slide`),
  else to the nearest place where only a check on what hangs on the walls fails (the mirror's privacy). The status line names
  every check a move costs. The wall list under Selection follows the same rules; a typed
  offset is exact. In a multi-user room an arrow goes 6" along the wall and what is in the way makes room.
- **Check** reads a placed restroom (or any toilet room with fixtures in it) back from the model and checks it.
  A single-user room without a recognized water closet or lavatory fails the restroom fixture check; unrecognized
  families may need identification. Recognized fixtures are also checked for open or unclassified piping connectors
  and missing expected connector types. Connected connectors do not prove that the network, sizing or venting is
  correct. A line of the Checks list, or a marker on the plan, selects the item in Revit and zooms to it.
  **Connect matching ends** previews a limited repair for existing single-user rooms: it connects only unique,
  coincident, same-service, same-size, oppositely oriented fixture and pipe connectors whose assigned systems do not
  conflict. It does not move or route
  pipes or repair the remainder of the network. Apply refuses a changed preview and rolls back if a connection
  fails, geometry moves, or Revit creates a pipe or fitting. **Systems** lists each system of a
  placed restroom: its pieces, main size and whether it is open or joined at its cut-off. **Update systems** brings them
  up to date; **Pick cut-off…** and **Row's end** choose where one ends (section 5).

After Place or Update the Systems tab comes forward with the result. Both tabs show one Checks list: what is to fix, then what to look at, then what is met.

## 3. Placing

- **In a Room**: select or pick the Room, then its corridor wall. The layout is made for the real size between the
  walls, around the door that stands there. No base walls or Room are made; a door only when there is none. The room
  must be a closed rectangle with its door, if any, in the corridor wall. After picking or changing a room, review the
  refreshed preview and **Existing systems audit** (`systemaudit.py`), then choose Place again; confirmation is
  required before placement. Existing items that the placement path cannot safely reuse block placement rather than
  being duplicated. For existing MEP systems within the expanded room bounding box, `systemaudit.py` defaults to
  keeping properly sized systems (`Keep & Tie-In`) or connecting unambiguous open ends (`Connect exact`), while
  proposing `Rebuild` with an explicit reason when pipes/ducts are undersized, circuits are overloaded or lack a panel,
  or a blocking clash exists. What is built new follows section 5.
- **Along a line**: no Room (Esc), or a row of several: pick a reference plane, wall or line along the corridor
  wall and the side the restroom is on (Esc again: two points). **Reference plane** opens Revit's own tool first.
- **Against a wall, with offsets**: pick the wall and a point near the end to measure from.

Place shows the failing checks and asks "Place anyway?" before it builds a layout that fails.

### Which layout comes first

With no room given (`layout.rank` with `least`): a door that swings in where it complies, then the least area; among
layouts within 5% of the smallest (`SAME_AREA`), wet fixtures together, then the WC's wall on the sewer's side, then the
squarest. In a room that exists: the in-swing door, wet fixtures together, the sewer's side. "Together" is the run of wall
from the WC's edge to the lavatory's or urinal's edge, the shorter way round the room: 96" or less (`WET_TOGETHER`, a
planning value), so round a near corner counts as much as along the WC's own wall.

### A room that fails: the least change

Each offer is laid out and checked before it is shown (`createtab.room_fixes`), in this order: another arrangement within
the walls; one wall moved out, as little as it takes (`layout.least_moves`, up to 48"), or two when no single one does it;
one thing left out. The walls come from `odishared.roomwalls`: a side with a reason to stay (exterior, curtain, fixed) is not
offered and the window says why. A taken move shows in the plan at once, with a dashed line where the wall stands now; nothing
changes in the model. Place names the walls, how far, and what moves with them; on yes the walls move, the room is read
again and the restroom is built, all in one transaction group: one Undo, and the walls go back when the build fails.

An accessory never costs the WC a corner: with no place by what it serves it goes to the next wall (`place_acc(last=)`).
While items are moved by hand the others stay by what they serve instead.

## 4. The checks

| Topic | Rule | Source |
|---|---|---|
| Turning space | 60" circle, may run under the lavatory only where knee and toe space allow | ADA 304.3, 306 |
| Door | 32" clear opening; the leaf the layout plans is the one placed | ADA 404.2.3 |
| Door, corridor side | 48" push side (in-swing), 60" pull side (out-swing) clear in the corridor | ADA 404.2.4 |
| Door, out-swing | open leaf may take 7" of the corridor's required width at most | IBC 1005.7.1 |
| Door, where | opens onto the corridor; in a row, never in a shared side wall | IBC 1020 |
| WC | centreline 16"-18" from the side wall; clearance 60" wide x 56" deep | ADA 604.2, 604.3 |
| WC seat | 17"-19" high | ADA 604.4 |
| Grab bars | side 42" long, from 12" max to 54" min off the rear wall; rear 36", 12" / 24" past the CL | ADA 604.5 |
| Grab bar space | 1 1/2" to the wall, 1 1/2" below, 12" above clear of other objects | ADA 609.3 |
| Flush control | open side, 44" max | ADA 604.6 |
| Toilet paper | dispenser position in front of the WC | ADA 604.7 |
| Lavatory | rim 34" max, 27" knee clearance, clear floor space 17" under it | ADA 606.3, 306 |
| Urinal | rim 17" max, 13 1/2" deep | ADA 605.2 |
| Mirror | reflecting surface bottom 40" max over the lavatory, 35" elsewhere | ADA 603.3 |
| Reach | operable parts 15"-48"; 44" over a 20"-25" deep obstruction | ADA 308.2 |
| Protruding objects | 4" max between 27" and 80" AFF | ADA 307.2 |
| Fixture spacing | 15" CL to side wall, 30" CL to CL | IPC 405.3.1 |
| Signage | 18"x18" clear floor space at the sign, beyond the door swing | ADA 703.4.2 |
| Emergency light | required over 300 sf | IBC 1008.3.3 |
| Mirror privacy | the mirror does not face the door opening (12" past the jambs) | ODI, on by default |
| Baby station | wall above it clear to 80"; hand dryer never above, 18" to the side | ODI |
| Light switch | 6" from the latch edge, within 18" of it | ODI |

## 5. Plumbing

- **Supply pressure**: static pressure, rise and losses give the pressure at the fixtures (`plumbing.py`). Preliminary.

### The basic rough-in (`roughmath.py`, `roughread.py`, `roughin.py`, `systems.py`)

Place, Update and **Update systems** all go through `systems.build`: one planner and one drawer for drain, cold water,
hot water, exhaust, supply and conduit.

- **Connection points.** A fixture is drawn to from its own connectors, 3 1/2" into the wall or straight down: lavatory
  drain, hot and cold; WC drain (floor or wall) and cold; urinal drain and cold; floor drain, with its trap primer's
  cold water off the nearest cold riser. A family without pipe connectors gets the standard points of `STANDARD` in
  `roughread.py` (ODI).
- **One main per system**, along the row, with a straight branch to each point. Cold and hot run above the ceiling,
  the drain below the floor, falling 1/4" per ft to 2 1/2" and 1/8" from 3" (IPC 704.1). Mains are sized from the
  fixture units on them (IPC Tables 709 and E103.3, preliminary).
- **Fittings** are the pipe or duct type's own, from its routing preferences. The tool makes and loads none; a
  reducer or bend Revit adds itself is kept track of and goes with its pipe.
- **Clash free within.** The planner keeps every piece clear of every other, hot and cold with 1 1/2" between for
  insulation, and clear of pipes, ducts and conduit that stand near the row (yours, in this model). Each system is
  drawn as a trial: where the type's fittings are longer than planned it is planned again wider apart. After drawing,
  the pieces are read back from Revit and checked against each other once more. A point with no clear way is not drawn;
  it is listed as a Fix with the reason.
- **Vents and cleanouts are not drawn** (nor the trap arm rules of IPC 906, 909 and 708 checked): they are for the
  plumbing design.
- **Vents that stand stay** (`vents.py`), whether an earlier version drew them or you did: Update never deletes or
  moves one, and new pipes keep clear of them (by their size, with no room for insulation). Where a drain is drawn
  again right under a vent, a tee of the pipe type takes the place of the bend when its top comes out at the vent's end
  (within 1/4"); as before, the vent stands on the tee without being joined to it, the boundary between the two
  systems. A vent the new drain does not reach is listed in Check, "Vent not joined to the new drain: check it"; click
  it to select it. A cleanout an earlier version drew in the drain main goes out with that main, and the result says
  so; any other stays, and is listed the same way.
- **The waste-water compass** points to the sewer. Create lays the room out for it: after the checks, the in-swing door
  and the wet fixtures gathered by the WC, the layout with the WC's wall on the sewer's side comes first: in a room you have before the
  smallest, with no room given among those within 5% of it (`layout.rank`, `sewer_side`). A WC that stands, your placement steps, items you placed and a placed room
  hold the layout; the line under the compass says so. Every system's cut-off goes to the end of the row it points to;
  square to the row, the end chosen under it. Before a room or line is picked the plan stands for the Revit view.

### Cut-offs and Update

- A **cut-off** is where a system stops and the building's begins: 12" or so past the end of the row, or where you pick
  one. It is kept on the row's first room. The other systems stay clear of the 36" past it.
- Draw your own pipe or duct on from it, and it stays yours: Update never deletes or moves it, and joins to it again.
  Same size and straight on is joined end to end; otherwise with the type's own bend or reducer. What that fitting
  takes off your pipe's end is given back before the next change.
- **Pick cut-off…** takes the open end of a pipe or duct of yours (same service, round); the next update runs to it.
  **Row's end** goes back.
- **Turning the compass** on a placed room takes the cut-offs to the other end at the next update. One your own pipe or
  duct is joined to stays, and the result says so.
- **Update draws again only what changed**: a system is planned as it would be now and compared with what was drawn and
  with what stands. The same, and every fixture joined: it is not touched. So an update after moving a lavatory leaves
  the ducts and conduit, and one with nothing to do changes nothing.
- **Never worse**: when the new way would connect fewer fixtures than are connected now, the row is left as it stood
  and the check says which and why.
- One undo step. Each network gets one Revit system, named as below.

### Reading the networks (`tiein.py`, `pipegraph.py`)

- A room placed before cut-offs were stored gets them found from the pipes: from the fixtures out through the connectors
  to where the network leaves (a joint to a pipe that is not the room's before an open end; the drain's lowest end, the
  water main's largest, the one farthest from the fixtures).
- The region an update takes out, per system, is everything joined to the row's fixtures and the pieces tagged with the
  row's IDs, up to the cut-off and never past it, never into another room's pieces; an untagged pipe that leads
  elsewhere stays (it is listed in Check). A pipe you lengthened past the cut-off is cut there and the outer part
  becomes yours.
- **Clean result**, after every build and in the Check tab, per system: open ends (other than the tie-in and the
  drain / vent boundary at each sanitary tee), fittings with an open connector, pipes shorter than 1/8", pipes
  lying over each other, ends at one point not joined, separate networks (one when clean), the row's pieces in no
  network, and whether every fixture of that system reaches the tie-in.
- **System names**: one Revit system per network, named "<abbreviation> <level>-<room number> <room name>" (the
  system type's abbreviation, else SAN / V / DCW / DHW): "SAN L1-104 MEN'S RESTROOM"; several rooms: "SAN
  L1-104/105/106 RESTROOMS" (their name when they share one), "SAN L1-104 TO 106 RESTROOMS" past 60 characters.
  Upper case, made unique with " (2)". A network that goes on into a building system past the tie-in keeps that
  system's name, and Check says so.

## 6. Fixture count

`fixturecount.py`, IBC 2024 Table 2902.1 (**Code**; many states amend these ratios; read from a public copy of the IBC, not
the ICC's own). The occupant load is split evenly between
men and women (2902.1.1); every count is rounded up, at least one of each where anyone is.

| Occupancy | WC men | WC women | Lavatory | Urinals for | One single-user room up to |
|---|---|---|---|---|---|
| B Business | 1 per 25 for the first 50, then 1 per 50 | same | 1 per 40 for the first 80, then 1 per 80 | 50 % | 25 |
| M Mercantile | 1 per 500 | 1 per 500 | 1 per 750 | 50 % | 100 |
| B Ambulatory care, outpatient clinics | as B | as B | 1 per 50 | 50 % | 25 |
| A-2 Restaurants, banquet halls, event center with food and drink | 1 per 75 | 1 per 75 | 1 per 200 | 67 % | 15 |
| A-2 Nightclubs, bars | 1 per 40 | 1 per 40 | 1 per 75 | 67 % | 15 |
| A-2 Casino gaming areas | 1 per 100 for the first 400, then 1 per 250 | 1 per 50 for the first 400, then 1 per 150 | 1 per 250 for the first 750, then 1 per 500 | 67 % | 15 |
| A-1 Theaters | 1 per 125 | 1 per 65 | 1 per 200 | 67 % | 15 |
| A-3 Galleries, gyms, libraries, community and exhibition halls, event center | 1 per 125 | 1 per 65 | 1 per 200 | 67 % | 15 |
| A-3 Worship | 1 per 150 | 1 per 75 | 1 per 200 | 67 % | 15 |
| A-3 Terminals | 1 per 500 | 1 per 500 | 1 per 750 | 67 % | 15 |
| A-4 Arenas, A-5 Stadiums | 1 per 75 for the first 1,500, then 1 per 120 | 1 per 40 for the first 1,520, then 1 per 60 | men 1 per 200, women 1 per 150 | 67 % | 15 |
| E Educational | 1 per 50 | 1 per 50 | 1 per 50 | 67 % | 15 |
| F Factory, S Storage | 1 per 100 | 1 per 100 | 1 per 100 | 50 % | 15 |

Urinals stand for at most that part of the men's water closets (IPC 424.2; the two shares are from the IPC edition
before, not confirmed in 2024), and one WC always stays. "Event center" is not a group of its own in the IBC: the building
official decides between A-2 and A-3. Under 50 occupants an assembly space is Group B (IBC 303.1.1). Institutional and
residential rows count by bed or unit and are left out. A room with 6 or
more WCs and urinals gets an ambulatory stall as well as the accessible one (ADA 213.3.1).

## 7. Multi-stall rooms

`multistall.py` lays out a men's or women's room from the fixture count (section 6). Along the back wall: the
accessible stall in the corner, an ambulatory stall where the room has 6 or more WCs and urinals, the other stalls,
then the urinals with screens. The lavatories stand on the front wall, or a side wall, the entry door at either
end of the front wall. `multistall.arrange` tries the stalls from either end, the door at either end and the lavatories
where they fit, and takes the one with the fewest failing checks, then the fewest warnings. With no occupant load typed it
starts from 2 WCs, 1 urinal and 2 lavatories (women: 3 WCs), or fewer when the room holds fewer. Lavatories are set along the row at least 15" from any WC's or urinal's drain, so the wyes on the drain main fit. The size follows from what is in it, or a given size is checked.

| Part | Rule | Source |
|---|---|---|
| Accessible stall | 60" wide, 56" (wall-hung) / 59" (floor WC) deep; WC 16"-18" from the side wall | ADA 604.8.1.1, 604.2 |
| Its door | 32" clear, in the front, within 4" of the side away from the WC, swings out; 60" deep and 18" past the latch clear in front | ADA 604.8.1.2, 404.2.4 |
| Toe clearance | partitions 12" off the floor (9" needed) | ADA 604.8.1.4 |
| Ambulatory stall | 35"-37" wide, 60" deep, door out, grab bars both sides; WC 17"-19" from a side | ADA 604.8.2, 604.2 |
| Other stalls | 36" x 60", 24" door swinging in (30" x 60" minimum) | IPC 405.3.3 |
| Urinals | 15" to the partition or wall, 30" apart, a partition each side, 18" from the wall or 6" past the urinal, 12" to 60" off the floor; one at 17" rim | IPC 405.3.1, 405.3.5; ADA 213.3.3 |
| Urinal privacy | no urinal in view from the corridor with the entry door open (warning) | practice |
| Lavatories | one at 34" rim with knee clearance; clear of the entry door's maneuvering clearance (60" deep, 18" past the latch when it swings in) | ADA 213.3.4, 404.2.4 |
| Turning space | a 60" circle clear of everything (knee space under the lavatories counts) | ADA 304.3 |
| Clearances | nothing stands in a clear floor space, the entry door's maneuvering clearance or the accessible stall door's pull side; nothing overlaps | ADA 305, 404.2.4 |
| Fixture count | as many WCs, urinals and lavatories as the count asks, once an occupant load is typed | IBC 2902.1 |

**Stall setup** sets any of it by hand: stalls, urinals, lavatories, ambulatory stall, stall width and depth. A changed
setup arranges the room again (Undo brings yours back).

**In a room that is there** the stalls take the size between its walls and go round its door, its columns and whatever else
stands in it (`multibuild.build_in_room`). The door never moves. A room with plumbing fixtures in it already is not built in.

**When they do not fit** (`multifix.py`), How to pass offers, each tried: your arrangement let go, the wall that moves least or
two (`odishared.leastmoves`, within the limits `roomwalls` read; the corridor stays wide enough for the entry door), or one
fixture less, two when one is not enough. With an occupant load typed, the offer says when the fixture count then fails. A
wall moves in the plan first; Place asks, moves it, and builds in the room as it is then, in one Undo.

**A mirrored pair** (`multipair.py`): men's and women's rooms back to back (same width, two walls with the pipe space
between) or sharing the left or right wall (same depth, one wall). The other room is this one's mirror image, its stalls and
door at the same ends where it passes so, until you arrange it by hand; only the shared size follows then. Pipe space back
to back: 18" with wall-hung WCs, 12" with urinals, 8" with floor WCs. That is practice, not code: the plumbing design
confirms it, and another size can be typed. Each room has its own restroom ID and is updated by itself.

### Arranging by hand

The first arrangement is only a start (a *state*: where each stall, urinal, lavatory and the entry door is).
`multiedit.py` changes only what the user asks - step along its wall, another wall, flip, take out, add - and
`multistall.realize()` gives the items and checks of what is there; nothing is re-planned. After a move:

1. it is kept when no more checks fail than before;
2. else what is in the way gives way - the smallest move of the *other* thing that clears it
   (`multiedit.make_room`, never what the user moved);
3. else the move is refused, the status bar says why, and How to pass lists the moves that would make room.

`multiedit.fixes()` finds those moves: for an overlap, the two shortest pushes along its wall that take one thing
clear of the other; for a spacing check, the shortest move that meets it; a lavatory or the door to another wall.
Each must make fewer checks fail. **Add** (`multiedit.place_new`) puts the new item where no check fails that did not
fail before - on its wall (a lavatory on any wall), nearest the others of its kind; else the others give way; else
nothing changes and the reason is shown. **Arrange for me** makes a new arrangement from the fixture count (Undo brings
the old one back). The arrangement is saved with the room (`multi_state`).

### Placed: checked and edited

Each fixture the tool places keeps its item key (`stall2_wc`, `urinal1`, `lav1`). `multiread.py` measures where
the WCs, urinals, lavatories and entry door stand now, in the room's frame (its markers), and moves the saved
arrangement to match (`multiedit.measured_state`: a stall follows its WC; a lavatory goes to the wall it is
nearest; what was deleted is left out). The Check tab draws and checks that, with the same rules as in Create, and
lists what changed since it was placed. **Edit layout** opens the same arrangement in Create; **Update**
(`multibuild.update`) keeps the base walls, the Room and the restroom's ID, places the fixtures, partitions, grab
bars and entry door again, and rebuilds the drains and water of the row.

## 8. Ventilation, power, light and conduit

Light fixture, occupancy sensor (switch or ceiling), GFCI by the lavatory, exhaust fan with a supply grille at
80 % of the exhaust so the room stays negative (IMC 403.2.1), strobe with its lens at 80"-96" AFF (NFPA 72 18.5.5),
emergency light over the door.

- **Ducts**: a collar on each fan or grille, a round main above the ceiling at up to 700 fpm, and a cut-off, planned and
  updated with the pipes (section 5). The preferred duct type is under Ventilation (round, with a bend in its routing
  preferences).
- **Circuits (`elecmath.py`, `elec.py`)**: groups the devices into 120 V circuits (lighting and exhaust fan 20 A, GFCI
  receptacle 20 A, hand dryer its own 20 A; a strobe gets a note, not a circuit) on the chosen panel. An update keeps
  the circuits that fit and adds the devices that have none.
- **Conduit stub-ups**: from each power device up the wall to 6" above the ceiling, for the electrician to go on from.
- **Power checks (`powercheck.py`)**: Check reports recognized host-room receptacles, lights, exhaust fans, hand dryers
  and water heaters with missing power circuits, unassigned panels, zero modeled loads or ratings, and modeled current
  above the circuit rating. Equipment recognition uses family names and room membership; linked devices and equipment not
  recognized are not verified. These preliminary checks do not establish suitable conductor sizing, GFCI protection,
  complete loads or code compliance.

## 9. Limits

- Multi-stall rooms: stalls and urinals stand on the back wall. Update keeps the room's size, its base walls and its
  Room, and places its contents again; there is no "keep what you changed" per item as in single-user rooms (what
  you moved in Revit is read into the arrangement first, so it stays where it is).
- A restroom inside a group can be checked but not updated; ungroup it first.
- The rough-in is a start for the plumbing, mechanical and electrical design, not the design: no vents, cleanouts,
  valves, traps or heater, preliminary sizes, and clashes checked only among pipes, ducts and conduit of this model
  (not walls, structure, ceilings' fixtures or linked models).
- Select a pipe fitting or fitting type and use **Prepare Family** to add the five ODI restroom and unit tracking
  parameters to the loaded family; this does not change its connectors or routing rules.

## 10. Files and tests

- `lib/adarestroom`: `catalog.py` (values), `rules.py` / `layout.py` (checks and the layout search), `plumbing.py`,
  `roughmath.py` (the rough-in planner), `pipegraph.py`, `elecmath.py`, `systemaudit.py` (pure Python); `builder.py`,
  `roughread.py`, `roughin.py`, `vents.py`, `systems.py`, `elec.py`, `tiein.py`, `powercheck.py`, `pipetypes.py`, `roomscene.py`,
  `edit.py` (Revit); `app.py`, `createtab.py`, `multitab.py`, `multipair.py` (the mirrored pair's geometry), `multifix.py` (stalls in a room too small), `settings.py`, `planview.py` (window); `prepare.py`
  (Prepare Family).
- The networks drawn before `roughin.py` (`dwvmath.py`, `supplymath.py`, `hvacmath.py`, `piperoute.py`, and the build
  parts of `dwv.py`, `supply.py`, `hvac.py`, `elec.py`) are no longer called by the window. Some of their readers still are.
- Tests: `python dev_tools/verify_adarestroom.py`, `verify_clearance.py`, `verify_flow.py`.
