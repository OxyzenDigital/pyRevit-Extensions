# ADA Restroom: design basis

What the ADA Restroom tool (Modeling > Restrooms) builds and checks, and why. Every value below is in
`lib/adarestroom/catalog.py`, with the code section beside it; the checks are in `rules.py`, `layout.py` and
`dwvmath.py`. Each rule is marked:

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
- the supply rough-in (CW and HW mains/branches, optional floor drain CW trap primer stub) and the DWV network (section 5);
- lights, switch, sensors, exhaust fan, supply grille, strobe and emergency light, plus clash-checked HVAC branch ductwork, electrical power circuits, and EMT conduit stubs as chosen (section 8).

Everything carries `ODI Unit ID` and `ODI Unit`, so **Select Unit** finds the whole restroom.

## 2. The window

One window, two tabs, under `docs/UI_STANDARD.md`:

The **ADA Restroom** ribbon entry opens this unified window (with **Prepare Family** alongside it in the Restrooms pulldown). With nothing selected, the
window starts a new smallest-room search using the current fixture and accessory choices.

- **Create** lays out a new restroom or edits a placed one. The settings column is in the order you decide:
  Restroom, Fixture count, Size, Door and corridor, Fixtures, Accessories, Walls and finishes, Plumbing, Ventilation
  (HVAC), Electrical & lighting, Placement in the model, In the model. The **placement steps** row sets door, WC,
  lavatory and urinal one by one; **Arrange for me** sets them all back to Auto and finds the smallest room that
  passes. Click an item in the plan to move it or choose its family. When placing in an existing Room or editing a
  placed restroom, **Existing systems audit** displays the per-discipline scan (`DWV`, `Water`, `HVAC`, `Electrical`)
  and lets you keep the `Auto (Keep if sized)` recommendation or override to `Keep & Tie-In`, `Rebuild`, or `Skip`.
- **Check** reads a placed restroom (or any toilet room with fixtures in it) back from the model and checks it.
  A single-user room without a recognized water closet or lavatory fails the restroom fixture check; unrecognized
  families may need identification. Recognized fixtures are also checked for open or unclassified piping connectors
  and missing expected connector types. Connected connectors do not prove that the network, sizing or venting is
  correct. A line of the Checks list, or a marker on the plan, selects the item in Revit and zooms to it.
  **Connect matching ends** previews a limited repair for existing single-user rooms: it connects only unique,
  coincident, same-service, same-size, oppositely oriented fixture and pipe connectors whose assigned systems do not
  conflict. It does not move or route
  pipes or repair the remainder of the network. Apply refuses a changed preview and rolls back if a connection
  fails, geometry moves, or Revit creates a pipe or fitting. **Update systems…** runs the unified clash-checked
  MEP audit across DWV, domestic water, HVAC ductwork, and electrical circuits/conduit to reconnect, keep & tie in,
  or rebuild missing/deficient systems, and **Rebuild systems…** explicitly purges and rebuilds selected DWV, water, and HVAC networks.

Both tabs show one Checks list: what is to fix, then what to look at, then what is met.

## 3. Placing

- **In a Room**: select or pick the Room, then its corridor wall. The layout is made for the real size between the
  walls, around the door that stands there. No base walls or Room are made; a door only when there is none. The room
  must be a closed rectangle with its door, if any, in the corridor wall. After picking or changing a room, review the
  refreshed preview and **Existing systems audit** (`systemaudit.py`), then choose Place again; confirmation is
  required before placement. Existing items that the placement path cannot safely reuse block placement rather than
  being duplicated. For existing MEP systems within the expanded room bounding box, `systemaudit.py` defaults to
  keeping properly sized systems (`Keep & Tie-In`) or connecting unambiguous open ends (`Connect exact`), while
  proposing `Rebuild` with an explicit reason when pipes/ducts are undersized, circuits are overloaded or lack a panel,
  or a blocking clash exists. New or rebuilt routes run clash-checked `SubTransaction` elevation trials.
- **Along a line**: no Room (Esc), or a row of several: pick a reference plane, wall or line along the corridor
  wall and the side the restroom is on (Esc again: two points). **Reference plane** opens Revit's own tool first.
- **Against a wall, with offsets**: pick the wall and a point near the end to measure from.

Place shows the failing checks and asks "Place anyway?" before it builds a layout that fails.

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

- **Supply**: static pressure, rise and losses give the pressure at the fixtures (`plumbing.py`). The cold and hot
  water network is connected (`supplymath.py`, `supply.py`): mains 18" and 22 1/2" above the ceiling, 6" and 10" out
  from the wet wall's chase (hot passes 4 1/2" over cold), a branch from each down the wall to the fixture.
  When tees would be too close, their positions preserve flow order while giving shared risers and then lavatories,
  WCs and urinals priority. Each piece of
  main is sized for the WSFU it carries (IPC E103.3, Hunter's curve; flush-valve curve where a flush valve is
  downstream; 8 fps cold, 5 fps hot; 3/4" cold main at least); branches keep the fixture's own size (IPC 604.5).
  Back-to-back fixtures share a riser. The mains end open at the row's end for the building supply. The water
  planner uses the inside and outside diameters of the project's selected routing segments. These are preliminary
  velocity-based sizes, not a complete pressure-loss design. It refuses demand beyond the implemented WSFU table or
  the selected type's usable sizes. The general plumbing summary remains a preliminary copper reference.
  The supply transaction rolls back when planning, missing fixture connectors or connection errors are reported.
- **DWV network** (on by default): drain main under the row with wyes, risers, vents and cleanouts, connected
  (`dwvmath.py`, `dwv.py`):
  - a failed planning check, missing sanitary fixtures or reported connection failure rolls back the DWV build;
    an existing network is retained;
  - slope 1/4" per ft up to 2 1/2", 1/8" per ft from 3" (IPC 704.1);
  - a wye and a 1/8 bend where drains turn horizontal; a sanitary tee only drain to vent (IPC 706.3);
  - trap arm lengths and vent sizes (IPC 906, 909); cleanouts (IPC 708.1); vent run to the VTR as set;
  - vent junctions on the header and on each side-wall vent line at least a fitting apart (`vent_gap`): a vent
    that would land too close rises, jogs 45 deg along the header / line and rises into its tee, the jog above the
    flood rim (IPC 905.4).
- The **waste-water compass** says which way the waste leaves the row; past the end of the row the main bends toward
  it at 22.5°, 45° or 90°. The water mains use the same selected end of the row; their open feed ends do not yet
  turn to the compass direction.
- Before committing water pipes, the tool reserves 1 1/2" of insulation around each new water pipe; insulation
  surfaces may touch. For example, two 1/2" AquaPEX pipes require 3 5/8" center-to-center. This reserves clearance
  only: the tool does not place Revit insulation. It checks straight pipe centerlines against other new, existing and
  loaded linked pipes, including their outside diameters and actual existing insulation. On a detected conflict it tries lowering
  both mains by 3" and then 6", retaining their relative spacing and staying at least 12" above the specified ceiling.
  If all tested elevations still have conflicts or open connections (partial commit), the tool commits the best-scoring
  elevation and places 3D red sphere DirectShape issue markers (`ODI Item Key`: `mep_issue`, deduplicated within 3" via
  `odishared.mepbudget.dedupe_issues`) at the unresolved conflict/open points instead of discarding the entire build;
  fatal non-clash errors still roll back.
  `odishared/piperoute.py` provides a pure-Python double-45° dodge solver (`route_segment`, `plenum_zone`,
  `below_slab_zone`) for plenum water (`supplymath.apply_45_dodges`), tight wall-core water bounds (reporting
  unresolvable clashes when a dodge cannot stay inside the wall cavity), and below-slab gravity DWV
  (`dwvmath.dodge_below_slab`, horizontal-only detours with strictly falling slope and 6" min cover).
  Intended pipe connections are exempt
  only near their joint. A conservative bounding-box check also blocks possible conflicts involving new fittings,
  flex pipe, ductwork, conduit, cable trays, structural framing and structural columns. It can flag clear geometry
  as a conflict; directly connected elements are exempt from the bounding-box check, so their geometry still needs
  review. Walls, floors, ceilings, equipment and other obstacle categories are not checked, and DWV is not checked
  by it. Link traversal requires further validation with real linked models.
- **6-band 3D elevation budget & clash engine (`odishared.mepbudget`, `odishared.mepclash`, re-exported by `adarestroom`)**:
  above the specified ceiling height (`ceiling_h`), each MEP discipline occupies a dedicated vertical band with a
  `0.25"` minimum surface gap (`GAP_IN`) and `1.5"` CW/HW insulation clearance:
  1. **Band 1A (`0" to 6"` above ceiling)**: ceiling fixture housings (troffer lights, exhaust fan, supply air grille).
  2. **Band 1B (`6.5" to 9.5"` above ceiling, center `8.0"`, trials `±0.75"`)**: EMT electrical conduit stubs.
  3. **Band 2 (`10.0" to 17.5"` above ceiling, center `13.5"`, trials `±1.0"`)**: HVAC exhaust and supply ductwork.
  4. **Band 3A (`18.0" to 22.0"` above ceiling, center `20.0"`, `6"` out in chase, trials `0/-1.5/-2.5"`)**: Cold water (CW) main.
  5. **Band 3B (`22.5" to 26.5"` above ceiling, center `24.5"`, `10"` out in chase, trials `0/-1.5/-2.5"`)**: Hot water (HW) main.
  6. **Band 4 (`27.75" to 32.5"` above ceiling, header `29.5"`, trials `+2.0"/+4.0"`)**: Sch 40 vent header routed above water lines.
- **Rebuild / Update systems… workflow**: from the Check tab (**Update systems…**) or Create tab (**Existing systems audit**),
  the tool scans existing DWV, domestic water, HVAC, and electrical networks (`systemaudit.py`), keeps and ties into
  properly sized networks (`Keep & Tie-In`), connects exact matching open ends (`Connect matching ends`), or rebuilds
  missing/undersized/conflicting systems (`Rebuild`) inside a single grouped `TransactionGroup` with `odishared.mepclash`
  clearance verification and pipe-type selection prompts when plumbing rebuilds.
- These checks do not establish clash-free networks, code-compliant venting or a complete system. New-room
  automatic networks require independent review before use. The room layout transaction commits first, and selected
  DWV, domestic water, HVAC, and electrical networks then build independently so a single discipline failure does not
  roll back the placed room layout or other successful systems; unresolved clashes on partial commits are flagged with
  `mep_issue` 3D red sphere markers and reported in the summary. Families loaded before placement and direct
  reconnections made before an Update systems rebuild are not part of that layout group.
- **Floor drain trap protection (`cbTrapPrimer`)**: choose between a **Trap seal device** (no water line modeled;
  code-compliant mechanical trap seal) or a **1/2" CW trap primer stub** from the nearest fixture cold-water riser
  (provide a listed ASSE 1018/1044 trap primer device).
- **Pipe types**: use **Choose project pipe types** under Plumbing (or the Plumbing rows) to select the project's cold
  water, hot water, and DWV pipe types (`cbCwPipeType`, `cbHwPipeType`, `cbDwvPipeType`). Elbows, tees, transitions, and
  45-degree DWV wyes are resolved automatically from each selected pipe type's Routing Preferences (no separate wye
  prompt), falling back to loaded/resource 45-degree wye families when a DWV type lacks a single-wye junction rule.
  The choices are saved with the restroom. Update systems asks for the types
  again before rebuilding when plumbing needs rebuild; if a saved selection is no longer loaded, select a replacement. Water sizes and routing
  parts come from the selected type; the tool does not manufacture replacement fittings or change its routing rules.
  Confirm that the selected materials and fittings suit the service and the wye suits the DWV type; connector
  measurements do not certify material compatibility. Gate valves, separate hot and cold manifolds, an optional
  point-of-use heater and a listed trap primer valve are not automatically placed or connected. Verify the hydraulic
  design before use.

### Tie-ins and Update (`tiein.py`, `pipegraph.py`)

- A **tie-in** is where one of the row's networks leaves the room as a single line: the drain's outlet end (building
  sewer), the vent riser's top, each water main's feed end. After every build the four are stored on the row's first
  room (its U marker, carried over when the room is rebuilt). A room placed before they were stored gets them found
  from the pipes: from the fixtures out through the connectors to where the network leaves (a joint to a pipe that
  is not the room's before an open end; the drain's lowest end, the vent's highest, the water main's largest, the one
  farthest from the fixtures).
- **Update**, per system: the region is everything joined to the row's fixtures and the pieces tagged with the
  row's IDs, up to the tie-in and never past it, never into another room's pieces; an untagged pipe that leads
  elsewhere stays (it is listed in Check), and Revit's own reducers and couplings between the room's pieces go with
  them. A pipe you lengthened past the tie-in is cut there and the outer part becomes yours. The region and the row's
  loose pieces are deleted, the network is built anew and its end routed to the tie-in along the room's axes (the
  drain falling at its slope, its main set low enough to reach it) and joined to what goes on there. When a tie-in
  cannot be reached (higher than the drain can fall, behind the new end) it is left open and said.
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

`fixturecount.py`, IPC 2021 (**Code**; many states amend these ratios). The occupant load is split evenly between
men and women (2902.1.1); every count is rounded up, at least one of each where anyone is.

| Occupancy | WC men | WC women | Lavatory | Urinals for | One single-user room up to |
|---|---|---|---|---|---|
| B Business | 1 per 25 for the first 50, then 1 per 50 | same | 1 per 40 for the first 80, then 1 per 80 | 50 % | 25 |
| M Mercantile | 1 per 500 | 1 per 500 | 1 per 750 | 50 % | 100 |
| A-2 Restaurants | 1 per 75 | 1 per 75 | 1 per 200 | 67 % | 15 |
| A-2 Nightclubs, bars | 1 per 40 | 1 per 40 | 1 per 75 | 67 % | 15 |
| A-1 Theaters | 1 per 125 | 1 per 65 | 1 per 200 | 67 % | 15 |
| A-3 Galleries, gyms, libraries | 1 per 125 | 1 per 65 | 1 per 200 | 67 % | 15 |
| A-3 Worship | 1 per 150 | 1 per 75 | 1 per 200 | 67 % | 15 |
| A-3 Terminals | 1 per 500 | 1 per 500 | 1 per 750 | 67 % | 15 |
| E Educational | 1 per 50 | 1 per 50 | 1 per 50 | 67 % | 15 |
| F Factory, S Storage | 1 per 100 | 1 per 100 | 1 per 100 | 50 % | 15 |

Urinals stand for at most that part of the men's water closets (IPC 419.2), and one WC always stays. A room with 6 or
more WCs and urinals gets an ambulatory stall as well as the accessible one (ADA 213.3.1).

## 7. Multi-stall rooms

`multistall.py` lays out a men's or women's room from the fixture count (section 6). Along the back wall: the
accessible stall in the corner, an ambulatory stall where the room has 6 or more WCs and urinals, the other stalls,
then the urinals with screens between them. The lavatories stand on the front wall, the entry door at its right
end; they are set along the row at least 15" from any WC's or urinal's drain, so the wyes on the drain main fit. The size follows from what is in it, or a given size is checked.

| Part | Rule | Source |
|---|---|---|
| Accessible stall | 60" wide, 56" (wall-hung) / 59" (floor WC) deep; WC 16"-18" from the side wall | ADA 604.8.1.1, 604.2 |
| Its door | 32" clear, in the front, within 4" of the side away from the WC, swings out; 60" deep and 18" past the latch clear in front | ADA 604.8.1.2, 404.2.4 |
| Toe clearance | partitions 12" off the floor (9" needed) | ADA 604.8.1.4 |
| Ambulatory stall | 35"-37" wide, 60" deep, door out, grab bars both sides; WC 17"-19" from a side | ADA 604.8.2, 604.2 |
| Other stalls | 36" x 60", 24" door swinging in (30" x 60" minimum) | IPC 405.3.3 |
| Urinals | 15" to the partition or wall, 30" apart, screens 18" from the wall; one at 17" rim | IPC 405.3.1, 405.3.4; ADA 213.3.3 |
| Lavatories | one at 34" rim with knee clearance; clear of the entry door's latch side | ADA 213.3.4, 404.2.4 |
| Turning space | a 60" circle clear of everything (knee space under the lavatories counts) | ADA 304.3 |
| Clearances | nothing stands in a clear floor space, the entry door's maneuvering clearance or the accessible stall door's pull side; nothing overlaps | ADA 305, 404.2.4 |
| Fixture count | as many WCs, urinals and lavatories as the count asks | IPC 2902.1 |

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

- **HVAC ductwork (`hvacmath.py`, `hvac.py`)**: when enabled (`chkHvacDuct`), sizes round exhaust and supply branch
  ducts (`<= 700 FPM`), routes orthogonal risers and corridor/tie-in branches in **Band 2** using rollbackable
  `SubTransaction` elevation trials, checks 3D clearances via `mepclash.py`, connects `DomainHvac` terminal connectors,
  and names `MechanicalSystem`s cleanly (`EXH` / `SUP`). Select a preferred duct type via `cbDuctType` (round preferred).
- **Electrical circuits & EMT conduit (`elecmath.py`, `elec.py`)**: when enabled (`chkElecCircuits`, `chkConduit`),
  groups room devices into NEC-aligned 120V `PowerCircuit`s (Lighting & Exhaust Fan 20A, GFCI Receptacle 20A, Hand
  Dryer dedicated 20A; fire alarm visual strobes receive a low-voltage FACP/NAC note rather than 120V power), assigns
  circuits to the selected panelboard (`cbElecPanel`), and models physical EMT conduit stubs (`cbConduitType`) in
  **Band 1B** using rollbackable `SubTransaction` trials and `mepclash.py` clearance checks.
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
- Pipes: 45-degree wyes and other fittings are resolved automatically from the chosen pipe type's Routing Preferences
  (or matched project/resource 45-degree wye families). The tool does not generate a substitute and
  stops if its geometry cannot be measured at a required size. Its connectors determine laying lengths and placement
  axes. For back-to-back fixtures, the selected pipe type must already have an appropriate cross routing rule.
  Select a pipe fitting or fitting type and use **Prepare Family** to add the five ODI restroom and unit tracking
  parameters to the loaded family; this does not change its connectors or routing rules. Save the project to retain
  the prepared family. A water
  fixture added past the tie-in's place along the main leaves the main's end open at the tie-in (join it by hand).

## 10. Files and tests

- `lib/odishared`: `mepbudget.py` (pure Python 6-band elevation budget, 3D segment geometry, and `dedupe_issues`),
  `piperoute.py` (pure Python 3D double-45° dodge solver for plenum water, wall-core water, and below-slab DWV), and
  `mepclash.py` (Revit multi-discipline 3D clash engine, `run_elevation_trials`, and `mep_issue` 3D sphere markers).
- `lib/adarestroom`: `catalog.py` (values), `rules.py` / `layout.py` (checks and the layout search), `plumbing.py`,
  `dwvmath.py`, `supplymath.py`, `hvacmath.py`, `elecmath.py`, `mepbudget.py` (re-export facade), `pipegraph.py`,
  `systemaudit.py` (pure Python);
  `builder.py`, `dwv.py`, `supply.py`, `hvac.py`, `elec.py`, `mepclash.py` (re-export facade), `pipeclash.py`,
  `tiein.py`, `powercheck.py`, `pipetypes.py`, `roomscene.py`, `edit.py` (Revit); `app.py`, `createtab.py`, `multitab.py`,
  `settings.py`, `planview.py` (window); `prepare.py` (Prepare Family).
- Tests: `python dev_tools/verify_adarestroom.py`, `verify_clearance.py`, `verify_flow.py`.
