# Coffee Station: design basis

What the Coffee Station tool (Kitchens > Coffee Station) builds, and why. Each rule is marked:

- **Code**: a section of a model code. Check the edition and amendments your jurisdiction adopted.
- **Mfr**: from a manufacturer's published sheet for a typical machine. Replace with the owner's equipment schedule.
- **Practice**: what convenience stores commonly do. Not verified against a QuikTrip or 7-Eleven prototype
  drawing; those are not public. Treat as a starting point.

## 1. What a station is

A self-service counter against a wall or a 5 ft half wall: machines on top, storage below, one floor sink
taking every drain, filtered water and power coming up behind. A typical store's hot and cold beverage run
is about 13 ft; the tool's default (2 bean-to-cup, 1 cappuccino, 1 iced, creamer, microwave) comes to 18 ft.

Order along the counter, in the direction customers walk (Practice):

    cups -> hot coffee -> cappuccino / hot water -> cold beverage -> creamer, condiments -> lids -> trash -> microwave

Cups first and lids last keep people moving one way and keep a full open cup off the floor route. The
microwave sits at the far end, by the food, so someone heating a sandwich does not block the brewers.
QuikTrip and 7-Eleven both moved to bean-to-cup machines (ground and brewed per cup), which is the tool's
default; thermal-server brewers and airpots are the other option.

## 2. Counter and cabinets

| Item | Value | Basis |
|---|---|---|
| Top height | 34 in max | Code: ADA 904.5.1 sends self-service shelves and dispensers to 308; 308.3.2 allows a side reach over an obstruction only if it is 34 in high or less |
| Reach depth | 24 in max to anything a customer uses | Code: ADA 308.3.2 |
| Reach height | 48 in max (obstruction 10 in deep or less), 46 in (10 to 24 in) | Code: ADA 308.3.2 |
| Clear floor space | 30 x 48 in, parallel to the counter, at each group of machines | Code: ADA 305.3 |
| Aisle in front | 36 in min; 48 in lets two pass; 60 in lets a queue form | Code: ADA 403.5.1 (36 in); the rest Practice |
| Top depth | 30 in; 36 in under a fountain or frozen dispenser | Practice, from machine depths of 22 to 32 in (Mfr) |
| Clear counter | 24 in or more to set a cup down and lid it | Practice |

A 30 in top with the machine pushed back leaves its controls more than 24 in from the edge, so the tool
measures reach to each machine's dispensing point, not to its back, and fails the ones out of reach.

Cabinets: drawers under the cup, lid and condiment zones (supplies where they are used), doors elsewhere,
a trash cabinet under the chute, and one **open utility bay** per floor sink. Tops: solid surface, quartz or
stainless; plastic laminate tops fail at the seams around wet machines (Practice). Surfaces must be smooth,
durable, nonabsorbent and easily cleanable (Code: FDA Food Code 6-101.11, 6-201.11).

## 3. Wall behind

- **Full wall**: FRP panel or glazed ceramic tile from the floor to the ceiling or at least above the
  machines. FDA 6-101.11 asks for a smooth, nonabsorbent, cleanable surface; FRP and tile are the two
  ordinary ways to meet it. Only carpet is restricted by name (6-201.14).
- **Free on both ends**: a 5 ft (60 in) half wall, finished both sides (Practice). It holds the receptacles
  and hides the pipes, and staff can see over it. The tool picks this when the line you draw is not on a wall.
- Coved base at the floor (Code: FDA 6-201.13).

## 4. Plumbing

**Drains.** Drip trays, brewers, ice bins and the creamer drain *indirectly*: each line ends above the
floor sink with an air gap, not a connection.

| Rule | Value | Basis |
|---|---|---|
| Air gap | twice the pipe's diameter, 1 in min, above the sink's flood rim | Code: IPC 802.3.1 |
| Slope | 1/4 in per ft | Code: IPC 704.1 |
| Trap on the indirect pipe | when over 30 in horizontal or 54 in developed length | Code: IPC 802.3 (2021 numbering: 802.2) |
| Receptor access | readily accessible, not in a closed cabinet | Code: IPC 802.4 |
| Lines per 12 x 12 sink | 6 | Practice (what fits over the open half-grate) |

**Where the floor sink goes.** Best: under the counter in an open bay, between the hot and cold groups so
the runs are short. It is reachable from the front, out of the aisle, and nobody steps on it. Left or right
end works when a cabinet end is open. In front, in the aisle, is the last choice: a trip and wet-floor
point in the accessible route. The tool's "auto" picks the open bay; "front" is there for retrofits.

**Water.** One filtered cold-water header under the top, a shutoff and filter in the utility bay, a
shutoff at each machine. Backflow protection at each connection (Code: IPC 608.17.1.2 for coffee machines,
ASSE 1022 or 1024; 608.17.1.1 for carbonated dispensers, ASSE 1022, and no copper downstream of the
carbonator). Hot water is not piped: the machines heat their own.

## 5. Electrical

- A dedicated circuit per machine (Mfr installation sheets; Practice). Typical loads the tool starts with:
  twin thermal brewer 6 kW at 208 V, hard-wired; bean-to-cup about 3.5 kW; cappuccino 1.8 kW at 120 V;
  frozen dispenser 30 A; microwave 1 kW class at 120 V, 20 A.
- GFCI protection for receptacles in serving areas (Code: NEC 210.8(B)).
- Receptacles on the wall behind each machine, above the top and out of the splash, about 42 in (Practice).
- On a half wall, power and water come up from below the slab into the wall.

The Circuits tab totals connected kVA and panel spaces. The default station is the size of load that
needs its own space on the panel schedule early, not at punch list.

## 6. Lighting

20 fc minimum at self-service areas, 50 fc where staff work with food (Code: FDA 6-303.11); shielded or
shatter-resistant lamps over exposed food (6-202.11). The tool hangs linear pendants at 7 ft over the
counter's front edge, or recessed downlights, and estimates footcandles by the lumen method. Stores light
this area well above the minimum to draw people to it (Practice).

## 7. What the tool does not decide

- Equipment sizes and loads are typical. Edit `lib/coffeestation/catalog.py` to match the schedule.
- Grease, hood and fire suppression: none needed for these machines; a roller grill or fryer is another matter.
- Health department plan review often adds a hand sink nearby and may set its own finish list.
- Slab coring, the floor sink's trap and vent, and the panel connection are for the engineers of record.

## 8. Arranging by hand

The counter is one row of items in the order a customer walks it. The left panel lists everything that can
stand on it (coffee and hot drinks, cold and frozen drinks, food, cups and condiments) with - and + for how
many. Click an item in the elevation or the plan, then:

- the arrows (or the Left / Right keys) change places with its neighbour;
- the list beside them puts another kind in the same place;
- Take out (or Delete) removes it; "Clear counter, 12 in" adds space between two items;
- Arrange for me restores the usual order; Undo steps back.

Cabinets, the floor sink, pipes, outlets, circuits and checks follow every move.

**By the inch.** Shift with an arrow (key or button) moves the item 1 in instead of changing places. It moves into
counter nothing needs: the clear stretch by the condiments, or a gap an earlier move opened. What stands between
the item and that space moves with it; nothing else does. With no room on that side (2 in between two items is the
least, 3 in at an end) the move is refused and the status bar says what is in the way. Arrange for me puts
everything back (`Config.gaps`, `Config.ret_gaps`, `layout.spare`, `arrange.nudge`).

**Refused moves.** A move is not made when it would leave the return or the wall too short for what stands on it,
or make a check fail that was met (`arrange.broken`). The status bar says why, and where one setting would let the
move through a button offers it ("Make the return 2'-0\" longer"): it changes the setting and makes the move.

## 9. Manufacturer families (KCL and others)

The generated families are the default. Any machine on the counter can be replaced by a family you downloaded:

1. Click the item, then **Find on KCL**. KCL opens in your browser and the search words for that item are on
   the clipboard. Pick the model there and download its Revit family (your KCL subscription; the tool downloads
   nothing itself, and no family is shipped with the extension).
2. **Your family...** and pick the .rfa. The tool opens it, measures the box of its solids, counts its
   connectors and closes it unchanged. Every item of that kind is then laid out to that size.
3. **Turn** if its front does not face the customer: downloaded families have their origin and front anywhere.
4. On Place the family is loaded, gets the ODI parameters of the item it stands for (code reference, kW, water
   and drain sizes, its own where it says them; in the project, not in your file), and stands with its box where the generated
   one would. "Use the generated one" goes back.

**Its own power, water and drain.** When the family is measured its connectors are read too (`ownrvt.utilities`):
the load and voltage of its electrical connectors (its voltage stands even when it gives no load), and the diameter of its domestic cold water and sanitary
connectors. What the family says replaces the catalog's value for that kind (`own.equip`): the circuit, the water
riser, the drain line and its checks, the schedule and the ODI parameters follow. What it does not say (a connector
with no load set, no drain connector) stays the catalog's, and the status bar and the Numbers tab say which values
came from the family. A family mapped before this was added is read when it is picked again.

**Its power connector on the circuit.** A downloaded family with an electrical connector goes on its machine's
circuit with the receptacle (`builder.build_circuits`). When the family states its own load, the receptacle carries
none, so the load is counted once; when it does not, the receptacle carries the catalog's. If Revit refuses the two
on one circuit (the family's voltage or poles do not match), the receptacle is circuited alone and a note says why.

**Pipes joined to its connectors.** The planned pipes end where a generated family has its connections. Behind a
downloaded family each open end is joined to the family's own connector by a flexible pipe, as a machine is hooked
up with a hose (`builder.hose`): cold water to its domestic cold water connector, indirect waste to its sanitary
one, or to a piping connector that says neither; the nearest free one within 5 ft. Numbers > Placed last counts the
hoses. A pipe stays loose, and is counted, when the family has no free connector for it; a note says so when the
project has no flexible pipe type to draw hoses with.

Limits: only free-standing families placed on a level (not wall- or face-hosted). Coverage on KCL (December 2026): BUNN, Franke, Taylor,
Merrychef and Nemco are indicated; Cornelius, Lancer and FBD could not be confirmed, nor Revit 2027 support of the
KCL plugin. A family saved in an older Revit upgrades when loaded.

## 10. Prepare Family (shared with the kitchen)

Kitchens > Prepare Family also lists the coffee station's items: every counter machine, and the base cabinets
(doors, drawers, trash). Select a vendor family placed in the model, say which item it is and which way its
front faces; it gets ODI Family Item and, where a parameter drives its size, ODI Width / Depth / Height, and is
saved to `_Resources/Standards`. From then on the Coffee Station uses it for that item without asking:

- a machine is laid out to the family's size and placed by its real box, front to the customer, with the power,
  water and drain its own connectors state (as in section 9). The tool reads them from the family file when the
  window opens and keeps them in `%APPDATA%/pyRevit/ODI_coffee_station_families.json` until the file changes
  (`own.with_util`, `ownrvt.read_utilities`);
- a cabinet is placed in every bay of its kind, sized to the bay through ODI Width / Depth / Height when the
  family has them (a type per size is made when they are type parameters); when it has none, it is centred in
  the bay and a note says so.

The Numbers tab lists the families standing in for generated ones. "Your family..." in the window (section 9)
is the quick way for one file; Prepare Family is the lasting standard. To go back, take the entry (its key
starts with `cs.`) out of `_Resources/Standards/standards.json`.

## 11. L-shaped stations

An L is two straight runs: the **main run** on the line you draw, and the **return** on the wall that meets it at
one end. Three settings (the words of `docs/UI_STANDARD.md` section 3):

- **Turn**: *Inside*, the return comes out toward the customer along the wall that meets this one in an inside
  corner; or *Outside*, it goes round the end of the wall, away from the customer.
- **At**: the *start* (the customer's left as they face the counter) or the *end* (their right).
- **Return length**: from the corner of the walls along the return's own wall. Cabinets go by 6 in, and the least
  is 24 in of counter, so the built length can differ; a check says so.

How it is laid out (`layout.py`: the main `Station` holds the return as `.ret`, and `.ret.leg` turns the return's
frame into the main run's):

| | Inside corner | Outside corner |
|---|---|---|
| Who owns the corner square | the main run | the return |
| Under it | a closed blind corner cabinet, cabinet depth | a closed corner cabinet, full depth (no wall behind) |
| On it | nothing; machines start 12 in away on both runs | nothing: open on two sides, a place to set a cup down |
| Beside it | a door cabinet (never drawers), the way into the blind corner | - |
| Wall finish and backsplash | go on along the return's wall to the corner | end at the corner of the wall |
| A new wall behind | the return's meets the main run's | the return's stops at the main run's |
| Clear floor | the main run's aisle stops at the return | each run has its own, round the corner |

- **Order.** Until it is arranged by hand, the usual order goes on round the corner: as much of it as the return
  holds, and machines of a kind stay on one run. Click an item and use the arrows: at the corner it goes round to
  the other run. Arrange for me shares everything out again. Turning the L off brings it all back to one run.
- **Each run is piped on its own**: its own floor sink, filter and lines, so nothing crosses the corner. Circuits
  and machine numbers run across both.
- **Checks** (group Corner): the return holds what is on it; nothing stands in the corner; 12 in from an inside
  corner; the way into the blind corner, or that it is a dead corner; a 60 in turning space inside the L (ADA
  304.3.1) or a 36 in route round an outside corner; one sealed seam in the top. The reach, water and drainage
  rules run on the return too, their lines starting "Return:".
- **The return's wall** is looked for in the model when the line is picked, and again at Place and Update
  (`app.return_wall`): a straight wall on the return's line, at the middle of the return. If one is there, the
  finish goes on its face, to its own height. If none is, a new wall is built behind the return (a half wall when
  the main run has one). A check in the Corner group says which; when a wall runs along the return within 2 ft but
  not on its line, the check says how far off it is, so the line's end can be put at the corner of the walls.
  Two new walls meet at the corner; a new wall is never built into one that is there.
- **Preview**: the elevation shows the two runs side by side, left to right; the plan shows the true L.

## 12. The floor sink where you want it

Plumbing > Floor sink place (`odishared.ui.form.anchor`): *Where the tool puts it* (the default), or *From the
start* / *From the end* with two offsets to the floor sink's centre: along the counter from that end, and out from
the face of the wall behind.

- Behind the cabinet face it is **under the counter**: an open utility bay is made over it. Clear of the top's
  edge it is **in the floor in front**, and the lines run low under the cabinets to it.
- The indirect waste lines are routed to it and still checked: air gap, fall of 1/4 in per ft all the way, traps
  on long lines. A floor sink across the cabinet face (half under the toe kick) fails, with the two offsets that
  fix it.
- One put off the station, or in the corner of an L, is moved onto it, and the Numbers tab says so.
- With more than six draining machines there are two floor sinks: the one you placed takes the nearer machines.
- On an L the placed floor sink is the main run's.

## 13. The window and the shared UI kit

The window follows `docs/UI_STANDARD.md` and is built on `lib/odishared/ui`:

- **Look**: `ui.theme.apply`; `app.xaml` has no style block and no colours, only DynamicResource names, so it
  follows Revit's light or dark theme. The drawing keeps its material colours; what is drawn on the canvas itself
  (captions, dimensions, the floor line) follows the theme.
- **Settings**: `ui.form`, with the L rows (Turn, At, Return length) and the floor sink anchor.
- **Checks**: `ui.severity` words and colours and the `ui.checks` list. A click on a line that names items selects
  the first in the drawing, on the run the check is about, and selects and zooms to them in Revit when the station
  is a placed one (`rules.items_of`, `rules.tag`).
- **Markers**: `ui.review` markers at the items of every check to fix or to look at; a click selects the item.
  View bar layers: Pipes, Clearances, Check markers.
- **Revit**: `ui.window` launch and Bridge (one job at a time, busy buttons, results in the status bar). Placing
  shows no dialog: the status bar says it, and Numbers > Placed last has what was made and what was not. The one
  dialog left asks "Place it anyway?" when something is to fix.
- **Reference plane** opens Revit's Reference Plane tool; **Pick line...** then takes that plane, a wall or a line.
- **Where the station sits on the line.** A straight run starts at the line's first end. An L has its corner at the
  end of the line on the corner's side (`app.line_ends`, `record.corner_origin`), and keeps it there whatever the
  design's length is by the time of Place: the line's far end (`placing.Base.end`: of the reference plane, wall or
  model or detail line picked, or the second point, at the face of a wall that crosses there). When the
  line is shorter than the station, the corner is where the station ended when the line was picked.

No Fit button: the drawing always fits. No room to pick: a coffee station stands on a line, so the button says
Pick line....

## 14. Placed stations: Update and Check

**The record.** Place keeps a record of the station in the model (`record.py`; a DataStorage element, schema
`builder.RECORD`): the design (the whole `Config`), what was drawn, the wall line and level, and where each item
was put.

**Stations placed before the record.** Check lists them too ("placed before records: pick it to read it in").
Picking one reads its design back from what it placed and keeps it as its record, in one undo step; nothing it
placed changes (`builder.unrecorded`, `builder.parts_of`, `builder.adopt`, `record.adopt`, `record.pair`):

- the line from the countertop (it stands at the middle of its run, front to the customer), the run's length and
  the counter's depth, height and thickness from its parameters, the splash from the backsplash's;
- the top's and the cabinets' material from their family names, the finish and a wall built behind from the walls'
  comments, the lights from what is there;
- the machines in the order they stand, from the customer's left, with the spacing moved by the inch fitted to where
  they are; a family that is not the generated one is kept as your own family, turned as it stands;
- an L: the corner (inside or outside, at the start or the end) and the return's length are the ones whose design
  puts the return's countertop where it is;
- what was changed by hand is read as it stands: a machine taken out leaves clear counter, so the run keeps the
  countertop's length.

The walk order is taken from left to right, and the floor sink and the filter where the design puts them: Check shows
what stands elsewhere as moved, and Update puts it there. A station with no countertop, or with more than two, is not
read; the status bar says why.

Limits: reading in is done once per station. A straight run takes well under a second; an L takes about 15 s
(13 to 18 s measured in Revit, December 2026), because each corner and return length is tried in turn. The status
bar says it is reading meanwhile.

**Update.** After Place the station stays open in the window, and the Primary button reads **Update**. A placed
station is also opened by starting the tool with any part of it selected, or with **Edit** on the Check tab. Update
takes the station's elements out and builds it again as it is in the window: on the same line and level, with the
same unit ID and name, as one undo step (`builder.update`). When the length changes, the corner of an L stays where
it is; a straight run keeps the customer's left end. What was changed by hand on the station's parts in Revit (a
machine moved, a type swapped, a tag, a circuit put on another panel) is not kept: before anything changes, Update lists what was moved or taken out by hand and asks; Numbers >
Placed last keeps the list. **New station** leaves the placed one alone and keeps the design for another line.

**Check.** The Check tab lists the coffee stations placed in the model. The one picked is shown as it was placed,
with every rule run on it, and two checks more (group Model): everything placed is still there, and everything
stands where it was placed (more than 1/2 in off counts as moved). Markers, and a click on a check, go to the items
in the drawing and in Revit. The model is read when the tab opens, on **Read again**, and whenever the window comes
forward again. Check only reads; Edit opens the station in Create.

**Check measures the room** (`builder.around`, `record.room_checks`; group Room). For each run it reads what stands
in the model within 8 ft in front of the counter, between 2 in and 80 in above the floor, leaving out the station's
own parts, floors, ceilings, lights and clearance zones:

- walls by their true footprint (also at an angle), doors by the space their leaf sweeps on the side it opens to
  (read from the door's own lines in a floor plan of that level, `record.swing_side`; both sides for a
  double-acting door, or when the family draws no swing), everything else by its box;
- the same in every loaded linked model, placed where the link is (`builder._in_box`); what is in a link is named
  with the link, and a click selects the link;
- **the clear width**: from the counter's front edge to the nearest of them, judged by the design's rule (36 in an
  accessible route, 48 in two pass, 60 in a queue forms), and compared with the width the design was given;
- **the clear floor spaces**: each 30 x 48 in space in front of a group of machines must have nothing standing in it.

Each check has a marker at the item nearest to what is in the way, and a click selects that item and the thing in
the way in Revit. What touches the ends of a run or stands behind its front edge is not counted. Not read: a link
that is not loaded.
