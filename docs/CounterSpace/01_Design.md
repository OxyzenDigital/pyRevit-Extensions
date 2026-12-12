# Counter Space: design basis

What the Counter Space tool (Kitchens > Counter Space) builds, and why. Each rule is marked:

- **Code**: a section of a model code or federal rule. Check the edition and amendments your jurisdiction adopted.
- **Mfr**: from manufacturers' published sizes for a typical fixture. Replace with the owner's fixture schedule.
- **Practice**: what convenience stores commonly do. Not verified against a chain's prototype drawings; those
  are not public. Treat as a starting point.

## 1. What a counter space is

The sales counter of a convenience store and everything the cashier needs within a step of it. One straight run,
in four bands from the wall behind to the sales floor:

    wall behind
    back bar            base cabinets and a top, tobacco and novelty shelving above, a drop safe below
    cashiers' aisle     where the staff stand, turn and pass
    front counter       registers, lottery, impulse displays, hot food; a glass showcase below the top
    customers' floor    the queue, and the way past it

The store's sales area sets how much of each there is (section 2). The length is not chosen: it is what the pieces
on the counter take (section 3), or what the back bar takes if that is more.

## 2. Sizing by store size

The area ranges are the NACS store formats (kiosk, mini, limited selection, traditional, expanded, hyper), joined
so that no area falls between two of them, with a travel center format above 5,000 sq ft. The counts are
**Practice**: a starting point the tool suggests, which you can untick and set yourself.

| Format | Sales area (sq ft) | Registers | Scratch ticket dispensers | Tobacco sections (4 ft) | Cashiers' aisle | Clear in front |
|---|---|---|---|---|---|---|
| Kiosk | under 800 | 1 | 8 | 1 | 3'-0" | 5'-0" |
| Mini | 800 to 1,500 | 1 | 12 | 2 | 3'-6" | 5'-0" |
| Limited selection | 1,500 to 2,400 | 2 | 16 | 2 | 4'-0" | 5'-0" |
| Traditional | 2,400 to 2,800 | 2 | 24 | 3 | 4'-0" | 6'-0" |
| Expanded | 2,800 to 4,000 | 3 | 32 | 4 | 4'-0" | 6'-0" |
| Hyper | 4,000 to 5,000 | 3 | 40 | 4 | 4'-0" | 7'-0" |
| Travel center | over 5,000 | 4 | 48 | 5 | 4'-0" | 8'-0" |

What that comes to, with no food and no drive-through (`python dev_tools/verify_counterspace.py` prints this table):

| Format | Run (with the gate) | Counter | Depth, wall to customers' edge | With the customers' floor |
|---|---|---|---|---|
| Kiosk | 11'-0" | 8'-0" | 7'-6" | 12'-6" |
| Mini | 11'-0" | 8'-0" | 8'-0" | 13'-0" |
| Limited selection | 18'-0" | 15'-0" | 8'-6" | 13'-6" |
| Traditional | 18'-0" | 15'-0" | 8'-6" | 14'-6" |
| Expanded | 25'-0" | 22'-0" | 8'-6" | 14'-6" |
| Hyper | 26'-0" | 23'-0" | 8'-6" | 15'-6" |
| Travel center | 33'-0" | 30'-0" | 8'-6" | 16'-6" |

A heated food case adds 3'-6"; food service (case and pickup counter) adds 6'-6". A drive-through window in the
wall behind takes 5 ft of back bar and adds no counter; one at the closed end adds nothing to the length.

The Checks tab warns when the counter, the staff area and the customers' floor together pass about 15 % of the
sales area (25 % under 1,500 sq ft, where the store is mostly counter).

## 3. The front counter

From the closed end to the staff gate (**Practice** unless marked):

    hot food case -> food pickup -> register 1 -> accessible set-down -> lottery -> register 2 -> set-down -> displays -> ... -> gate

| Piece | Length | Why |
|---|---|---|
| Register | 24 in | Screen, scanner, the cash drawer below; the card reader on the customers' side |
| Set-down counter, first register | 36 in | **Code**: the accessible portion (below) |
| Set-down counter, other registers | 24 in | A basket's width |
| Lottery | 18 in for the terminal, then 4-1/2 in for each column of 4 dispensers | The terminal by the first register, the tickets facing the customers |
| Impulse displays | 24 in between registers | Everything left over in the run goes here |
| Hot food case | 42 in | A 36 in case and air at its sides (Mfr) |
| Food pickup | 36 in | **Code**: a second type of counter needs its own accessible portion (ADA 227.3) |
| Staff gate | 36 in | **Code**: 32 in clear at least (ADA 404.2.3) |

**Accessible portion** (Code: ADA 227.3, 904.4.1). At least one of each type of sales or service counter has a
portion 36 in long at least and 36 in high at most, the full depth of the top, with a 30 x 48 in clear floor space
alongside it (ADA 305.3). The tool makes the set-down counter of the first register that portion, and the pickup
counter when there is food service. Set the top higher than 36 in and those two pieces are lowered to 36 in, on
their own tops and bases.

**Top height** 36 in; **depth** 30 in, which passes goods and change across without a stretch. The card reader
sits about 8 in above the top, within the 48 in reach of ADA 308.

**Below the top**: a glass showcase to the customers (tempered glass front, two shelves, sliding doors and a lock
on the cashiers' side), in 72, 60, 48, 36, 30, 24, 18 and 12 in pieces. Under each register and under the food
case there is a closed cabinet instead: the cash drawer, bags, supplies.

### Depth, the ledge, and what is below the top

**Depth** is one of five (Practice): 24, 27, 30, 33 or 36 in. 24 in is the smallest a register and the goods fit
on; 30 in is the usual, and the most that goods and change pass across without a stretch; 36 in is the deepest.

**The 42 in ledge** stands on the customers' side at each register, 6 in deep: it screens the cash drawer and the
screen and carries the card reader (about 46 in above the floor, within ADA 308). It stops at the accessible
portions, which stay clear at 36 in or less (ADA 904.4.1). It can be unticked; a top already at 42 in gets none.

**Below the top** is chosen for each kind of bay. A register and the food case always stand on a closed cabinet.

| Bay | Choices | Proposed |
|---|---|---|
| Set-down counters (and the food pickup) | protected display, open shelves, closed cabinet | open shelves: grab-and-go goods (chips, candy) where the customer waits |
| Lottery | the same | protected display: goods on show, taken out by the cashier |
| Display spaces | the same | protected display |

- *Protected display*: a glass front to the customers, sliding doors and a lock on the staff side.
- *Open shelves*: three shelves open to the customers, a closed back to the staff.

### Merchandisers (Mfr, typical)

Counter displays and ticket cabinets are modeled as acrylic (plexiglass) units of the widths they are commonly
sold in: **12, 14 and 24 in**, with shelves or tiers in them. They stand in for the owner's fixtures: near enough in
size to lay the counter out, not a maker's model.

- **Scratch tickets**: cabinets 4 tiers high. A 12 in cabinet holds 8 dispensers, a 14 in one 12, a 24 in one 20.
  The tool takes 24 in cabinets until 20 or fewer dispensers are left, then the smallest cabinet that holds the
  rest: 8 dispensers is one 12 in cabinet, 16 is one 24 in, 24 is a 24 and a 12, 48 is two 24s and a 12.
- **Counter merchandisers**: every display space is filled with units, the widest first (24, then 14, then 12),
  with 1 in between them and 2 in clear at each end. A 24 in space takes one 14 in unit; a 4 ft space a 24 and a 14.
  A longer run than the counter needs goes to display space, so it gets more units.
- By store size the counts follow from the format table: one display space for each register after the first, and
  the dispensers the format lists. The Numbers tab gives the lengths behind glass, on open shelves and on the top.

## 4. The back bar

Against the wall behind, from the closed end: the drive-through bay, the hand sink, the tobacco sections, then
novelty shelving in what is left.

| Item | Value | Basis |
|---|---|---|
| Tobacco section | 48 in wide | Mfr: back bar fixtures come 2, 3 and 4 ft wide, 14 to 18 in deep, to about 80 in high |
| Shelving depth | 16 in | Mfr |
| Base cabinet | 24 in deep, top at 36 in | Practice: carton stock below, a work top for the cashier |
| Shelving height | from 40 in to 84 in | Practice: 72 in is the highest shelf most staff reach without a step |
| Pack facings | 20 wide x 6 shelves per section | From a 2-1/4 in facing and 6 in shelf pitch, a 6 in header at the top |
| Drop safe | in the base nearest the first register | Practice |

Cigarettes and smokeless tobacco are behind the counter because they are sold face to face: a customer may not
serve himself (Code: 21 CFR 1140.16(c)).

### The wall above the cabinets

Against a wall the back bar is a row of base cabinets with a countertop, and shelving on the wall above it:

- **Tobacco sections** are 4 ft fixtures with pusher shelves and a header.
- **The rest of the wall** is, by choice: **12 in open shelves on slatwall** (proposed: the shelves lift out and move
  in 3 in steps, so the wall is re-merchandised without tools), or shelving units with closed sides.
- **Shelf lights**: an LED valance over each section, about 4 W a foot, hard-wired, all on one lighting circuit.
  Unticked, a check says the back bar has no light of its own.

## 5. Room to move

**Cashiers' aisle** (Practice; ADA 403.5.1 is the 36 in):

| Width | What it allows |
|---|---|
| under 36 in | Fails: a cashier cannot turn with a carton |
| 36 in | One cashier works; nobody passes |
| 42 in | A second person edges past |
| 48 in | Two work back to back, one passes behind another |
| over 60 in | Warned: every sale from the back bar is two steps each way |

An employee work area needs only to be approached, entered and left (Code: ADA 203.9), which is the gate. Under
1,000 sq ft it needs no accessible common-use route inside it (ADA 206.2.8 exception 1); the Checks tab says which
side of that the space is on.

**Customers' floor**:

| Clear in front | What it allows |
|---|---|
| under 36 in | Fails: no accessible route (Code: ADA 403.5.1) |
| 36 to 60 in | Warned: a customer at the counter closes the way past |
| 60 in | A wheelchair turns (Code: ADA 304.3.1); one waits with the route behind open |
| each 24 in more | One more in line at each register (Practice) |

The tool counts the line as one customer at the counter plus one for each 24 in beyond a 36 in way past.

**Sight lines** (Practice, CPTED; some cities require it of stores open at night): the cashier sees the door and
the pumps. Nothing on the counter stands higher than the ticket dispensers, 56 in above the floor.

## 6. Food

- **A heated case**: wrapped food held at 135 F or above (Code: FDA 3-501.16), served by the staff from behind. No
  hand sink is placed; the Checks tab says that a health department asks for one where food is unwrapped or
  portioned.
- **Food service**: the case, a 36 in pickup counter, and a hand sink in the back bar (Code: FDA 5-203.11,
  5-204.11). The sink is modeled; its water, waste and vent are not.

Self-service food and drinks (roller grill, coffee, fountain) belong to the Coffee Station tool.

## 7. Drive-through

- **In the wall behind**: 5 ft of back bar becomes a counter under the window, with its own register. The cashier
  turns around to serve it.
- **In the wall at the closed end**: a pass shelf across the end of the aisle, a register on it. The aisle should
  be 48 in for the cashier to turn with a bag.

The sill is set above the store's floor (default 36 in, the counter's height). **Practice**: 36 to 42 in above the
drive lane suits a car; pass-through units are 36 to 54 in wide (Mfr). Where food is served the window closes
itself or has an air curtain (Code: FDA 6-202.15).

The tool places a **marker** for the window, 48 x 42 in. It does not cut the wall or place a window: do that with
the maker's family.

## 8. Power

A dedicated 120 V 20 A circuit for each register, the lottery terminal, the food case and the drive-through
register (Code: NEC 210.23; Practice for the registers, isolated ground where the POS maker asks). The receptacle
is in the counter's back, 18 in above the floor. Two data drops at each register, one at the lottery terminal:
conduit in the slab before the floor is poured.

Receptacles are placed with their volts and load set. With "Make the circuits" ticked, Place makes one power
circuit from each receptacle, named after what it feeds, and puts it on the panel picked under "In the model".
With no panel picked the circuits are made and left for you to assign in Revit. The Circuits tab lists them as
they would fill a panel.

### Overhead and security

All of these are proposals; each is a choice in the window.

| Piece | Proposed | Basis |
|---|---|---|
| Ceiling | over the counter space and the customers' floor, 9 ft, drawn as a Revit ceiling | IBC 1208.2: 7 ft 6 in at least |
| Lights over the counter | LED pendants, about one every 4 ft of counter, hung to 7 ft (or flat panels 2 x 4 ft in the ceiling, or none) | Practice: about 50 fc on the counter; 7 ft keeps them over people |
| Lights over the customers' floor | a row of 2 x 4 ft flat panels about 8 ft apart | Practice |
| Lighting circuits | the counter's and the customers' lights on one 20 A circuit, the back bar's shelf lights on another | NEC 210.23 |
| Switches | a marker inside the gate on the cashiers' side, 28 to 32 in up | ADA 308: 15 to 48 in |
| Cameras | a dome on the ceiling over each register (the cash drawer and the customer) and one on the back bar and the safe; a data drop each (Power over Ethernet) | Practice |
| Security glazing | off; when chosen, along the front from the top to the ceiling, with a 12 in opening above the ledge at each register and above the accessible portion | ADA 904.6: a speak-through or intercom with assistive listening |
| Height strips | a check only: they go on the frame of the store's entrance door, which the tool does not know | Practice |

Checks: the ceiling under 7 ft 6 in fails; less than 6 in between the top of the back bar's shelving and the ceiling,
no lights over the counter, or no cameras each raise a warning.

### Shapes

| Shape | What it is |
|---|---|
| Straight | The run along one wall, as above. |
| L | The main run along the picked line, and a second wing turning at the line's **left** end (as the customers see it) along the other wall. |
| Inverted L | The same, the second wing at the **right** end. |
| Island | The run stands free: the back bar's back is finished, and 44 in is kept clear behind it for the customers (IBC 1018.3 / ADA 403.5.1). No drive-through and no new wall; the end away from the gate is closed with a panel. |

**How an L is laid out (Practice, proposed):**

- The registers, the lottery, the tobacco and the gate stay on the main run; the gate is at the end away from the
  corner. The food counter and its hand sink go to the second wing, with display counter after them. A store
  without food gets a display wing.
- At the corner the main run leaves the aisle open (back bar depth plus aisle) so the staff walk from one aisle into
  the other; then a **corner top**, one counter deep, closes the outer corner.
- **Each wing's length is measured along its wall from the inside corner.** The second wing is "as long as it needs"
  (0) or the length given.
- **The opening between the wings** is the gap between the corner top and the second wing's counter. 0 joins them.
  36 in or more is a second way in for the staff (a gate in it keeps the customers out); between 0 and 36 in a check
  fails, since nobody can pass it (ADA 403.5.1).
- A drive-through at the closed end has no wall in an L (it is the corner): put it in the wall behind.
- Both wings are one unit in the model, with one panel numbering for their circuits. The second wing has its own
  ceiling beyond the main one's, its own lights, and no cameras (the registers are on the main run).
- The corner is the picked line's end. Where a wall crosses there, the line ends at that wall's face
  (odishared.placing), so the second wing stands against the face. A line longer than the main run is filled from
  the corner end.

## 9. Arranging by hand, and the window

The window follows `docs/UI_STANDARD.md` and is built with `lib/odishared/ui`: properties on the left, the
elevation and plan in the middle, Checks, Schedule, Circuits and Numbers on the right. What happened is said in the status
bar and under "Placed last" in the Numbers tab; the only dialog is "Place it anyway?" when a check is to fix.

The front counter is made of **blocks**, and a block moves as one (`lib/counterspace/arrange.py`):

| Block | Pieces |
|---|---|
| Food | the food case, and the pickup counter with food service |
| Register *n* | the register and its set-down counter (register 1's is the accessible portion) |
| Lottery | the terminal and the ticket dispensers |
| Display | a space for impulse displays |

- Click a piece in the elevation or the plan to select its block; the arrows (or the arrow keys) change its place
  with the neighbour, as the drawing shows it. Esc clears the selection.
- The gate keeps its end: a move past either end is refused, and the status bar says why.
- **Take out** (or Delete) removes the block. Taking out a register or the lottery unticks "Size the counter for
  this store", because the counts are then the designer's. The last register stays.
- **Arrange for me** goes back to the automatic order with every display space; **Undo** goes back one step.
- The order is part of the design, so every later change plans with it. It is not kept for the next counter.

A check to fix or to look at puts a round marker on the drawing at what it is about (a piece, the cashiers' aisle,
the customers' floor). A click on the marker or on the check's line selects the piece, and after Place selects and
zooms to the placed elements in Revit.

### Check and Update

A placed counter space keeps a record in the model (a DataStorage element named "ODI Counter Space CT-xxxxxx"): the design,
the line and level it was placed on, and where every piece was put.

- **Open placed...** brings a placed counter space back into the window: the one selected in Revit, the only one in
  the model, or one picked from a list. Its design is shown as it was placed, and Place becomes **Update**.
- The checks then say what was changed in the model since: pieces taken out, and pieces moved by hand (more than
  1/2 in). Update asks before it puts them back.
- **Update** takes the counter space out and places the design in its stead, as one undo step: on the same line and
  level, with the same unit ID and name. When the run changes length, its right end stays (an L: its corner).
- **New** leaves the placed one as it is and makes the next Place a new counter space.
- After Place, the counter space just placed is open, so changing the design and pressing Update changes it.
- A counter space placed before records were kept is listed too ("read back from its pieces"). Its design is
  found from the pieces themselves: their kinds give the counts and options, and each setting that moves pieces
  (depth, aisle, ends, gate, drive-through, what is below the top, the run's length, the second wing) is tried at
  every value it can take, keeping the one whose pieces stand where the placed ones do. The checks say how many
  placed pieces it explains. Opening writes nothing; the first Update keeps a record. A front counter arranged by
  hand is not read back: its pieces show as moved, and Update puts them in the automatic order.

What a counter space usually has is proposed when the design leaves it out, in the checks' "Proposed" group: a ceiling,
lights over the counter, shelf lights, cameras, the 42 in ledge, the drop safe, the staff gate, the store format's
registers, tobacco sections, aisle and clear floor (when they are set by hand), and joining two wings whose opening is
too narrow to walk through. A click on a proposal takes the usual option; Undo gives it back. Nothing is taken without
the click.

## 10. What the tool does not decide

- Fixture sizes are typical. Edit `lib/counterspace/catalog.py` to match the fixture schedule.
- The format table is a starting point, not a chain's prototype. Untick "Size the counter for this store" and set
  the counts yourself.
- One straight run only: no L or U counter, no island.
- Where the lottery terminal and dispensers go is set by the state lottery's retailer agreement.
- Security glazing at the counter (ADA 904.6 then asks for a way to talk through it), cameras, height strips and
  the alarm are the owner's and the insurer's.
- Data, the hand sink's piping and the drive-through opening are not modeled.
