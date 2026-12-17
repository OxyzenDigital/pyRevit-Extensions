# Walk-In Cooler — Plan: ADA-style window, refrigeration equipment, loads, roof condenser

Status: phases 1 to 5 built (phases 4 and 5 on 2026-12-06). Plan date: 2026-12-05.

Phase 4 as built:
- **Check** in the window header reads the placed cooler back (`reader.py`, `asbuilt.py`), follows the selection, and
  reads it again after each change near the cooler. It checks the equipment that is installed, not the design.
- The planned temporary overlay was replaced by the shared `ODI - Clearance Zone` family: aisle, air space behind each
  unit cooler, service and airflow around the condensing unit. The Clearances button hides or shows them.
- Suction, liquid and condensate pipes (`refrigerant.py`) use typical line sizes. They, and the zones, stay outside the
  group and are redrawn by Place, Update and the Check button only when the cooler changed.

Phase 5 as built:
- **Export CSV** and **Calculation view** in the window header write what the window shows: the design settings, or in
  Check the cooler as it stands. Both come from the same tables (`calcsheet.py`).
- The views (`calcview.py`) are full-size drafting views, one per page: the tables flow down columns at least 6.5" wide
  that fit the sheet's drawing area (two on an 11 x 17, about 9.4" high), at the same text size; a table that runs out
  of room goes on in the next column "(continued)", and the next page goes on the next sheet. One set per cooler; drawing it again replaces
  only what the tool drew, so its sheet, its name and added notes stay.
- *Decided: placed on a sheet.* The first time, the view goes on a new sheet with the title block most used on the
  project's sheets, numbered after the highest M sheet (M-102 -> M-103), else as an M sheet shaped like the others
  (A101 -> M601), else M-601; named "Walk-In Cooler Calculations - <unit>" (upper case when most sheet names are).
  A view already on a sheet stays where it is.

Tool today: `ODI.tab/01_MODELING.panel/Coolers.pulldown/Cooler Doors.pushbutton` (modal `ui.xaml`, one
2,750-line `script.py`, `data_model.py`, `camshelving_family.py`).

---

## 0. The window (docs/UI_STANDARD.md)

The window follows the ODI standard and takes its look from `lib/odishared/ui`: no styles or colours of its own, so it
follows Revit's light or dark theme.

- **Tabs** named Create and Check. One plan and one Checks list serve both; Check hides the settings column.
- **Left:** the settings (Room, Box, Doors, Shelving, Lighting and power, Refrigeration, Electrical service).
- **Right:** Checks (to fix, to look at, then "Met, and for the drawings"; a check offers its fixes as buttons, and the
  failing ones that can be fixed are repeated on top under "How to pass") and Numbers (refrigeration, load calculation,
  panel order, electrical, Export CSV, Calculation view; for a placed cooler what is installed and "make again").
- **Words:** Place… / Update, Pick room or line…, Reference plane, Take out.
- **Settings** are `odishared.ui.form` rows made from the list in `walkincooler/formview.py` (kind, setting, label,
  tooltip, shape), not XAML. They stay in the view model, which the builder reads: a control writes its own setting,
  and the form shows the view model again after every re-plan. To add a setting, add a row to that list.
- **Markers:** every check to fix or to look at puts a round marker on the plan at the item it is about (aisle, entry
  door, unit cooler, shelving, condensing unit, a clashing part). A click on the marker or on the check's line selects
  the item; in Check, Revit selects it and zooms to it. "Check markers" under the plan turns them off.
- **Results stay in the window.** The status bar says what happened, coloured by severity; what Place or Update did is
  listed under Numbers, "Placed in the model". A dialog only asks a question: place with checks that fail, a cooler
  that overlaps or does not fit, room walls that move, doors that were moved, two panels to share.
- **One window** per Revit session (`odishared.ui.window.launch`); the buttons that start a pick are off while Revit
  works.

## 1. What we take from the ADA Restroom window

| ADA Restroom (lib/adarestroom) | Walk-In Cooler equivalent |
|---|---|
| One **modeless** window (`app.py`), work pushed into Revit's API context | Same. The cooler stays open while you move the roof reference, change doors, look at the model. |
| What is selected decides the tab: room → **Check room**, nothing → **Create new**, a placed group → edit | Placed cooler group selected → **Check cooler**; nothing → **Create new**; a cooler group → **Edit** (replaces today's "Update Mode" prefill). |
| Ribbon-style chip strips: *Layout* themes, *Room and accessories* presets | Chips for **Box type** (Cooler 35 °F / Freezer −10 °F), **Presets** (6/8/10/12-door display; 8×8, 8×10, 10×12 back-of-house), **Equipment** (catalog sizes that fit the load). |
| Live **plan canvas** (`planview.py`): click an item → Properties palette | Plan of the box: panels, display doors + mullions, entry door swing, Camshelving, evaporator with air-throw arrow, lights, 36" aisle, service clearances. Click to select. |
| Revit-style **Properties palette** with grey Expanders | Expanders: Box · Doors · Shelving · **Refrigeration** · **Electrical** · **Roof / Condenser** · Model settings · Code checks · Load calculation. |
| **Code checks** headline + red *fix* panel with one-click fixes (`find_fixes`) | Same, driven by the food-storage / energy / NEC rules in §2. E.g. "Evaporator short 1,450 Btu/h → pick next size". |
| **DirectContext3D overlay** of clearances in Revit views (`overlay.py`) | Condenser service/airflow zones and the 10 ft roof-edge zone on the roof; evaporator service zone in the box. |
| Settings JSON stored on the group type; read back to edit (`edit.py`) | Same; replaces the parameter-sniffing prefill. |
| Pure-Python engine, CPython-testable, + `dev_tools/verify_adarestroom.py` | `lib/walkincooler/` engine + `dev_tools/verify_walkincooler.py`. |

**Code layout** (mirrors `lib/adarestroom`):

```
lib/walkincooler/
  catalog.py      pure  panels, doors, Camshelving, evaporators, condensing units, refrigerants, NEC tables
  loadcalc.py     pure  refrigeration box load (Btu/24h → Btu/h), equipment selection
  electrical.py   pure  per-item loads, MCA/MOCP, breaker, conductor, circuit grouping
  rules.py        pure  food-storage, energy, mechanical, NEC checks → list of findings + fixes
  roomfit.py      pure  a box in a room: the spaces people need, what is in the way
  standing.py     pure  which wall and end; offers.py: what makes it fit; smallest.py: the least floor without a room
  layout.py       pure  box geometry, door bank, shelving, evaporator + light positions (from today's script.py math)
  families.py     Revit generated families (Camshelving moves here; evaporator, condensing unit, thermometer)
  builder.py      Revit places/updates the cooler group (today's script.py steps 0–12, split up)
  roof.py         Revit roof detection, roof reference plane, condenser placement
  app.py / app.xaml, createtab.py, checktab.py, planview.py, overlay.py   Revit/WPF
```

The button's `script.py` shrinks to the ADA-style 10-line launcher. Shared widgets (plan canvas, palette
styles, overlay) are **copied and adapted** first; we extract a common `lib/odiui` only once both tools use
the same code — not before.

---

## 2. Design rules (food storage + energy + mechanical + electrical)

All are checks in `rules.py`; each has a code reference and, where possible, a fix.

### Food storage (FDA Food Code 2022, as adopted by the local health department)
| Rule | Ref | Check / effect in the tool |
|---|---|---|
| Cold holding ≤ 41 °F; design box 35–38 °F (cooler), ≤ 0 °F, design −10 °F (freezer) | 3-501.16(A)(2), 3-501.11 | Box type sets design temp; load calc fails if equipment can't hold it at design ambient. |
| Ambient thermometer in each unit, readable, in the warmest part (near the door) | 4-204.112(A), 4-203.12 | Place a thermometer item by the entry door; check present. |
| Lighting ≥ 10 fc at 30" AFF; shielded / shatter-resistant lamps | 6-303.11(A), 6-202.11 | Lumen-method check from fixture lumens, count, box area; vapor-tight shielded fixtures only. |
| Food stored ≥ 6" above floor | 3-305.11(A)(3) | Lowest shelf ≥ 6" (Camshelving 8" passes). |
| Shelving NSF/ANSI 7, vented for airflow | 4-101/4-201 (NSF listing) | Catalog flag on shelving types. |
| Floors smooth, durable, non-absorbent; floor/wall juncture coved | 6-101.11, 6-201.11, 6-201.13 | Quarry tile (exists) + cove base item. |
| Condensate / floor drains indirect (air gap) | IPC 802.1.1, IMC 307.2 | Evaporator drain run to an indirect receptor outside the box (note + stub). |
| Aisle ≥ 36" in front of shelving; entry door ≥ 34" clear | practice / accessibility where required | Already validated for back-wall shelving; extend to all shelving. |

### Energy (10 CFR 431.306 for walk-ins; IECC C403.10 where the federal rule doesn't apply)
- Walls/ceiling/doors **R-25** cooler, **R-32** freezer; freezer floor **R-28** → panel thickness choice must meet it.
- Display doors: cooler double-pane w/ heat-reflective treatment, freezer triple-pane; anti-sweat heater **controls**.
- Entry door: strip curtain or spring-hinged/automatic closer; tight-fitting gaskets.
- Evaporator fan motors < 1 hp: ECM or 3-phase. Condenser fan: ECM / variable speed.
- Lights ≥ 40 lm/W, or auto-off within 15 min unoccupied (occupancy sensor already placed).

### Refrigerant (EPA Technology Transitions, 40 CFR 84 subpart B)
- Walk-ins with a **remote condensing unit**: interim limit **GWP ≤ 1,400** under the May 2026 reconsideration
  rule; **150 / 300** (≥ / < 200 lb charge) from **1 Jan 2032**. The rule is under D.C. Circuit challenge — the
  catalog keeps the limit as data, not code, so it is one edit if it changes.
- Rule: fail > 1,400, warn if > 300 ("not compliant after 2032"). Typical picks: R-448A/R-449A (≈1,300–1,400,
  interim only), R-454C / R-455A (A2L, < 150).
- A2L refrigerants: flag charge vs room volume (ASHRAE 15 / UL 60335-2-89) for the box — warning, verify.

### Mechanical (IMC)
- Roof equipment > 16 ft above grade needs permanent access (IMC 306.5) — check + note.
- Equipment within 10 ft of a roof edge with > 30" drop needs a guard (IMC 304.11) — overlay zone + check.
- Condenser ≥ 10 ft from outdoor-air intakes (IMC 401.4) — check against other Mechanical Equipment on the roof.
- Manufacturer service/airflow clearances (catalog per unit; default 24" sides, 48" air discharge, 36" service side).

### Electrical (NEC 2023)
- Condensing unit: conductors ≥ **MCA** (440.33), OCPD ≤ **MOCP** (440.22), from nameplate; computed only when
  no nameplate: MCA = 1.25·RLA_max + ΣFLA, MOCP = 2.25·RLA_max + ΣFLA rounded **down** to a standard size (240.6).
- Disconnect within sight of the unit (440.14), rated ≥ 115 % RLA (440.12).
- 125 V 15/20 A **GFCI** service receptacle within 25 ft of roof equipment (210.63, 210.8(B)).
- Damp/wet-location fixtures in the box (410.10); light and anti-sweat heater circuits per §4.

---

## 3. Refrigeration load calculation (`loadcalc.py`)

Standard box-load method (as in the Heatcraft / KeepRite engineering manuals), Btu per 24 h:

1. **Transmission** — each wall, ceiling and floor: `A × (1/R_total) × ΔT × 24`. ΔT uses that surface's outside
   temperature: conditioned space (75 °F), kitchen (90 °F), ceiling plenum (90 °F, user-set), slab on grade
   (55 °F) or the exterior design temp for walls exposed outside. Glass display doors use the door U-factor.
2. **Infiltration / usage** — air changes per 24 h by box volume (manual table) × heat per ft³ for the
   outside condition vs box temp; ×2 for heavy use; display doors add customer openings per hour.
3. **Product** — lb/day × specific heat × (entering − box temp), pull-down over 24 h; produce adds respiration
   heat. Presets: "Beverage display", "Dairy", "Produce", "Meat", "General".
4. **Miscellaneous** — lights (W × 3.413 × h), people (≈ 840 Btu/h each at 35 °F × hours),
   evaporator fan motors (24 h), anti-sweat heaters (from the door catalog).
5. Total × **1.10** safety factor ÷ **run time**: 16 h (cooler, off-cycle defrost) / 18 h (freezer, electric
   defrost) → **required Btu/h**.

**Selection**: evaporator at TD 10 °F (8 °F for produce / high humidity) → saturated suction temp =
box − TD. Condensing unit at that SST and the **roof** design ambient (ASHRAE 0.4 % dry bulb for the project
location + 10 °F roof gain, user-editable). Both pick the smallest catalog model ≥ required, with the
balance point shown. A sanity check flags results far outside rule-of-thumb Btu/h per ft³.

Output: a Load calculation expander (every line visible, editable inputs) and an exportable calc sheet
(text/CSV first; drafting-view table later).

---

## 4. Equipment, placement and electrical loads

### Generated families (built like Camshelving: Generic template, labelled planes, locked extrusions)
| Family | Category | Host | Key parameters |
|---|---|---|---|
| ODI - Unit Cooler (Evaporator) | Mechanical Equipment | ceiling face | W/D/H, Btu/h @ TD, fans, fan W, defrost type/W, CFM, throw, drain size; elec. connector |
| ODI - Air-Cooled Condensing Unit | Mechanical Equipment | **work plane** (roof reference) | W/D/H, Btu/h @ SST/ambient, refrigerant, GWP, voltage/phase, RLA, FLA, MCA, MOCP, clearances; elec. connector |
| ODI - Walk-In Thermometer | Specialty Equipment | wall face | — |
| (existing) lights, outlets, sensor, switch | add electrical connectors / loads where missing | | |

Catalog values ship as **"typ." representative data** (marked so) until we load a real manufacturer table;
the palette shows which values are nameplate vs typical.

### Evaporator placement (in the box)
- On the ceiling, blowing **along the long dimension**, not at the display doors or the entry door.
- Back of unit ≥ catalog clearance from the wall (default 12"); throw ≥ box length or a second unit.
- No clash with Camshelving tops, door lights, ceiling lights (moved if needed); drain toward the nearest wall.

### Condenser on the roof — the roof reference
1. **Find the height**, in this order: the "Roof elevation" field; the roof level (lowest level named *roof* above the
   box, else the highest level; parapet, ceiling and plenum levels never count); a roof modelled above the box; else
   10 ft above the box, left there for the user to align with the roof later.
2. **Make the reference** (always, so behaviour is the same with or without a roof): a horizontal reference
   plane named `ODI Cooler Roof Reference - <cooler>` at that height. It shows in elevations/sections. Update leaves it
   where the user put it, unless the "Roof elevation" field was changed.
3. **Host the condensing unit on that plane** (work-plane-based family). Moving the plane later — once the
   real roof exists — moves the unit with it. The window shows *Roof: found (Roof Type X)* or
   *Roof: reference only — move it when the roof is modelled*, and the Check tab reports the plane's Z vs any
   roof now above the cooler.
4. Position: above the box (short line set), pushed in so it is ≥ 10 ft from known roof edges; clearances drawn
   by the overlay. Sloped roof > ¼"/ft → note "equipment rails / curb".
5. Optional (phase 4): suction + liquid line set as ACR copper pipes from evaporator to unit, sized from the
   catalog by capacity and run length; roof penetration marker; condensate stub to the indirect receptor.

### Electrical loads (`electrical.py`, Electrical expander)
Table per item: voltage/phase, VA, FLA/RLA, MCA, MOCP, breaker, conductor (310.16, 75 °C), circuit.
- Condensing unit — dedicated circuit (208-230/1, 208-230/3 or 460/3, user choice), roof disconnect.
- Evaporator — fans (+ defrost heaters for freezer), usually its own 208/1 or 120 V circuit per catalog.
- Display-door anti-sweat/frame heaters — per door, with controller, grouped onto 120 V circuits by load.
- Lights + occupancy sensor, door-light strips, box-top outlets — today's circuits, now with real loads.
- Roof GFCI service receptacle — new 120 V circuit.
- Summary: connected VA and amps per voltage, plus the circuits created (today's step 11 now uses these loads,
  so the Revit panel schedule carries them).

---

## 5. Phases

| Phase | Deliverable | Verified by |
|---|---|---|
| 1 | Pure engine: `catalog`, `loadcalc`, `electrical`, `rules` + `verify_walkincooler.py` | CPython tests against hand calcs (one cooler, one freezer) |
| 2 | Modeless window, Create tab: today's options moved into palette + plan canvas + checks; `builder.py` from `script.py` (same model output) | Rolled-back Revit run: model identical to today's tool |
| 3 | Evaporator + condensing-unit families, roof reference + placement, electrical connectors/circuits, Load + Electrical expanders | Rolled-back runs: with roof, without roof (reference moves unit) |
| 4 | Check tab (read placed cooler back, live), overlay, line set / condensate stub | Select a placed cooler, move items, checks update |
| 5 | Calc sheet export (CSV → drafting-view table on a sheet) | Output compared to engine numbers |
| 6 | Fit to a picked room (`roomfit.py`, `roomread.py`) | Tests on rectangular and L-shaped rooms; placed and updated in a throwaway project |
| 7 | L-shaped cooler (`shape.py`): two wings with doors, shelving and unit coolers each | Tests for all four variants; placed, updated and fitted in throwaway projects; rectangles identical to before |
| 8 | Units without groups, moved and missing parts, live updates, panel finishes, floors, light level | Throwaway projects: copy, move, delete, update; window run with simulated clicks |
| 10 | Ceiling lights in rows over the aisle, switch beside the access door, safety notes on Check | Offline checks; throwaway projects (switch with a loaded switch family) |
| 9 | Panel order, 36" access door, roof curb and clearance, connected pipe systems with insulation, shared panel between units, beer cave | Throwaway projects for each; not yet run from the ribbon with real clicks |

Each phase is its own commit; phase 2 must not change what gets modelled.

### Fit to a picked room (the seven steps of `docs/LAYOUT_STANDARD.md`)
- **The box is the lead item** (`standing.py`): every wall of the room, and both ends for the entry door, are tried; an L
  goes in every corner. The first place that also passes the cooler's own checks (aisle, unit coolers, lights) is taken.
  A back wall or an entry door end the user sets stays (*Back wall*: Auto gives it back), and a placed cooler stays at
  its wall. *Next place* steps through the places that fit; *Arrange for me* goes back to the best one.
- Rooms with square corners, rectangular or L-shaped, at any angle. The cooler is a rectangle or an L (below).
- *Largest that fits*: most doors, then greatest depth (up to 12 ft). Typing a size turns it off: that size is fitted, and
  the largest is offered beside it. What "best" means is `standing.aim`, in one place.
- A room that cannot be used, or where not even one door fits, shows the reason and no cooler. The least depth the tool
  takes by itself leaves the 36" aisle between the shelving (7'-7" with both shelvings).
- Always kept: the aisle at the glass doors (door width + 36", code minimum 44"), the space at the entry door (60", minimum
  44") and a path between them. Columns, equipment and the room's own doors are kept clear.
- **When it does not fit (`offers.py`)**, the least change that makes it fit is a button, each one tried: another place in
  the same walls, the wall that moves least (one before two, 48" each at most, whole inches: an inch less fails), the
  code-minimum clearances, fewer doors, less depth, the largest that fits; leaving out the back shelving last. When
  nothing does, each wall says why. The line under the headline says
  which wall Place moves, the plan shows its new place, and Undo takes the offer back; Place asks, naming the wall, how far it goes and
  what that does next door, and moves it in the same undo (`odishared/roomwalls.py`). Exterior, pinned, grouped and linked
  walls stay; a structural wall can move, and the question says to check with the engineer.
- A larger cooler (the minimum clearances, another wall when one is set, one more door) is offered, never applied unasked.
- The window follows the model; the placed cooler changes only on Update. Its walls are not room bounding.

### Where the cooler goes (same steps as the other ODI layout tools, `odishared/placing.py`)
- **A room** selected when the window opens is used at once. *Pick room or line…* asks for the room and its
  back wall (Esc at the wall: the tool tries them all).
- **No room, the size (`smallest.py`):** the user gives the number of glass doors or the *Storage area* (clear floor
  inside); *Smallest that works* finds the depth, and for an area the doors, with the least floor, counting the aisle and
  the entry door space, every check met. For an area, the most doors and not over 12 ft deep within 5 % of the least; a
  deeper one comes with the 12 ft one beside it. Typing a depth turns it off, Arrange for me on.
- **No room, the place:** in a floor plan, pick the **reference plane, wall or line** of the back wall (Esc: two points instead, kept
  as a reference plane "ODI walk-in cooler line"), then the side the cooler is on. The glass doors face away from the
  line. *Pick room or line…* takes the line before Place when Esc is pressed at the room; without it, Place asks for it.
  *Reference plane* opens Revit's own tool to draw the line first, with every snap.
- On a wall, the cooler keeps the same gap to the wall's face as in a room. Away from walls, its back is on the line.
- When fewer doors are offered because it does not fit, the cooler keeps the end where the line started.

### Units, moved parts and missing parts (phase 8)
- **No Revit group.** Every part, pipes and clearance zones included, carries `ODI Unit ID` and `ODI Unit` (shared
  parameters in `odishared/params.py`, for filters and schedules). *Select unit* selects them all to move or copy.
- **A copy** is found by its own floor and becomes a unit of its own the first time the tool reads it.
- **Moved parts stay.** Each movable part (unit coolers, ceiling lights, sensor, shelving, outlets, switch) stores where
  the layout put it (`ODI Item Offset`). On Update a part found elsewhere goes back to where the user had it, turned as
  it was, while that spot is still in the box; otherwise it follows the layout.
- **Missing parts.** The numbers built are stored with the design. A deleted part shows in Check with an *Add* button and
  in the status line when the cooler is opened; Update makes it again and keeps the rest.
- **Apply changes as I make them** (while a placed cooler is edited): changes that leave size and shape alone go to the
  model at once; size and shape wait for Update.
- **Front wall:** one panel wall per wing with the display-door curtain wall embedded in it, so they move together.
- **Panels:** 3/16" painted stainless steel skins inside the nominal thickness; white inside, white / gray / black outside.
- **Floor:** a freezer always has insulated floor panels (set into the slab); a cooler always has 6" red quarry tile.
- **Ceiling lights** by light level (10 / 20 / 30 / 50 fc), estimated for a 4,000 lm fixture, CU 0.60, LLF 0.80.
- **Gap to room walls:** 0 by default; only the drain route behind the box adds space.
- **Panel order** (`panels.py`, shown in the window and on the calculation sheet / CSV): 46" standard panels, 23" and
  11 1/2" fillers, 12" corner panels; what is left of a run is one piece cut to width (a rest under 6" is shared with
  the last panel as two equal cut pieces). Walls, ceiling, insulated floor, the header over the doors, door sections.
- **Access without an entry door:** with Entry door = None, the end display door chosen (left / right; on an L the free
  end of wing 1) is 36" clear and the shelving unit behind it is a type "on casters".
- **Condensing unit:** on a 14" roof curb (type parameter Curb Height), two refrigerant connections facing down inside
  the curb. It keeps 3 ft from other mechanical equipment on the roof and stays over the box: placed, re-placed or
  kept, it moves to the nearest clear spot when it is not. The families are rebuilt once when they are older.
- **Pipe systems:** suction and liquid end on the connections of the unit coolers and of the condensing unit, so each
  line is one Revit piping system with its equipment, named after the unit (`WIC-<id> Suction`, `Liquid`,
  `Condensate`). Suction is insulated (3/4" cooler, 1" freezer), a freezer's drain 1/2". Revit has no refrigerant
  calculation: sizes come from the tool's tables and are on the calculation sheet. Wing 2's lines of an L end beside the
  unit (it has two connections). On the liquid line (`accessory_family.py`, generic pipe accessories, typical sizes,
  `refrigerant.accessory_spots`): the filter-drier and then the sight glass near the condensing unit's outlet, on the
  first run from it with room; the liquid solenoid valve near the unit cooler, upstream of its expansion valve, on the
  last run before the unit (before the split when the line feeds several), so pump-down empties the evaporator. When
  no run there has room, the valve follows the sight glass and Check says so. They are drawn again with the pipes.
- **Units side by side:** panels of two units back to back are found on Check ("Share one panel"), or select the two
  panels and open the tool. The thicker panel stays (the first one picked when equal); the other unit stores that its
  wall is the neighbour's and is not built again. With a door, the freezer of the two is entered through the shared
  panel. When both drains come down at the shared panel, outside behind the boxes, the drain of the unit that gave
  up its panel runs on behind it and tees into the other unit's drop: one trap, one floor sink. Its line is lowered to
  slope all the way to the tee; when its unit coolers hang too low for that, it keeps a trap of its own.
- **Ceiling lights:** the count is the lumen method for the chosen level (4,000 lm fixture, CU 0.60, LLF 0.80). The
  4 ft fixtures run end to end along the door wall, in as few rows as hold them (4 ft 6 in per fixture), and the rows
  are spread over the aisle between the door shelving and the back shelving, not over the shelves.
- **Fixture data:** lumens, length and watts come from the chosen lighting family type (its parameters, or the type
  catalog in `_Resources` before it is loaded); 4,000 lm and 4 ft when it gives none. The count, the row length and
  the footcandles on Check use them.
- **Arranging in the window (`arrange.py`, docs/UI_STANDARD.md section 4):** click a unit cooler, a back-wall shelving
  unit, a ceiling light, a Camshelving unit or the entry door in the plan; the bar above the plan steps it (arrow keys,
  6 in; Shift 1 in), takes it out (Delete), undoes (Ctrl+Z) or puts everything back (Arrange for me). A light moves
  along the wing and across it, the others along their wall; a shelving unit pushes the next ones along. A step that
  breaks a rule is refused and the status bar says why: through a wall, a light over the shelving or under a unit
  cooler, a shelving unit past the end of its row, a unit cooler within 6 in of a wall, the entry door opening into
  the shelving. A unit cooler and the entry door are not taken out; a Camshelving unit only comes out (it stands
  behind its door). The moves are stored with the unit (`Arrangement`); the plan and the builder both read them, and
  the entry door's step sets Entry door place. Doors shift also moves a rectangle's door bank (as far as the 6 in
  jamb allows), and a typed shift is not read back as a move.
- **An L arranged by hand (Box):** Wing 1 length and Wing 2 length (outside, along the doors; blank: as the doors
  need) make a wing longer with solid panel at its free end; Doors shift and Wing 2 doors shift move a bank along its
  wing (right as you face it). "Hold the floor area" keeps the clear area it has when ticked: wing 2's length then
  follows wing 1's, and the Area row shows the area and whether it is held (wing 2 can't be shorter than its doors
  need). All are stored with the unit; doors moved in the model are measured from this design, so a longer wing or a
  typed shift is not read as a move.
- **Changed by hand (Check):** ceiling lights lying across the aisle ("Turn along the aisle" / "Leave them") and parts
  moved from their place ("Put back as designed" / "Leave them"), each with a recommendation. What the user leaves
  is stored with the unit (`Accepted`) and shows as a note afterwards.
- **One part at a time (Check):** the fix buttons of a finding show while checking a placed cooler (only the ones
  that change the model). Below the summary, one button per part of the design (ceiling lights, door lights,
  shelving, equipment, switch and thermometer, everything) makes that part again as designed with
  `place(..., redo=roles)`; the rest keeps the parts the user moved. Update (top right) brings the whole cooler up
  to date: it also turns lights lying across the aisle, unless the user chose to leave them, and keeps moved parts.
- **Clash check (Check, `clash.py`):** every part the tool placed is tested against the model elements that overlap
  it (bounding box, then solid, then shared volume: touching faces and hosts do not count; 0.01 ft3, less for pipes
  and wire shelving). One finding per group of parts (box panels, shelving, lights and devices, unit cooler,
  condensing unit, pipes) and other element, each with "Show both", "Leave it" and, where the tool can act, a fix:
  remove the shelving unit, drain at the other end, condensing unit to a clear spot, slide a ceiling light clear of
  the unit cooler. Box panels against structure or ducts are a recommendation only. Pipes through roof, floor,
  ceiling and walls are one note (sleeve and seal). Loaded linked models are tested too, read only: a clash with a linked element names the link, "Show both" shows the
  link, and the only fixes offered are the ones that change the cooler (shelving, drain end). The headline reads "Correct" when
  nothing is left to fix or warn about, with how many findings were left by choice.
- **Pipe sleeves** (`odishared/sleeves.py`, for any tool that draws pipes): where a pipe of the unit passes through a
  wall, roof, floor, ceiling or one of the cooler's own panels, a sleeve is drawn round it with the pipes: bore = pipe
  with insulation + 1 in, up to the next 1/2 in; 1 in past each face, 8 in above a roof. A DirectShape in Pipe
  Accessories, part of the unit, deleted and drawn again with the pipes. It does not cut the
  host. A wall, floor or ceiling built across the pipes later (or one taken away or moved) makes the pipes due:
  "Update pipes and clearances" draws them again with the sleeves they need now.
- **Door frame** (`catalog.py`, from a vendor's fabrication drawing: 4 doors of 762 x 2006.5 mm in an opening of
  3138 x 2067 mm): the door size in the list is the **leaf**. The leaves stand 22.5 mm apart, so the opening in the
  cooler wall is doors x (leaf + 22.5 mm) wide and leaf + 60.5 mm high; a 30 in door is on 30.89 in centres. The
  curtain wall type `ODI - Cooler Doors W" x H" Frame` has its own mullions: 3 1/2 in between doors, 1 3/4 in jambs,
  head and sill, so every door shows the same glass (695.6 mm for a 30 in door; the drawing: 692 to 695.3) and the
  parts add up to the bank with nothing left. The frame's flange (13.5 mm all round) is not modelled. The frame
  sizes are a vendor table, `walkincooler/door_frames.json`: one vendor today; another is added there (its sizes, its
  own type suffix) and made the default, without a code change.
- **Coolers made before the door frame** keep their type (`ODI - Cooler Doors W" x H"`, the door width as spacing,
  2 1/2 in mullions) and are read as they are; Update gives them the frame, which makes the bank 0.89 in wider per
  door and 2.38 in higher.
- **Units side by side share one panel.** After Place or Update, a side or back panel that stands against, on top of, or up to 18" inside a panel of the unit beside it (cooler, freezer or beer cave) is taken away and that unit's panel serves both, so no panel is counted twice. The thicker panel stays: when this unit's is the thicker one, the Check tab offers the share instead. What is shared is stored with the unit and read again on every Update, so a window opened earlier cannot bring the panel back. A unit that shares a panel is anchored at it and grows or shrinks on its other side.
- **Drain end is the user's choice.** Left and right are the unit's own, seen from outside its doors. The tool no longer moves the drain toward a unit standing beside it; the Check tab warns when the chosen end has a unit there. "To a floor sink" (with "Pick floor sink", else the nearest floor sink or floor drain in the model, one the drain can reach first) brings the drain down at the end of the back wall nearest the sink and runs its open end to over the sink, sloping 1/4 in per ft and stopping 2 in above the floor (air gap), up to 16 ft of pipe. An L-shaped box runs each wing's drain to the sink when the sink is inside that wing or behind its back wall. A sink across a panel, or further away, is not reached: the drain stops at the trap and the Check tab says so.
- **The Design tab shows a placed cooler as it stands.** While the window's settings are the model's, the plan is the one read from Revit (equipment, shelving, lights and pipes where they are now, as on the Check tab) and follows changes made in Revit. A changed setting shows the designed layout as a preview until Update; taking the change back shows the model again.
- **Round the placed cooler:** its plan also shows the floor sink the drain runs to (green square, when it is near enough to
  draw) and the edge of a unit standing beside it (grey, dashed), and their checks put their markers there.
- **Lights and unit cooler:** the light row stops 2 ft 6 in short of the end wall a unit cooler hangs on.
- **Pipes drawn again:** the fittings Revit adds by itself at a joint or a connection are deleted with the old pipes,
  so the new ones connect to the equipment again.
- **Light alignment:** a linear fixture is mounted with its length along the aisle. A family drawn with its length
  along its own y (the WTZ vapor-tight) is measured after placing and turned a quarter (`align_linear_lights`).
- **Light switch and thermometer** (`device_family.py`): the switch outside beside the entry door at 48 in, the
  ambient thermometer inside the same panel at 60 in; with no entry door both are on the front beside the 36" access
  door. The thermometer family (`ODI - Cooler Thermometer`) is always built; the switch family
  (`ODI - Cooler Light Switch`) only when the project has no switch family.
- **Safety devices** (`device_family.py`, modelled as small generic devices): the high-temperature alarm (Security
  Devices, 120 V) outside above the light switch at 66 in; one battery emergency light inside over the way out, 9 in
  under the ceiling; for a freezer also the lighted alarm button inside at 48 in (low voltage to the alarm) and the
  heated pressure-relief port (120 V) high on the entry panel. The alarm and the port heater share one circuit; the
  emergency light has its own, for the emergency panel. Check still notes the inside release on the door and the
  heated door frame and threshold.
- **Beer cave** (L only, a checkbox): the corner where the wings meet is closed off with two partition panels and gets
  a 36" customer door in wing 1's front; with the doors inside the L the cave takes 5 ft of wing 1's front beside the
  corner. Wing 1's display doors start past it. Check lists the basics (door opens from inside, level floor, 5 ft
  turning space, light) and warns when no unit cooler is inside the cave.

### L-shaped cooler
- Two rectangular wings at 90° sharing a corner, open to each other, with one floor and one ceiling. Wing 2 is on the
  **left or right**, seen facing the doors of wing 1; the glass doors are on the **inside** or **outside** of the L.
- Each wing has its own door count and depth (wing 2 as wing 1 when blank). The entry door is at the end of either wing.
- Doors inside: wing 2's doors start one door width + 2" or more from the inner corner, so open doors do not collide.
- One unit cooler model for the whole box, at least one unit per wing, never both wings on the same wall. Each wing has its
  own line set to the shared condensing unit, which is over the corner, and its own trapped condensate drain.
- Without a room, the line of the back wall starts where the back walls of both wings meet and runs along wing 1. The way
  it is drawn sets wing 2 to the left or right. Update keeps the outer corner when the size changes.
- In a room, a third pick gives the wall of wing 2. A room corner puts the doors inside; a corner that sticks into the room
  puts them outside. *Largest that fits*: most doors, then largest floor, 8 to 12 ft deep (7'-6" if nothing deeper fits).
- Larger sizes for an L are worked out on *Look for a larger cooler*, because the search takes a few seconds.

## 6. Decisions needed (defaults used until answered)

1. Box types: cooler only, or cooler + freezer now? *(default: both — freezer changes insulation, defrost, doors)*
2. Condensing-unit voltage: *(default 208-230/3; options 208-230/1, 460/3)*
3. Design ambient: *decided, from the project location.* A new cooler takes Outdoor design from the nearest city in `climate.json` (typical design dry bulb, about ASHRAE 0.4 %) to the project's site, and Roof ambient as that plus 10 °F. The window says which city; both stay editable, and a site far from every city in the table says so.
4. Equipment catalog brand to model the tables on: *decided, Heatcraft/Bohn, typical.* `equipment.json` lays the data out as Heatcraft / Bohn publish it: unit coolers in Btu/h at 10 °F TD at their rating SST (25 °F air defrost, −20 °F electric defrost), condensing units as a capacity table by SST (rows) and ambient 90–115 °F (columns), read between rows and columns, with RLA, LRA, MCA and MOP per voltage. The values stay typical and are marked so; a maker's own table replaces them.
5. Refrigerant default: R-448A (interim, cheaper) or R-454C (2032-proof)? *(default R-454C)*

## Sources
- FDA Food Code 2022 (3-501.16, 3-305.11, 4-204.112, 6-303.11, 6-201.13)
- 10 CFR 431 subpart R (walk-in coolers/freezers) — https://www.ecfr.gov/current/title-10/chapter-II/subchapter-D/part-431/subpart-R
- EPA Technology Transitions reconsideration, 91 FR (May 26, 2026) — https://www.federalregister.gov/documents/2026/05/26/2026-10387/phasedown-of-hydrofluorocarbons-reconsideration-of-certain-regulatory-requirements-promulgated-under
- FEDA summary of the 2026 final rule — https://assets.noviams.com/novi-file-uploads/feda/Advocacy_Docs/FEDA_-_Aim_Act_Final_Ruling.pdf
- IECC C403.10 (walk-ins), IMC 304.11 / 306.5 / 307.2 / 401.4, IPC 802.1.1, NEC 2023 Art. 440, 210.63, 210.8(B)
