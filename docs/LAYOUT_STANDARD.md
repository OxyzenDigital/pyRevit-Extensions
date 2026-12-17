# Laying out a room: the seven steps

How every ODI tool that arranges things in a space works: ADA Restroom, Commercial Kitchen, Walk-In Cooler, Coffee
Station, Counter Space, and any tool after them (Gondola next). `UI_STANDARD.md` says how the window looks; this says
what the engine does. The steps are the user's (16 December 2026).

1. **A room that is selected is the room.** Everything is arranged within its walls, around its doors, columns and what
   stands there, at once. The window opens on Create with that arrangement. A room that cannot be used is named with
   the reason; no layout of another size is shown for it.
2. **Check only checks.** It looks at what is being added (or what was placed) against the rules and the room. It
   arranges nothing and asks for nothing.
3. **The lead item first: fixed only when it exists.** The lead item is the one the rest depends on (table below). One
   that stands in the room already stays exactly there: with the exterior walls, that is the only hard limit. A new one
   is free: every corner, and both walls of it, is tried, and the user can step it from one to the next that fits or set
   its wall.
4. **The rest gathers round it.** Each item goes to its own place by what it serves, and the others make room, as long
   as everything fits. Nothing is taken that breaks a rule or drops an item.
   **Wet fixtures together** means near each other, on the same wall or round the corner on the next one: what counts is
   the run along the walls between them, not that they share a wall. Only across the room, or at the far end of the next
   wall, is apart.
5. **When it does not fit, the tool finds the least change that does**, and offers it as a button, tried and passing:
   first another arrangement in the same walls, then the wall that has to move least (one wall before two; never an
   exterior wall, one that Revit holds (linked, pinned, in a group), or into what stands behind it), then leaving
   something out. The plan shows the wall's new place before anything changes; Place asks, naming the wall, how far it
   goes and what that does next door, and moves it in the same undo step (`odishared/roomwalls.py`; the least move: `odishared/leastmoves.py`). "Make the room larger in Revit" alone is not an answer.
6. **No room: the smallest that works.** The tool searches again and again, from coarse to fine, until no arrangement it
   can make is smaller, then shows it. **Arrange for me** runs this search; in a selected room it runs steps 1 to 5
   with nothing held but what the user fixed. Area comes first. Preferences (wet fixtures together, toward the sewer, the
   squarer room) choose between arrangements within 5% of the smallest; where a preference costs more, the larger one is offered
   beside it with its extra area. In a room that exists the area is given, so there the preferences decide.
7. **Everything clears: Place, and it is done.** No check is left failing unless the user says "Place it anyway".

## The lead item

| Tool | Lead item | Gathers round it |
|---|---|---|
| ADA Restroom | water closet | lavatory, urinal, then accessories by what they serve |
| Commercial Kitchen | hood with its cook line | prep opposite, cleaning as one group, hand sinks by reach |
| Walk-In Cooler | the box against its reference wall, door side | unit coolers, shelving, lights |
| Coffee Station | counter run on its wall, floor sink | machines in the customer's order |
| Counter Space | front counter with the first register | back bar, aisle, queue |
| Gondola (next) | main aisle from the entrance | runs of gondolas, end caps, checkout queue |

## Testing it

Each tool's `dev_tools/verify_<package>.py` has a test of the steps on the engine alone, without Revit:

- **Rooms:** a grid of sizes, each with no door, a door at either end and one in the middle. Every room gives an
  arrangement or a reason. A room never fails when a smaller one inside it passes.
- **Lead item:** every corner and wall is tried where the door leaves it free; a fixed one never moves.
- **Does not fit:** every failing room gets an offer that passes when it is taken, or says why there is none. The wall
  move offered is the least: one step less fails.
- **No room:** the result is compared with a plain search of every size, inch by inch, on a few configurations. Nothing
  found there may be smaller by more than the 5%.
- **Time:** a selected room is arranged in under a second; a search may take longer, with the window usable meanwhile.
