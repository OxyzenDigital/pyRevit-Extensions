# -*- coding: utf-8 -*-
"""Counter space (the sales counter of a convenience store): sizing and rules engine (pure Python) + Revit builder.

A counter space is one straight run in three bands, seen from the sales floor:

    the customers' floor     the queue in front, with the clear floor an accessible counter needs
    the front counter        registers, the lottery terminal and ticket dispensers, impulse displays, a heated food
                             case and its pickup; a glass showcase below; a gate for the staff at one end
    the cashiers' aisle      where the staff stand and pass
    the back bar             against the wall behind: base cabinets and a drop safe, tobacco and novelty shelving
                             above, a hand sink where food is served, a drive-through window where there is one

The store's area sets how much of each there is (catalog.FORMATS); the length follows from what stands on it.

Pure-Python modules (no Revit imports, CPython-testable):
    catalog   store formats, what stands on the counter, casework, code reference values
    layout    Config, sized(): the counts for a store's area, plan(): everything placed, as a Space
    rules     accessibility, the cashiers' aisle and the customers' floor, reach, tobacco, lottery, food,
              drive-through and power checks + the numbers
    famspecs  the ODI counter space families as data

Revit modules (IronPython inside Revit only):
    builder   places a Space in the model: back wall, casework, tops, shelving, equipment, outlets, clearances
    preview   WPF drawing of a Space: elevation and plan
    app       the window
"""
