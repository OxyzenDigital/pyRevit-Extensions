# -*- coding: utf-8 -*-
"""Commercial kitchen (convenience store / QSR) layout: rules engine (pure Python) + Revit builder.

Pure-Python modules (no Revit imports, CPython-testable):
    catalog   equipment (footprints, heights, utilities), code reference values, formatting
    sprites   every item as data: footprint, heights, clear zones; placed instances and the scene
    layout    wall packing (hot line under the hood, wash, cold, service), size optimizer
    rules     hood / exhaust / makeup air, aisles, hand sinks, plumbing, fire protection checks + calcs

Revit modules (IronPython inside Revit only):
    famgen    generates the basic ODI kitchen families into _Resources when missing
    builder   places a layout in the model (walls, door, equipment, hood, devices, clearances) as a Group
    reader    reads a kitchen Room back from the model into a scene (Kitchen Check)
    planview  WPF plan drawing of a scene (sprites + clearances)
    app       the window (Create layout / Check room)
"""
