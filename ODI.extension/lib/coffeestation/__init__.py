# -*- coding: utf-8 -*-
"""Coffee station (convenience store self-serve coffee and beverage bar): rules engine (pure Python) + Revit builder.

A station is one straight counter against a wall, or against its own 5 ft half wall when it stands free in the sales
floor: base cabinets, a countertop, the machines on it, cups and lids, a condiment space, a microwave, a floor sink
with the indirect waste lines, filtered cold water, receptacles on dedicated circuits, lights above, FRP or tile on
the wall behind.

Pure-Python modules (no Revit imports, CPython-testable):
    catalog   machines and accessories (footprints, loads, water, drains), code reference values
    layout    Config, and plan(): the machines in customer order, the cabinets under them, the floor sink, pipes,
              receptacles, lights and clearances as a Station
    rules     reach and counter height, aisle, power, water, drainage, lighting and finish checks + the numbers
    famspecs  the ODI coffee station families as data

Revit modules (IronPython inside Revit only):
    builder   places a Station in the model: backing wall, wall finish, casework, machines, pipes, circuits, lights
    preview   WPF drawing of a Station: elevation and plan
    app       the window
"""
