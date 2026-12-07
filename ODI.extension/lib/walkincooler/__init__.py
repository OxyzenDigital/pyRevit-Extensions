# -*- coding: utf-8 -*-
"""Walk-in cooler / freezer engine: refrigeration load, equipment selection, electrical loads, code checks.

Pure-Python modules (no Revit imports; IronPython 2.7 and CPython 3, tested by dev_tools/verify_walkincooler.py):
    catalog     box types, panels, products, equipment, refrigerants, NEC tables, code references
    loadcalc    refrigeration box load (Btu/24 h -> Btu/h) and evaporator / condensing-unit selection
    electrical  per-item loads, MCA / MOCP, breakers, conductors, circuit grouping
    rules       food-storage, energy, refrigerant, mechanical and electrical checks with fixes
    layout      the plan of the cooler from the window's settings
    refrigerant refrigerant line and condensate sizes and routes
    calcsheet   the calculation sheet: tables, CSV, layout on paper
    asbuilt     checks, clearance zones and pipes of a placed cooler, from what reader finds

Revit modules: builder (place / update), reader (read a placed cooler, draw pipes and clearances),
calcview (calculation sheet in a drafting view), the family makers,
app + planview (the window).

Units: box dimensions in FEET, panel thickness and clearances in INCHES, temperatures in deg F,
heat in Btu (per 24 h or per hour as named), electrical in V / A / VA.
"""
