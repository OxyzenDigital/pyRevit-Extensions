# -*- coding: utf-8 -*-
"""Walk-in cooler / freezer engine: refrigeration load, equipment selection, electrical loads, code checks.

Pure-Python modules (no Revit imports; IronPython 2.7 and CPython 3, tested by dev_tools/verify_walkincooler.py):
    catalog     box types, panels, products, equipment, refrigerants, NEC tables, code references
    loadcalc    refrigeration box load (Btu/24 h -> Btu/h) and evaporator / condensing-unit selection
    electrical  per-item loads, MCA / MOCP, breakers, conductors, circuit grouping
    rules       food-storage, energy, refrigerant, mechanical and electrical checks with fixes

Units: box dimensions in FEET, panel thickness and clearances in INCHES, temperatures in deg F,
heat in Btu (per 24 h or per hour as named), electrical in V / A / VA.
"""
