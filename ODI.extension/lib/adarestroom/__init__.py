# -*- coding: utf-8 -*-
"""ADA single-user restroom builder: rules engine (pure Python) + Revit builder.

Pure-Python modules (no Revit imports, CPython-testable):
    catalog   fixtures, accessories, finishes, ADA/IPC reference values
    plumbing  fixture units, drain/vent/supply sizing, pressure check
    layout    room layout templates, ADA compliance checks, size optimizer
    standards your own families in place of the ODI ones: records, measuring, their sizes in the catalog

Revit modules (IronPython inside Revit only):
    families  generates the basic ODI families into _Resources when missing
    builder   places a layout in the model as plain elements that share an ODI Restroom ID (track.py)
    prepare   Prepare Family: adds the ODI parameters to a vendor family and makes it the standard
"""
