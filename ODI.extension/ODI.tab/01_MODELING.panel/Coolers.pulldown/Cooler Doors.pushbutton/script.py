# -*- coding: utf-8 -*-
"""Walk-In Cooler: design, place and update a walk-in cooler with glass display doors.

Opens the Walk-In Cooler window (modeless). Nothing selected: a new cooler, placed by drawing the line of its back wall
and picking its side. A Room selected: the cooler is fitted to it. A placed cooler selected (its group, door wall or any tagged part): edit it and update it in place.
The window sizes the refrigeration (load, unit cooler, roof condensing unit), the electrical loads and checks the
food-storage, energy, refrigerant and NEC rules as you change it. Check reads the placed cooler back from the model
and follows your changes."""

__title__ = "Walkin\nCooler"
__author__ = "Oxyzen Digital Inc"
__min_revit_ver__ = 2019


def __context__(context):
    from Autodesk.Revit.DB import ViewType
    if not context.doc or context.doc.IsFamilyDocument:
        return False
    view = context.doc.ActiveView
    if not view:
        return False
    return view.ViewType in (ViewType.FloorPlan, ViewType.CeilingPlan, ViewType.EngineeringPlan, ViewType.AreaPlan,
                             ViewType.ThreeD)


import os
import sys
import traceback

from pyrevit import forms

_HERE = os.path.dirname(__file__)
_LIB = os.path.abspath(os.path.join(_HERE, "..", "..", "..", "..", "lib"))
if _LIB not in sys.path:
    sys.path.insert(0, _LIB)
RESOURCES_DIR = os.path.abspath(os.path.join(_HERE, "..", "_Resources"))


if __name__ == "__main__":
    try:
        from walkincooler import app
        app.launch(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Walk-In Cooler could not start:\n\n" + traceback.format_exc())
