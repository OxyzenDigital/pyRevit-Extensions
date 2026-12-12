# -*- coding: utf-8 -*-
"""Restroom Check: live ADA check of the selected room (modeless).

Opens the ADA Restroom window on its Check tab when a room (or anything in it) is selected: the room
read straight from the model, its items recognized, their clearances drawn (in the window and in the Revit
views) and the ADA rules run; it follows every change you make in Revit. With nothing selected the window
opens on Create - the same window as the ADA Restroom button."""

__title__ = "Restroom\nCheck"
__author__ = "Oxyzen Digital Inc"
__context__ = "doc-project"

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
        from adarestroom import app
        app.launch(RESOURCES_DIR, prefer="check")
    except Exception:
        forms.alert(u"Restroom Check could not start:\n\n" + traceback.format_exc())
