# -*- coding: utf-8 -*-
"""Commercial Kitchen: lays out a compact commercial kitchen with its MEP.

Opens the Commercial Kitchen window (modeless) on the tab that fits the selection: an empty room or nothing opens
Create new, a kitchen opens Check room."""

__title__ = "Commercial\nKitchen"
__author__ = "Oxyzen Digital Inc"
__context__ = "doc-project"
__min_revit_ver__ = 2022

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
        from commkitchen import app
        app.launch(RESOURCES_DIR, "create")
    except Exception:
        forms.alert(u"Commercial Kitchen could not start:\n\n" + traceback.format_exc())
