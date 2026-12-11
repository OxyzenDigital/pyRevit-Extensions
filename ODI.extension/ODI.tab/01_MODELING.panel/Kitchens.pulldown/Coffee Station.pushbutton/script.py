# -*- coding: utf-8 -*-
"""Coffee Station: lays out a convenience store self-serve coffee and beverage counter against a wall.

Opens the Coffee Station window (modeless): choose the machines, check the elevation and the plan, then Place."""

__title__ = "Coffee\nStation"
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
        from coffeestation import app
        app.launch(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Coffee Station could not start:\n\n" + traceback.format_exc())
