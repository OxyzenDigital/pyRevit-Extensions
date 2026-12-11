# -*- coding: utf-8 -*-
"""Counter Space: lays out a convenience store's sales counter, the cashiers' aisle and the back bar behind it.

Opens the Counter Space window (modeless): give the store's sales area, check the elevation and the plan, then Place."""

__title__ = "Counter\nSpace"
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
        from counterspace import app
        app.launch(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Counter Space could not start:\n\n" + traceback.format_exc())
