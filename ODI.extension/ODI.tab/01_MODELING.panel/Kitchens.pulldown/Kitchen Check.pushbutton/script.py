# -*- coding: utf-8 -*-
"""Kitchen Check: checks a kitchen in the model and updates what follows from its equipment.

Opens the Commercial Kitchen window (modeless) on its Check room tab."""

__title__ = "Kitchen\nCheck"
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
        app.launch(RESOURCES_DIR, "check")
    except Exception:
        forms.alert(u"Kitchen Check could not start:\n\n" + traceback.format_exc())
