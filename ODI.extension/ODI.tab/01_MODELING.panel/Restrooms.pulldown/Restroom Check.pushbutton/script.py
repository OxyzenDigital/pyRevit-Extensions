# -*- coding: utf-8 -*-
"""Open the ADA Restroom window, using the current selection just like the ADA Restroom button."""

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
        app.launch(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Restroom Check could not start:\n\n" + traceback.format_exc())
