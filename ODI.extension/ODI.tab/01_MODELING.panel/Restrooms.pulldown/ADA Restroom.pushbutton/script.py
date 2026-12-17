# -*- coding: utf-8 -*-
"""ADA Restroom: design, place, edit and check single-user ADA restrooms (unisex / men / women).

Opens the ADA Restroom window (modeless). Nothing selected: the Create tab - the smallest compliant
layout, placed with three picks. A room selected (or anything in it): the Check tab - the room as it
is in the model, its clearances and ADA checks, live. A placed restroom with no room: edit it in Create."""

__title__ = "ADA\nRestroom"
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
        from adarestroom import layout
        layout.warm_up()                        # while the window is built: the first room comes quicker
        from adarestroom import app
        app.launch(RESOURCES_DIR)
    except Exception:
        forms.alert(u"ADA Restroom could not start:\n\n" + traceback.format_exc())
