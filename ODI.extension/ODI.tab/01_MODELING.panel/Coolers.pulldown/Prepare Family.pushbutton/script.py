# -*- coding: utf-8 -*-
"""Prepare Family: make the selected vendor family the ODI standard for a walk-in cooler unit (unit cooler or condensing unit).

Measures the family, adds the parameters the ODI families have, saves it to _Resources/Standards, and uses it -
with its real size - in every cooler built from then on."""

__title__ = "Prepare\nFamily"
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
        from walkincooler import prepare
        prepare.run(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Prepare Family could not start:\n\n" + traceback.format_exc())
