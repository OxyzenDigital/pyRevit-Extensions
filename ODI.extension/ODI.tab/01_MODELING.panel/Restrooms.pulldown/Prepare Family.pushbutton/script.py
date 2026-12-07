# -*- coding: utf-8 -*-
"""Prepare Family: make the selected vendor family the ODI standard for a restroom item.

Measures the family, adds the parameters the ODI families have, saves it to _Resources/Standards, and uses it -
with its real size - in every restroom laid out from then on. Can also swap it in the restrooms already placed."""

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
        from adarestroom import prepare
        prepare.run(RESOURCES_DIR)
    except Exception:
        forms.alert(u"Prepare Family could not start:\n\n" + traceback.format_exc())
