# -*- coding: utf-8 -*-
"""Manage Annotations: room and door numbers; preview, then move the active view's dimensions, tags and notes clear of each other."""

import traceback

from pyrevit import forms

try:
    from autodim import cleanup
    cleanup.show()
except Exception:
    forms.alert(u"Manage Annotations could not run:\n\n" + traceback.format_exc())
