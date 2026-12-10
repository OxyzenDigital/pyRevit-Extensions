# -*- coding: utf-8 -*-
"""Auto Dimension: the assistant window over the active plan (click), or the quick rule picker (shift-click)."""

import traceback

from pyrevit import EXEC_PARAMS, forms

try:
    if EXEC_PARAMS.config_mode:
        from autodim import app
        app.run(shift_click=True)
    else:
        from autodim import assistant
        assistant.show()
except Exception:
    forms.alert(u"Auto Dimension could not run:\n\n" + traceback.format_exc())
