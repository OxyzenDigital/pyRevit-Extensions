# -*- coding: utf-8 -*-
__title__ = "Manage Sheets"
__version__ = "5.0"
__doc__ = """Modeless NCS / AIA Deterministic Sheet Alignment workbench grouped by Sheet Collection."""

import traceback
from pyrevit import forms, script
from pyrevit.revit import events
import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import MessageBox


ENVVAR_KEY = "ODI_MANAGESHEETS_WINDOW"


if __name__ == "__main__":
    try:
        if forms.activate_open_window(ENVVAR_KEY):
            pass
        else:
            from managesheets.panel import ManageSheetsPanel

            window = ManageSheetsPanel()
            script.set_envvar(ENVVAR_KEY, window)
            events.handle("view-activated", "doc-closed")(window.on_revit_context_changed)
            window.show(modal=False)
    except Exception:
        error_msg = traceback.format_exc()
        MessageBox.Show("Error initializing Manage Sheets:\n\n" + error_msg, "Manage Sheets Error")
