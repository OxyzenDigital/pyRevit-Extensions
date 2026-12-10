# -*- coding: utf-8 -*-
__title__ = "Manage Pipe Systems"
__version__ = "2.0.0"
__doc__ = """Modeless WPF tool to inspect, visualize, rename, split, and manage Revit pipe system networks.
Features:
- Analyze: Inspect Pipe Systems, Classifications, Networks/Islands, Fixture Units, Length, and Volume.
- Visualize: Multi-network cycled colorization, Dim Others, Isolate, and click-to-select in active view.
- Manage: Inline system rename, Disconnect & Gap to split islands, and Write to Parameter."""
__author__ = "ODI"
__context__ = "doc-project"

import traceback
from pyrevit import HOST_APP, forms, script
from pyrevit.revit import events
import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import MessageBox


ENVVAR_KEY = "ODI_MANAGEPIPESYSTEMS_WINDOW"


if __name__ == "__main__":
    try:
        if forms.activate_open_window(ENVVAR_KEY):
            pass
        else:
            from pipesystems.panel import ManagePipeSystemsPanel

            window = ManagePipeSystemsPanel()
            script.set_envvar(ENVVAR_KEY, window)
            events.handle("view-activated", "doc-closed")(window.on_revit_context_changed)
            if not HOST_APP.is_older_than(2023):
                events.handle("selection-changed")(window.on_revit_selection_changed)
            window.show(modal=False)
    except Exception:
        error_msg = traceback.format_exc()
        MessageBox.Show(
            "Error initializing Manage Pipe Systems:\n\n" + error_msg,
            "Manage Pipe Systems Error",
        )
