# -*- coding: utf-8 -*-
__title__ = "Quantity & Measures"
__version__ = "2.0.0"
__doc__ = """Modeless WPF tool to visualize, quantify, and estimate materials for Revit elements.
Features:
- Quantify: Aggregate Count, Length, Area, and Volume by Measurement or Category.
- Estimate: Calculate material requirements using category-aware presets.
- Visualize: Colorize, auto-color types, or isolate elements in the active view.
- Export: Export quantified data to CSV or copy values/summaries to clipboard."""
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


ENVVAR_KEY = "ODI_QUANTIFYMEASURE_WINDOW"


if __name__ == "__main__":
    try:
        if forms.activate_open_window(ENVVAR_KEY):
            pass
        else:
            from quantifymeasure.panel import QuantifyMeasurePanel

            window = QuantifyMeasurePanel()
            script.set_envvar(ENVVAR_KEY, window)
            events.handle("view-activated", "doc-closed")(window.on_revit_context_changed)
            if not HOST_APP.is_older_than(2023):
                events.handle("selection-changed")(window.on_revit_selection_changed)
            window.show(modal=False)
    except Exception:
        error_msg = traceback.format_exc()
        MessageBox.Show("Error initializing Quantify & Measure:\n\n" + error_msg, "Quantify & Measure Error")
