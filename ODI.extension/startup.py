# -*- coding: utf-8 -*-
"""Runs when pyRevit loads the ODI extension.

Clears out button folders the extension no longer has. Copying a new version over an old install adds the new folders
but keeps the old ones, so a renamed group (Site.stack -> Site.pulldown) loads twice: pyRevit then reports "Skipped
duplicate command ... Two bundle directories produced the same UniqueId", or shows a button twice. Only the exact
folders below are removed, only inside this extension, and the ribbon is clean from the next Revit start or reload.
When you rename or delete a button or group folder, add its old path here."""

import os
import shutil
import stat

HERE = os.path.dirname(os.path.abspath(__file__))

RETIRED = [
    "ODI.tab/00_ADMIN.panel/Grading_V2.pushbutton",
    "ODI.tab/00_ADMIN.panel/Grading_V2.pushbutton_",
    "ODI.tab/01_MODELING.panel/Coolers.stack",
    "ODI.tab/01_MODELING.panel/Coolers.pulldown/Resize Cooler Doors.pushbutton",
    "ODI.tab/01_MODELING.panel/MEP Systems.pulldown",
    "ODI.tab/01_MODELING.panel/Site.stack",
    "ODI.tab/03_DOCUMENTATION.panel/Auto Dimension.pushbutton",
    "ODI.tab/03_DOCUMENTATION.panel/Dimensions.pulldown/Clean Up Annotations.pushbutton",
    "ODI.tab/03_DOCUMENTATION.panel/Export.pulldown/Export Text Notes.pushbutton",
    "ODI.tab/03_DOCUMENTATION.panel/Imports.stack",
    "ODI.tab/03_DOCUMENTATION.panel/Manage Graphic Scales.pushbutton",
    "ODI.tab/03_DOCUMENTATION.panel/Manage.pulldown/Debug Viewport.pushbutton",
    "ODI.tab/Energy Analyze.panel",
    "ODI.tab/MEP.panel",
    "ODI.tab/Modelling.panel",
    "ODI.tab/Modify.panel",
    "ODI.tab/ToposolidTools.panel",
    "ODI.tab/Views.panel",
]


def _writable(func, path, _exc):
    os.chmod(path, stat.S_IWRITE)                        # a read-only file (zip extract, git object): clear it, retry
    func(path)


def clean(root=HERE):
    """Remove the retired folders under root. Returns ([removed], [could not remove])."""
    root = os.path.normpath(root)
    removed, failed = [], []
    for rel in RETIRED:
        path = os.path.normpath(os.path.join(root, rel))
        if not path.startswith(root + os.sep) or not os.path.isdir(path):
            continue
        try:
            shutil.rmtree(path, onerror=_writable)
            removed.append(rel)
        except Exception as ex:                          # a file held open, or a read-only install: try again next time
            failed.append(u"{0} ({1})".format(rel, ex))
    return removed, failed


if __name__ == "__main__" or "__revit__" in globals():
    try:
        _removed, _failed = clean()
        if _removed or _failed:
            from pyrevit import script
            log = script.get_logger()
            if _removed:
                log.warning(u"ODI: removed old button folders left by an earlier version: {0}. Reload pyRevit or "
                            u"restart Revit to clear the duplicate warnings.".format(u", ".join(_removed)))
            if _failed:
                log.warning(u"ODI: could not remove old button folders: {0}".format(u"; ".join(_failed)))
    except Exception:
        pass                                             # never stop the extension from loading
