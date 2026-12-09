# -*- coding: utf-8 -*-
__title__ = "Pipe\nSleeves"
__version__ = "1.0.0"
__doc__ = """Models a sleeve round every pipe where it passes through a wall, roof, floor or ceiling.
Works on the selected pipes, or asks for the active view or the whole project when no pipe is selected."""
__author__ = "ODI"
__context__ = "doc-project"

from pyrevit import forms, revit

from Autodesk.Revit.DB import FilteredElementCollector, Transaction
from Autodesk.Revit.DB.Plumbing import Pipe

from odishared import sleeves

SELECTED = "Selected pipes ({0})"
VIEW = "Pipes in the active view"
PROJECT = "All pipes in the project"
REMOVE = "Remove sleeves"


def main():
    doc, uidoc = revit.doc, revit.uidoc
    picked = [e for e in (doc.GetElement(i) for i in uidoc.Selection.GetElementIds()) if isinstance(e, Pipe)]
    options = ([SELECTED.format(len(picked))] if picked else []) + [VIEW, PROJECT, REMOVE]
    choice = forms.CommandSwitchWindow.show(options, message="Pipe sleeves for:")
    if not choice:
        return
    remove = choice == REMOVE
    if choice == VIEW:
        pipes = list(FilteredElementCollector(doc, doc.ActiveView.Id).OfClass(Pipe))
    elif choice == PROJECT or (remove and not picked):
        pipes = list(FilteredElementCollector(doc).OfClass(Pipe))
    else:
        pipes = picked
    if not pipes:
        forms.alert("There are no pipes there.", title="Pipe Sleeves")
        return
    t = Transaction(doc, "Pipe Sleeves")
    t.Start()
    try:
        res = sleeves.refresh(doc, pipes, remove)
        t.Commit()
    except Exception:
        t.RollBack()
        raise
    forms.alert(sleeves.summary(res, remove), title="Pipe Sleeves", warn_icon=False)


if __name__ == "__main__":
    main()
