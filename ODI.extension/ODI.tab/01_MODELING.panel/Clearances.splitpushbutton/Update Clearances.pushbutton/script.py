# -*- coding: utf-8 -*-
"""Bring the ODI clearance zones back beside the elements they belong to."""

from pyrevit import forms, revit

from odishared import clearance as CL


def main():
    doc = revit.doc
    if not CL.zones(doc):
        forms.alert(u"There are no ODI clearance zones in this model.", title=u"Clearances")
        return
    with revit.Transaction("Update clearances"):
        n = CL.refresh(doc)
    lines = [u"{0} moved to their element, {1} already in place.".format(n["moved"], n["ok"])]
    if n["kept"]:
        lines.append(u"{0} you had moved or resized: kept as they are.".format(n["kept"]))
    if n["free"]:
        lines.append(u"{0} without an element to follow: left alone.".format(n["free"]))
    if n["orphan"]:
        lines.append(u"{0} belong to a deleted element (Status: {1}).".format(n["orphan"], CL.ORPHAN))
    forms.alert(u"\n".join(lines), title=u"Clearances", warn_icon=False)


main()
