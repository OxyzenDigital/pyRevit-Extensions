# -*- coding: utf-8 -*-
"""Hide or show the ODI clearance zones in the active view (Shift+Click: in every plan and 3D view)."""

from pyrevit import EXEC_PARAMS, forms, revit
from pyrevit import DB

from odishared import clearance as CL

KINDS = (DB.ViewType.FloorPlan, DB.ViewType.CeilingPlan, DB.ViewType.EngineeringPlan, DB.ViewType.AreaPlan,
         DB.ViewType.ThreeD)


def main():
    doc, view = revit.doc, revit.active_view
    if not CL.zones(doc):
        forms.alert(u"There are no ODI clearance zones in this model.", title=u"Clearances")
        return
    views = [view]
    if EXEC_PARAMS.config_mode:
        views += [v for v in DB.FilteredElementCollector(doc).OfClass(DB.View)
                  if not v.IsTemplate and v.ViewType in KINDS and v.Id != view.Id]
    with revit.Transaction("Show / hide clearances"):
        shown = CL.set_shown(doc, views)
    if shown is None:
        forms.alert(u"This view does not show model elements. Open a plan or 3D view, or Shift+Click to switch "
                    u"them in every plan and 3D view.", title=u"Clearances")


main()
