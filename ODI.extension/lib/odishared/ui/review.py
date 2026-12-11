# -*- coding: utf-8 -*-
"""The review layer, after Auto Dimension: every problem a tool finds is a marker at the item on the window's
preview ("sprite") and a line in the Checks list; clicking either selects the item in Revit and zooms the view to it,
so the architect walks the problems one by one. The preview never writes to the model.

    m = review.marker(win, sev, tip=u"Hand sink: 14 in from the cooktop, 24 in needed", on_click=lambda: ...)
    review.put(canvas, m, x, y)             # x, y: canvas coordinates of the item's centre
    review.show(uidoc, ids)                 # in Revit's context: select and zoom (Auto Dimension's sheet-aware
                                            # autodim.cleanup.zoom_to stays with that tool)
(WPF / IronPython.)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import FontWeights, HorizontalAlignment, VerticalAlignment
from System.Windows.Controls import Canvas, Grid, TextBlock
from System.Windows.Input import Cursors
from System.Windows.Shapes import Ellipse

from odishared.ui import severity as S
from odishared.ui import theme

SIZE = 16.0          # px: markers keep their size on screen whatever the zoom


def marker(win, sev, tip=None, on_click=None, size=SIZE):
    """A round marker in the severity's colour with its mark (✗ ! ✓ i) in white."""
    dark = theme.is_dark(win)
    g = Grid()
    g.Width = g.Height = size
    e = Ellipse()
    e.Fill = theme.sev_brush(sev, False)            # the strong light-theme colour reads on both backgrounds
    e.Stroke = theme.brush((255, 255, 255) if not dark else (20, 20, 20))
    e.StrokeThickness = 1.2
    g.Children.Add(e)
    t = TextBlock()
    t.Text = S.mark(sev)
    t.Foreground = theme.brush((255, 255, 255))
    t.FontWeight = FontWeights.Bold
    t.FontSize = size * 0.62
    t.HorizontalAlignment = HorizontalAlignment.Center
    t.VerticalAlignment = VerticalAlignment.Center
    g.Children.Add(t)
    if tip:
        g.ToolTip = tip
    if on_click is not None:
        g.Cursor = Cursors.Hand
        g.MouseLeftButtonUp += lambda s, a: on_click()
    return g


def put(canvas, m, x, y):
    """Centre the marker on (x, y) of the canvas, above everything drawn so far."""
    Canvas.SetLeft(m, x - m.Width / 2.0)
    Canvas.SetTop(m, y - m.Height / 2.0)
    Canvas.SetZIndex(m, 1000)
    canvas.Children.Add(m)
    return m


def show(uidoc, ids):
    """Select the elements and zoom the active view to them (Revit API context). False when none exist."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementId
    doc = uidoc.Document
    ok = List[ElementId]([i for i in ids if i is not None and doc.GetElement(i) is not None])
    if ok.Count == 0:
        return False
    uidoc.Selection.SetElementIds(ok)
    try:
        uidoc.ShowElements(ok)
    except Exception:
        pass
    return True
