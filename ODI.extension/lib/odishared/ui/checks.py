# -*- coding: utf-8 -*-
"""The Checks list of every ODI window: what fails first, then what to look at, then a grey "Met, and for the
drawings" divider and what is met; each line a mark and the text in its severity's colour, the code reference on a
grey line under it. A click on a line calls on_pick(check): select and zoom to its items (odishared.ui.review).
(WPF / IronPython.)

A check is any object with .text (or .title), .severity (or .ok), and optionally .ref, .detail and .keys.

    checks.fill(win, win.pnlChecks, result.checks, on_pick=self._show_check)
    win.txtChecks.Text = severity.headline(result.checks)"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import FontWeights, TextWrapping, Thickness
from System.Windows.Controls import Border, StackPanel, TextBlock
from System.Windows.Input import Cursors

from odishared.ui import severity as S
from odishared.ui import theme

MET = u"Met, and for the drawings"


def _text(c):
    return u"{0}".format(getattr(c, "text", None) or getattr(c, "title", None) or c)


def line(win, c, on_pick=None):
    """One check as a Border holding its mark, text, detail and reference."""
    dark = theme.is_dark(win)
    sev = S.of(c)
    box = StackPanel()
    t = TextBlock()
    t.TextWrapping = TextWrapping.Wrap
    t.Text = u"{0}  {1}".format(S.mark(sev), _text(c))
    t.Foreground = theme.sev_brush(sev, dark)
    if sev == S.FAIL:
        t.FontWeight = FontWeights.SemiBold
    box.Children.Add(t)
    for extra in (getattr(c, "detail", None), getattr(c, "ref", None)):
        if extra:
            g = TextBlock()
            g.TextWrapping = TextWrapping.Wrap
            g.Text = u"{0}".format(extra)
            g.Margin = Thickness(16, 0, 0, 0)
            g.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")
            g.FontSize = 11
            box.Children.Add(g)
    b = Border()
    b.Padding = Thickness(2, 3, 2, 3)
    b.Child = box
    b.Tag = c
    if on_pick is not None and getattr(c, "keys", None):
        b.Cursor = Cursors.Hand
        b.ToolTip = u"Show it"
        b.MouseLeftButtonUp += lambda s, e: on_pick(c)
    return b


def ordered(checks):
    return sorted(checks or (), key=S.rank)


def fill(win, panel, checks, on_pick=None, met=True):
    """Fill a StackPanel (or anything with .Children) with the checks. met False: leave the met ones out."""
    panel.Children.Clear()
    divided = False
    for c in ordered(checks):
        sev = S.of(c)
        if sev in (S.OK, S.INFO) and not divided:
            if not met:
                break
            d = TextBlock()
            d.Text = MET
            d.Margin = Thickness(2, 8, 2, 2)
            d.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")
            panel.Children.Add(d)
            divided = True
        panel.Children.Add(line(win, c, on_pick))
    return S.headline(checks)
