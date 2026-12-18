# -*- coding: utf-8 -*-
"""Offline checks of the ODI UI kit's pure-Python parts (odishared.ui.severity, odishared.ui.fmt, the words of
odishared.ui.working), and that every kit XAML file parses as XML. Run: python dev_tools/verify_ui.py
In IronPython (python dev_tools/ipy_tests.py ui) it also runs the working bar on a real window."""

import io
import os
import sys
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
LIB = os.path.join(HERE, "..", "ODI.extension", "lib")
sys.path.insert(0, LIB)

from odishared.ui import fmt, severity as S   # noqa: E402

fails = []


def check(name, got, want):
    if got != want:
        fails.append(u"{0}: got {1!r}, want {2!r}".format(name, got, want))


class C(object):
    def __init__(self, **kw):
        self.__dict__.update(kw)


# severity: every tool's own word maps to one of four
for w, want in (("fail", S.FAIL), ("Fix", S.FAIL), ("missing", S.FAIL), ("warning", S.WARN), ("partial", S.WARN),
                ("pass", S.OK), ("OK", S.OK), ("covered", S.OK), ("note", S.INFO), ("far", S.INFO),
                ("whatever", S.INFO), (True, S.OK), (False, S.FAIL), (None, S.INFO)):
    check("of(%r)" % (w,), S.of(w), want)
check("of(check.severity)", S.of(C(severity="warn", ok=False)), S.WARN)
check("of(check.ok False)", S.of(C(ok=False)), S.FAIL)
check("of(check.ok True)", S.of(C(ok=True)), S.OK)
checks = [C(severity="ok"), C(severity="fail"), C(severity="info"), C(severity="warn"), C(severity="fail")]
check("order", [S.of(c) for c in sorted(checks, key=S.rank)], ["fail", "fail", "warn", "ok", "info"])
check("headline", S.headline(checks), u"2 to fix. 1 to look at.")
check("headline met", S.headline([C(severity="ok")]), u"Every check is met.")
check("headline none", S.headline([]), u"Nothing to check yet.")
check("worst", S.worst(checks), S.FAIL)
check("marks", [S.mark(k) for k in S.ORDER], [u"✗", u"!", u"✓", u"i"])
check("hex", S.hex_("fail"), u"#B91C1C")
for k in S.ORDER:
    check("dark differs " + k, S.rgb(k, True) != S.rgb(k, False), True)

# lengths
for v, want in ((90.5, "7'-6 1/2\""), (12.0, "1'-0\""), (0.125, "0'-0 1/8\""), (-6.0, "-0'-6\"")):
    check("ft_in(%r)" % v, fmt.ft_in(v), want)
for t, want in (("7'-6\"", 90.0), ("7' 6\"", 90.0), ("88\"", 88.0), ("7.5'", 90.0)):
    check("parse(%r)" % t, fmt.parse(t), want)
check("round trip", fmt.parse(fmt.ft_in(37.375)), 37.375)


# working: the words (pure), then in IronPython the bar, the seconds and the bridge on a real window
from odishared.ui import working as WK   # noqa: E402
check("text short", WK.text(u"Laying out…", 1.4), u"Laying out…")
check("text secs", WK.text(u"Laying out… ", 3.7), u"Laying out…\u00a03\u00a0s")       # no break before the seconds
check("text none", WK.text(None, 0), u"Working…")
check("first_text", WK.first_text(u"the restroom"), u"Getting the restroom ready: the first time after Revit starts takes longer…")
check("first_use", WK.first_use("t"), True)
WK.ready("t")
check("ready", (WK.first_use("t"), WK.first_use("u")), (False, True))

if sys.platform == "cli":
    import clr
    for a in ("PresentationFramework", "PresentationCore", "WindowsBase"):
        clr.AddReference(a)
    from System import Action, TimeSpan, EventHandler
    from System.Threading import Thread, ThreadStart
    from System.Windows import Window, Visibility
    from System.Windows.Controls import Button, StackPanel, TextBlock
    from System.Windows.Threading import Dispatcher, DispatcherFrame, DispatcherTimer
    from odishared.ui import window as UW

    def pump(secs):
        f, t = DispatcherFrame(), DispatcherTimer()
        t.Interval = TimeSpan.FromSeconds(secs)

        def end(s, e):
            t.Stop()
            f.Continue = False
        t.Tick += EventHandler(end)
        t.Start()
        Dispatcher.PushFrame(f)

    def off_ui(fn):
        th = Thread(ThreadStart(fn))
        th.Start()
        th.Join()

    class Win(Window, UW.Bridge):
        pass
    win, sp, tb, btn = Win(), StackPanel(), TextBlock(), Button()
    sp.Children.Add(tb)
    sp.Children.Add(btn)
    win.Content = sp
    win.bridge(status=tb, busy_buttons=[btn])
    off_ui(lambda: win.work(u"Laying out…"))     # from a worker thread, as a tool lays out
    pump(0.3)
    check("no seconds at first", tb.Text, u"Laying out…")
    pump(3.0)                                         # the timer ticks each second; a busy machine may be late by one
    bar = sp.Children[1]
    check("bar placed under the status", (sp.Children.Count, type(bar).__name__), (3, "ProgressBar"))
    check("bar moves", (bar.Visibility == Visibility.Visible, bar.IsIndeterminate), (True, True))
    check("seconds shown: " + tb.Text, tb.Text in (u"Laying out…\u00a02\u00a0s", u"Laying out…\u00a03\u00a0s"), True)
    check("work leaves buttons", btn.IsEnabled, True)
    off_ui(lambda: win.say(u"Comparing layouts…"))
    pump(1.2)
    check("the tool's own words kept", tb.Text.startswith(u"Comparing layouts…\u00a0"), True)
    off_ui(lambda: win.idle())
    pump(0.2)
    check("idle: words without seconds", tb.Text, u"Comparing layouts…")
    check("idle: bar hidden", bar.Visibility == Visibility.Collapsed, True)
    win._set_busy(True, u"Placing…")
    check("busy: buttons off, bar on", (btn.IsEnabled, bar.Visibility == Visibility.Visible, tb.Text), (False, True, u"Placing…"))
    win._set_busy(False)
    win.say(u"Placed.")
    pump(1.3)
    check("done: buttons on, bar off, result kept", (btn.IsEnabled, bar.Visibility == Visibility.Collapsed, tb.Text),
          (True, True, u"Placed."))
    check("one bar only", sp.Children.Count, 3)

    # the tools' status bar: the line alone in a Border; and a line in a Grid cell
    from System.Windows.Controls import Border, Grid, RowDefinition, ProgressBar
    w2, bd, t2 = Win(), Border(), TextBlock()
    bd.Child = t2
    w2.Content = bd
    w2.bridge(status=t2)
    w2.work(u"Laying out…")
    check("in a Border: line and bar together in it",
          (type(bd.Child).__name__, bd.Child.Children.Count, bd.Child.Children[0] is t2,
           type(bd.Child.Children[1]).__name__), ("StackPanel", 2, True, "ProgressBar"))
    w2.idle()
    w3, g, t3, other = Win(), Grid(), TextBlock(), TextBlock()
    for _ in range(2):
        g.RowDefinitions.Add(RowDefinition())
    Grid.SetRow(t3, 1)
    g.Children.Add(other)
    g.Children.Add(t3)
    w3.Content = g
    w3.bridge(status=t3)
    w3.work(u"Laying out…")
    wrap = g.Children[1]
    check("in a Grid: in the same cell, the other left alone",
          (g.Children.Count, type(wrap).__name__, Grid.GetRow(wrap), wrap.Children[0] is t3, g.Children[0] is other),
          (2, "StackPanel", 1, True, True))
    w3.idle()

# XAML
ui = os.path.join(LIB, "odishared", "ui")
for f in os.listdir(ui):
    if f.endswith(".xaml"):
        try:
            ET.parse(os.path.join(ui, f))
        except Exception as ex:
            fails.append(u"{0}: {1}".format(f, ex))

if fails:
    print(u"\n".join(u"FAIL " + f for f in fails))
    sys.exit(1)
print("verify_ui: all checks pass")
