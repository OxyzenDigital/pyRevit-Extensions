# -*- coding: utf-8 -*-
"""Shows that a tool is working: a moving bar under its status line, what it is doing, and the seconds so far.

    w = working.attach(win, win.txtStatus)           # once, on the window's thread
    w.start(u"Laying out…")                          # any thread; after 2 s: "Laying out… 3 s"
    w.start(working.first_text(u"the kitchen"))      # the first time since Revit started: says why it is slow
    w.stop()                                         # any thread; the status line is the caller's again

ui.window.Bridge does this for run_in_revit and anything sent through Bridge.work(text) / Bridge.idle().
While it works, text the tool puts in the status line itself becomes what it is doing.

first_use(key) / ready(key): whether the tool has worked once since Revit started (or pyRevit reloaded): its code is
loaded and compiled the first time, which can take several seconds. (IronPython; text() and first_text() are pure.)
"""

_READY = set()          # cleared with this module when pyRevit reloads, as the tools' compiled code is


def first_use(key):
    """True until ready(key): nothing of this tool has run since Revit started (or pyRevit reloaded)."""
    return key not in _READY


def ready(key):
    _READY.add(key)


def first_text(what):
    """What to say the first time: why this one is slower. (The seconds so far follow it; no estimate: it differs from
    one computer to the next.)"""
    return u"Getting {0} ready: the first time after Revit starts takes longer…".format(what)


def text(what, secs):
    """The status line while working: what it does, and the seconds once there are 2 or more."""
    what = (what or u"Working…").rstrip()
    return what if secs < 2 else u"{0}\u00a0{1}\u00a0s".format(what, int(secs))      # kept together on one line


class Working(object):
    """The bar and the seconds for one status line (a TextBlock). The bar goes right under it: the status line and the
    bar are put together in a StackPanel where the status line was (in a Border, a Panel or a ContentControl)."""

    def __init__(self, win, status):
        from System import TimeSpan, EventHandler
        from System.Windows import Thickness, Visibility
        from System.Windows.Controls import ProgressBar, TextBlock
        from System.Windows.Threading import DispatcherTimer
        self.win, self.st, self.what, self.wrote, self.on = win, status, None, None, False
        self._vis = Visibility
        bar = ProgressBar()
        bar.Height = 3
        bar.Margin = Thickness(0, 3, 0, 1)
        bar.BorderThickness = Thickness(0)
        bar.Minimum, bar.Maximum = 0, 1
        bar.SetResourceReference(ProgressBar.ForegroundProperty, "KitPrimary")
        bar.SetResourceReference(ProgressBar.BackgroundProperty, "KitRowLine")
        bar.Visibility = Visibility.Collapsed
        self.bar = bar if _under(status, bar) else None
        self._tb = TextBlock
        self.watch = None
        self.timer = DispatcherTimer()
        self.timer.Interval = TimeSpan.FromSeconds(1)
        self.timer.Tick += EventHandler(lambda s, e: self._tick())

    # -- any thread -------------------------------------------------------------------------------
    def start(self, what=None):
        self._ui(self._start, what)

    def stop(self):
        self._ui(self._stop)

    def _ui(self, fn, *args):
        d = getattr(self.win, "Dispatcher", None)
        if d is None or d.CheckAccess():
            fn(*args)
            return
        if getattr(d, "HasShutdownStarted", False):
            return
        from System import Action
        d.BeginInvoke(Action(lambda: fn(*args)))

    # -- the window's thread ----------------------------------------------------------------------
    def _start(self, what):
        from System.Diagnostics import Stopwatch
        if what is not None or not self.on:
            self.what = what if what is not None else (self.st.Text or None)
        if not self.on:
            self.watch = Stopwatch.StartNew()
            self.on = True
            if self.bar is not None:
                self.bar.IsIndeterminate = True
                self.bar.Visibility = self._vis.Visible
            self.timer.Start()
        self.st.SetResourceReference(self._tb.ForegroundProperty, "KitTextLight")
        self._write()

    def _stop(self):
        if not self.on:
            return
        self.on = False
        self.timer.Stop()
        if self.bar is not None:
            self.bar.IsIndeterminate = False
            self.bar.Visibility = self._vis.Collapsed
        if self.st.Text == self.wrote and self.what is not None:
            self.st.Text = self.what.rstrip()            # without the seconds; the caller says what came of it

    def _tick(self):
        if not self.on:
            return
        if self.st.Text != self.wrote:                    # the tool said something else meanwhile: that is what it does now
            self.what = self.st.Text
        self._write()

    def _write(self):
        secs = self.watch.Elapsed.TotalSeconds if self.watch is not None else 0
        self.wrote = text(self.what, secs)
        self.st.Text = self.wrote


def _under(status, bar):
    """Put bar right under status: both in a new StackPanel where status was. False where that cannot be done."""
    from System.Windows.Controls import ContentControl, DockPanel, Grid, Panel, StackPanel
    from System.Windows.Controls import Decorator
    parent = getattr(status, "Parent", None)
    if isinstance(parent, StackPanel):                     # already a column: the bar goes next
        parent.Children.Insert(parent.Children.IndexOf(status) + 1, bar)
        return True
    sp = StackPanel()
    sp.VerticalAlignment, sp.HorizontalAlignment = status.VerticalAlignment, status.HorizontalAlignment
    if isinstance(parent, Decorator) and parent.Child is status:
        parent.Child = None
        parent.Child = sp
    elif isinstance(parent, ContentControl) and parent.Content is status:
        parent.Content = None
        parent.Content = sp
    elif isinstance(parent, Panel):
        at = parent.Children.IndexOf(status)
        for p in (Grid.RowProperty, Grid.ColumnProperty, Grid.RowSpanProperty, Grid.ColumnSpanProperty,
                  DockPanel.DockProperty):           # where it was in the Grid or DockPanel
            sp.SetValue(p, status.GetValue(p))
        parent.Children.RemoveAt(at)
        parent.Children.Insert(at, sp)
    else:
        return False
    sp.Children.Add(status)
    sp.Children.Add(bar)
    return True


def attach(win, status):
    """The Working for this status line, made once."""
    w = getattr(status, "Tag", None)
    if isinstance(w, Working):
        return w
    w = Working(win, status)
    try:
        status.Tag = w
    except Exception:
        pass
    return w
