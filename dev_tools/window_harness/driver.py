# -*- coding: utf-8 -*-
"""Opens one tool's window in one theme, works it and takes the pictures. Runs inside host.ps1 (IronPython 2.7), which
gives JOB, the path of window_harness.py's job file. Each finding is a line "ok" or "FAIL"; "DONE" when it got to
the end."""

import imp
import io
import json
import os
import time
import traceback
import __builtin__

import clr
for a in ("PresentationCore", "PresentationFramework", "WindowsBase", "System.Xaml"):
    clr.AddReference(a)
from System import Action, AppDomain, Console, UnhandledExceptionEventHandler
from System.Diagnostics import Process
from System.IO import FileMode, FileStream
from System.Windows import LogicalTreeHelper, Rect, RoutedEventArgs, WindowStartupLocation
from System.Windows.Controls import TextBlock
from System.Windows.Controls.Primitives import ButtonBase
from System.Windows.Media import DrawingVisual, PixelFormats, VisualTreeHelper
from System.Windows.Media.Imaging import BitmapFrame, PngBitmapEncoder, RenderTargetBitmap
from System.Windows.Threading import Dispatcher, DispatcherFrame, DispatcherPriority

import standins

with io.open(JOB, encoding="utf-8") as _f:
    job = json.load(_f)
TMP = os.path.abspath(job["tmp"]).lower()
FAILED = []


def say(text):
    Console.Out.WriteLine(u"{0}".format(text))
    Console.Out.Flush()


def guard_files():
    """The tool may read anything, and write only in the temporary folder."""
    def wrap(real):
        def opened(name, mode="r", *a, **k):
            if any(c in mode for c in "wa+") and not os.path.abspath(name).lower().startswith(TMP):
                raise IOError(u"window_harness: not written: {0}".format(name))
            return real(name, mode, *a, **k)
        return opened
    __builtin__.open = wrap(__builtin__.open)
    io.open = wrap(io.open)


class Harness(object):
    """What a case gets beside the window."""

    def __init__(self, win):
        self.win, self.seen = win, set()

    def check(self, ok, text):
        say((u"ok    " if ok else u"FAIL  ") + text)
        if not ok:
            FAILED.append(text)

    def pump(self, seconds):
        """Let the window work."""
        t0 = time.time()
        while time.time() - t0 < seconds:
            f = DispatcherFrame()
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle,
                                                     Action(lambda: setattr(f, "Continue", False)))
            Dispatcher.PushFrame(f)
            time.sleep(0.01)

    def settle(self, what=u"the window"):
        """Until this process is idle: a tool plans on background threads, some of them one after the other."""
        me, t0, quiet = Process.GetCurrentProcess(), time.time(), 0
        self.pump(0.5)
        while time.time() - t0 < job["timeout"]:
            me.Refresh()
            c0 = me.TotalProcessorTime.TotalSeconds
            self.pump(0.5)
            me.Refresh()
            quiet = quiet + 1 if me.TotalProcessorTime.TotalSeconds - c0 < 0.12 else 0
            if quiet >= 3:
                return True
        self.check(False, u"{0} is still working after {1} s".format(what, job["timeout"]))
        return False

    def click(self, button):
        """A click on an enabled button, and the wait for what follows."""
        if not button.IsEnabled:
            self.check(False, u"{0} is disabled".format(button.Name))
            return
        button.RaiseEvent(RoutedEventArgs(ButtonBase.ClickEvent))
        self.settle(button.Name)

    def texts(self):
        """Every text in the window, tooltips too."""
        out, todo, seen = [], [self.win], set()
        while todo:
            x = todo.pop()
            if id(x) in seen:
                continue
            seen.add(id(x))
            if isinstance(x, TextBlock):
                out.append(x.Text)
            tip = getattr(x, "ToolTip", None)
            if tip is not None:
                out.append(u"{0}".format(tip))
            try:
                todo += [c for c in LogicalTreeHelper.GetChildren(x)]
            except Exception:
                pass
            try:
                todo += [VisualTreeHelper.GetChild(x, k) for k in range(VisualTreeHelper.GetChildrenCount(x))]
            except Exception:
                pass
        return [t for t in out if t]

    def errors(self, where):
        """What went wrong since the last look."""
        for e in standins.errors:
            self.check(False, u"{0}: {1}".format(where, e))
        del standins.errors[:]
        for t in self.texts():
            if "Traceback (most recent call last)" in t and t not in self.seen:
                self.seen.add(t)                         # each error once
                self.check(False, u"{0}: the window shows an error\n{1}".format(where, t.strip()))

    def size(self, w, h):
        self.win.Width, self.win.Height = w, h
        self.pump(0.5)

    def shot(self, name):
        win = self.win
        w, h = int(win.ActualWidth), int(win.ActualHeight)
        b = RenderTargetBitmap(w, h, 96, 96, PixelFormats.Pbgra32)
        dv = DrawingVisual()
        dc = dv.RenderOpen()
        dc.DrawRectangle(win.Background, None, Rect(0, 0, w, h))
        dc.Close()
        b.Render(dv)
        b.Render(win.Content)
        enc = PngBitmapEncoder()
        enc.Frames.Add(BitmapFrame.Create(b))
        path = os.path.join(job["out"], u"{0}-{1}-{2}-{3}x{4}.png".format(job["package"], name, job["theme"], w, h))
        fs = FileStream(path, FileMode.Create)
        enc.Save(fs)
        fs.Close()
        say(u"      " + path)

    def shots(self, name):
        sizes = [tuple(int(x) for x in s.split("x")) for s in job["sizes"]]
        for w, h in sizes:
            self.size(w, h)
            self.shot(name)
        self.size(*sizes[0])


def main():
    standins.install(job["theme"] == "dark")
    guard_files()
    Dispatcher.CurrentDispatcher.UnhandledException += uncaught
    AppDomain.CurrentDomain.UnhandledException += UnhandledExceptionEventHandler(crashed)

    app = __import__(job["package"] + ".app", fromlist=["app"])
    cls = getattr(app, job["cls"])
    made = []

    def off_screen(self, *a, **k):
        made.append(self)
        self.WindowStartupLocation = WindowStartupLocation.Manual
        self.Left, self.Top, self.ShowActivated, self.ShowInTaskbar = -20000, 0, False, False
        self.Show()
    cls.show = off_screen
    app.launch(os.path.join(job["tmp"], "resources"))
    win = made[0] if made else None
    h = Harness(win)
    h.check(isinstance(win, cls), u"{0} opens".format(job["cls"]))
    if win is None:
        return
    case = None
    path = os.path.join(job["parts"], "cases", job["package"] + ".py")
    if os.path.isfile(path):
        case = imp.load_source("case_" + job["package"], path)
    if getattr(win, "tabCreate", None) is not None:
        win.tabs.SelectedItem = win.tabCreate
    h.settle(u"Create")
    h.errors(u"Create")
    h.shots(u"create")
    if case is not None and hasattr(case, "create"):
        case.create(win, h)
        h.errors(u"Create, worked")
    if getattr(win, "tabCheck", None) is not None:
        win.tabs.SelectedItem = win.tabCheck
        h.settle(u"Check")
        h.errors(u"Check")
        if case is not None and hasattr(case, "check"):
            case.check(win, h)
            h.settle(u"Check, filled")
            h.errors(u"Check, filled")
        h.shots(u"check")
    say(u"DONE  {0} to fix".format(len(FAILED)) if FAILED else u"DONE")


def uncaught(s, e):
    """An error in an event handler of the window."""
    e.Handled = True
    standins.errors.append(u"on the window's thread: {0}".format(clr_text(e.Exception)))


def crashed(s, e):
    say(u"FAIL  on a background thread: {0}".format(clr_text(e.ExceptionObject)))


def clr_text(ex):
    return u"{0}: {1}".format(type(ex).__name__, getattr(ex, "Message", ex))


try:
    main()
except Exception:
    say(u"FAIL  " + traceback.format_exc())
