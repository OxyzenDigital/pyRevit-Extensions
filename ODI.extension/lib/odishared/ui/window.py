# -*- coding: utf-8 -*-
"""What every modeless ODI tool window does the same way: one window per tool, work sent to Revit's API context,
results back on the window's thread, a busy state that disables the buttons that change the model. (IronPython.)

    def launch(resources):
        return window.launch("ODI_COFFEE_STATION_WINDOW", lambda: CoffeeWindow(resources))

    class CoffeeWindow(forms.WPFWindow, window.Bridge):
        def __init__(self, ...):
            ...
            self.bridge(status=self.txtStatus, busy_buttons=[self.btnPlace, self.btnLine])

        def place(self):
            self.run_in_revit(self._build, done=self._built, status=u"Placing...")

run_in_revit(fn, done, status): fn() runs in Revit (a transaction is the caller's); done(result, error) runs on
the window's thread. Only one job at a time: a second call while busy says so in the status line and is dropped.

work(text) / idle(): for the tool's own long steps (laying out on a thread): a moving bar under the status line,
what it does and the seconds so far (ui.working). run_in_revit shows it too. A tool's first step after Revit starts
says why it is slower: work(working.first_text(u"the kitchen")) while working.first_use(key)."""

import traceback


def launch(envvar, make):
    """Bring the tool's open window to the front, or make and show a new one (modeless). Returns the window."""
    from pyrevit import forms, script
    try:
        if forms.activate_open_window(envvar):
            return script.get_envvar(envvar)
    except Exception:
        pass
    win = make()
    script.set_envvar(envvar, win)
    win.show(modal=False)
    return win


class Bridge(object):
    """Mix into the window class (after forms.WPFWindow) and call self.bridge(...) in __init__."""

    def bridge(self, status=None, busy_buttons=()):
        self._st, self._busy_btns, self._busy = status, list(busy_buttons), False

    # -- status -----------------------------------------------------------------------------------
    def say(self, text, sev=None):
        """One line in the status bar; sev colours it (odishared.ui.severity)."""
        if getattr(self, "Dispatcher", None) is not None and not self.Dispatcher.CheckAccess():
            self.dispatch(self.say, text, sev)
            return
        st = getattr(self, "_st", None)
        if st is None:
            return
        st.Text = text or u""
        if sev is None:
            st.ClearValue(st.ForegroundProperty)
        else:
            from odishared.ui import theme
            st.Foreground = theme.sev_brush(sev, theme.is_dark(self))

    @property
    def busy(self):
        return getattr(self, "_busy", False)

    def _set_busy(self, on, text=None):
        if getattr(self, "Dispatcher", None) is not None and not self.Dispatcher.CheckAccess():
            self.dispatch(self._set_busy, on, text)
            return
        self._busy = on
        for b in getattr(self, "_busy_btns", ()):
            try:
                b.IsEnabled = not on
            except Exception:
                pass
        if text is not None:
            self.say(text)
        if on:
            self.work(text)
        else:
            self.idle()

    def work(self, text=None):
        """The moving bar and the seconds under the status line, with what the tool does (any thread)."""
        if getattr(self, "Dispatcher", None) is not None and not self.Dispatcher.CheckAccess():
            self.dispatch(self.work, text)
            return
        w = self._working()
        if w is not None:
            w.start(text)

    def idle(self):
        """The bar stops; the status line is the tool's again (any thread)."""
        if getattr(self, "Dispatcher", None) is not None and not self.Dispatcher.CheckAccess():
            self.dispatch(self.idle)
            return
        w = self._working()
        if w is not None:
            w.stop()

    def _working(self):
        st = getattr(self, "_st", None)
        if st is None:
            return None
        from odishared.ui import working
        w = getattr(st, "Tag", None)
        if isinstance(w, working.Working):
            return w
        try:
            return working.attach(self, st)
        except Exception:
            return None

    # -- threads ----------------------------------------------------------------------------------
    def dispatch(self, fn, *args):
        """Run fn(*args) on the window's thread (from Revit's context or a worker thread)."""
        disp = getattr(self, "Dispatcher", None)
        if disp is None or disp.CheckAccess():
            fn(*args)
            return
        if getattr(disp, "HasShutdownStarted", False) or getattr(disp, "HasShutdownFinished", False):
            return
        try:
            from System import Action
            from System.Windows.Threading import DispatcherPriority
            disp.BeginInvoke(DispatcherPriority.Normal, Action(lambda: fn(*args)))
        except Exception:
            pass

    def run_in_revit(self, fn, done=None, status=None):
        """fn() in Revit's API context; done(result, error_text) back on the window's thread."""
        if self.busy:
            self.say(u"Revit is still busy with the last step.", "warn")
            return False
        from pyrevit.revit import events
        self._set_busy(True, status)

        def job():
            res, err = None, None
            try:
                res = fn()
            except Exception as ex:
                err = u"{0}".format(ex) or traceback.format_exc()
            self.dispatch(self._finish, done, res, err)
        events.execute_in_revit_context(job)
        return True

    def _finish(self, done, res, err):
        self._set_busy(False)
        if done is not None:
            done(res, err)
        elif err:
            self.say(err, "fail")
