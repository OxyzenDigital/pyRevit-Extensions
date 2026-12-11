# -*- coding: utf-8 -*-
"""Counter Space: one modeless window. Properties on the left (the store, the counter, the back bar, food and
drive-through, the floor, the model), the elevation and plan in the middle, the checks, schedule and numbers on the
right. Every change plans the space again; nothing is in the model until Place. Placing asks for the line of the wall
behind (odishared.placing) unless one was drawn. (Revit / IronPython.)"""

import json
import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

import System
from System.Windows import FontWeights, TextWrapping
from System.Windows.Controls import ListBoxItem, TextBlock
from System.Windows.Media import SolidColorBrush
from System.Windows.Media import Color as WColor

from Autodesk.Revit.DB import FilteredElementCollector, Line, Wall
from Autodesk.Revit.Exceptions import OperationCanceledException

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from counterspace import builder as B
from counterspace import catalog as C
from counterspace import layout as L
from counterspace import preview as PV
from counterspace import rules as R
from commkitchen import form as FM
from odishared import placing

ENVVAR_KEY = "ODI_COUNTER_SPACE_WINDOW"
SEV = {"fail": (185, 28, 28), "warn": (180, 83, 9), "ok": (21, 128, 61), "info": (55, 65, 81)}
ORDER = {"fail": 0, "warn": 1, "ok": 2, "info": 3}
MARK = {"fail": u"\u2717", "warn": u"!", "ok": u"\u2713", "info": u"i"}
GREY = (107, 114, 128)
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "pyRevit", "ODI_counter_space.json")
KEEP = ("length",)                        # of one wall, not of the next counter
SIZED = ("n_reg", "lottery_bins", "n_tobacco", "queue", "aisle")      # what the store's format sets


class ModelOpts(object):
    def __init__(self):
        self.clearances = True


def _brush(rgb):
    return SolidColorBrush(WColor.FromRgb(rgb[0], rgb[1], rgb[2]))


class CounterApp(forms.WPFWindow):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"), handle_esc=False,
                                 set_owner=True)
        self.resources_dir = resources_dir
        self._closing, self._busy = False, False
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self.cfg, self.opts = L.Config(), ModelOpts()
        self.base = None
        self.sp, self.checks = None, []
        self._load()
        self.view = PV.Preview(self.cvPlan)
        self._build_form()
        self.btnPick.Click += self._pick
        self.btnPlace.Click += self._place
        self.chkZones.Click += lambda s, e: self._draw()
        self.Closed += self._on_closed
        self._size()
        self.form.load()
        self.recompute()

    # -- settings -----------------------------------------------------------------------------------------------------
    def _load(self):
        try:
            with open(SETTINGS) as f:
                d = json.load(f)
            for k, v in d.get("cfg", {}).items():
                if hasattr(self.cfg, k) and k not in KEEP:
                    setattr(self.cfg, k, v)
            for k, v in d.get("opts", {}).items():
                if hasattr(self.opts, k):
                    setattr(self.opts, k, v)
        except Exception:
            pass

    def _save(self):
        try:
            with open(SETTINGS, "w") as f:
                json.dump({"cfg": dict((k, v) for k, v in self.cfg.__dict__.items() if k not in KEEP),
                           "opts": self.opts.__dict__}, f, indent=1)
        except Exception:
            pass

    # -- form ---------------------------------------------------------------------------------------------------------
    def _build_form(self):
        f = self.form = FM.Form(self, self.pnlForm, self._changed)

        def cfg():
            return self.cfg

        def opt():
            return self.opts
        f.cat("store", u"Store")
        f.num(cfg, "store_sf", u"Sales area (sq ft)", u"The floor customers walk, without the back room and the cooler",
              lo=200.0, hi=20000.0)
        f.check(cfg, "auto", u"Size the counter for this store",
                u"Registers, ticket dispensers, tobacco sections, the aisle and the floor in front follow the store's "
                u"format. Untick to set them yourself")
        f.info("format")

        f.cat("counter", u"Front counter")
        f.num(cfg, "n_reg", u"Registers", lo=1, hi=8, whole=True)
        f.num(cfg, "lottery_bins", u"Scratch ticket dispensers", u"0: no lottery at the counter. They stand 4 high",
              lo=0, hi=96, whole=True)
        f.combo(cfg, "base", u"Below the top", C.BASES, u"Registers and the food case always stand on closed cabinets")
        f.num(cfg, "counter_h", u"Top height (in)", u"Over 36 in the accessible portions are lowered to 36 in "
                                                    u"(ADA 904.4.1)", lo=30.0, hi=44.0)
        f.num(cfg, "counter_d", u"Depth (in)", u"30 in passes goods across without a stretch", lo=20.0, hi=42.0)
        f.combo(cfg, "top_mat", u"Top", C.TOPS)
        f.check(cfg, "gate", u"A gate for the staff")
        f.combo(cfg, "gate_end", u"Gate", C.GATE_ENDS, u"The other end is the closed end")
        f.combo(cfg, "closed_end", u"Closed end", C.ENDS)
        f.length(cfg, "length", u"Run there is", u"Blank: as long as it takes. Longer than needed: the rest is "
                                                 u"display space", blank=True)
        f.info("length")

        f.cat("back", u"Back bar")
        f.num(cfg, "n_tobacco", u"Tobacco sections, 4 ft", lo=0, hi=12, whole=True)
        f.num(cfg, "back_h", u"Shelving to (in)", u"72 in is reached without a step", lo=54.0, hi=108.0)
        f.num(cfg, "back_d", u"Base depth (in)", lo=18.0, hi=30.0)
        f.num(cfg, "upper_d", u"Shelving depth (in)", lo=10.0, hi=24.0)
        f.check(cfg, "safe", u"A drop safe behind the first register")

        f.cat("food", u"Food and drive-through")
        f.combo(cfg, "food", u"Food", C.FOODS, u"Food service adds a pickup counter and a hand sink")
        f.combo(cfg, "drive", u"Drive-through", C.DRIVES, u"At the closed end, or in the wall behind in place of 5 ft "
                                                           u"of back bar")
        f.num(cfg, "dt_sill", u"Window sill (in)", u"Above the store's floor; 36 to 42 in above the drive lane",
              lo=30.0, hi=48.0)

        f.cat("floor", u"Room to move")
        f.num(cfg, "aisle", u"Cashiers' aisle (in)", u"36 in for one, 48 in for two to pass", lo=24.0, hi=96.0)
        f.num(cfg, "queue", u"Clear in front (in)", u"36 in passes, 60 in turns a wheelchair, each 24 in more holds "
                                                    u"one more in line", lo=24.0, hi=192.0)

        f.cat("model", u"In the model")
        f.combo(cfg, "backing", u"Wall behind", C.BACKINGS)
        f.num(cfg, "ceiling_h", u"New wall height (in)", lo=90.0, hi=240.0)
        f.check(opt, "clearances", u"Draw the clearance zones")

    def _size(self):
        """With 'size for this store' ticked, the store's format sets the counts and the clearances."""
        if self.cfg.auto:
            s = L.sized(self.cfg)
            for k in SIZED:
                setattr(self.cfg, k, getattr(s, k))
        for k in SIZED:
            b = self.form.ctl.get(k)
            if b is not None:
                b.IsEnabled = not self.cfg.auto

    def _changed(self):
        self.form.store()
        self._size()
        self.form.load()
        self.recompute()

    # -- plan and show ------------------------------------------------------------------------------------------------
    def recompute(self):
        try:
            self.sp = L.plan(self.cfg)
            self.checks = R.check(self.sp)
        except Exception:
            self.sp, self.checks = None, []
            self.txtHeadline.Text = u"This cannot be laid out"
            self.txtChecks.Text = traceback.format_exc().splitlines()[-1]
            self.btnPlace.IsEnabled = False
            self.view.show(None)
            return
        self._render()

    def _draw(self):
        bad = set()
        for c in self.checks:
            if c.severity == "fail":
                bad |= set(c.keys)
        self.view.show(self.sp, bad, bool(self.chkZones.IsChecked))

    def _add(self, lb, text, rgb=None, bold=False, tip=None):
        tb = TextBlock()
        tb.Text = text
        tb.TextWrapping = TextWrapping.Wrap
        if rgb is not None:
            tb.Foreground = _brush(rgb)
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        it = ListBoxItem()
        it.Content = tb
        if tip:
            it.ToolTip = tip
        lb.Items.Add(it)

    def _render(self):
        sp, cs = self.sp, self.checks
        f = sp.fmt
        fails = [c for c in cs if c.severity == "fail"]
        warns = [c for c in cs if c.severity == "warn"]
        self.txtHeadline.Text = u"Counter space {0} long, {1} deep, {2} register(s): {3} store".format(
            C.fmt_ft_in(sp.L), C.fmt_ft_in(sp.cfg.yf), len(sp.of("pos")), f.name.lower())
        self.txtChecks.Text = (u"{0} to fix. ".format(len(fails)) if fails else u"Every check passes. ") + (
            u"{0} to look at.".format(len(warns)) if warns else u"")
        self.txtChecks.Foreground = _brush(SEV["fail"] if fails else SEV["warn"] if warns else SEV["ok"])
        self.form.say("format", u"{0} format, {1}: {2} register(s), {3} ticket dispensers, {4} tobacco section(s), "
                                u"aisle {5}, {6} clear in front".format(
                                    f.name, f.range_text, f.registers, f.bins, f.tobacco, C.fmt_ft_in(f.aisle),
                                    C.fmt_ft_in(f.queue)))
        self.form.say("length", u"The run is {0}: {1} of counter{2}".format(
            C.fmt_ft_in(sp.L), C.fmt_ft_in(sp.counter_len),
            u" and the gate" if sp.segs_of("gate") else u""))
        self.lbChecks.Items.Clear()
        group = None
        for c in sorted(cs, key=lambda c: ORDER[c.severity]):
            if c.severity in ("ok", "info") and group != "rest":
                group = "rest"
                self._add(self.lbChecks, u"Met, and for the drawings", GREY, True)
            self._add(self.lbChecks, u"{0}  {1}".format(MARK[c.severity], c.text), SEV[c.severity], tip=c.ref)
            self._add(self.lbChecks, u"      " + c.ref, GREY)
        self.lbItems.Items.Clear()
        for name, size, note in R.schedule(sp):
            self._add(self.lbItems, u"{0}   {1}".format(name, size), bold=bool(note))
            if note:
                self._add(self.lbItems, u"      " + note, GREY)
        self.txtCalcs.Text = R.report(sp) + (u"\n\n" + u"\n".join(sp.notes) if sp.notes else u"")
        self.btnPlace.IsEnabled = not self._busy
        self._draw()

    # -- Revit --------------------------------------------------------------------------------------------------------
    def run_in_revit(self, fn, done=None):
        def safe():
            r = None
            try:
                r = fn()
            except Exception:
                r = u"It failed: nothing was changed."
                forms.alert(u"Counter Space:\n\n" + traceback.format_exc())
            finally:
                if done is not None:
                    done(r)
        return bool(events.execute_in_revit_context(safe))

    def dispatch(self, fn):
        if self._closing:
            return
        try:
            if self.Dispatcher.CheckAccess():
                fn()
            else:
                self.Dispatcher.BeginInvoke(System.Action(fn))
        except Exception:
            pass

    def _done(self, status=u""):
        def go():
            self._busy = False
            self.btnPlace.IsEnabled = self.sp is not None
            self.btnPick.IsEnabled = True
            if status:
                self.statusLabel.Text = status
        self.dispatch(go)

    def _start(self, fn, text):
        if self._busy or self.sp is None:
            return
        self._busy = True
        self.btnPlace.IsEnabled = self.btnPick.IsEnabled = False
        self.statusLabel.Text = text
        if not self.run_in_revit(fn, self._done):
            self._done(u"Revit is busy: try again.")

    def _pick(self, s, e):
        self._start(self._pick_in_revit, u"Draw the line of the wall behind in Revit...")

    def _pick_in_revit(self):
        uidoc = HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            forms.alert(u"Open a floor plan to draw the line of the wall behind the counter.")
            return u"Open a floor plan first."
        try:
            b = placing.pick_base(uidoc, u"counter space", u"wall behind the back bar")
        except OperationCanceledException:
            return u"Nothing drawn."
        self.base = b
        host = wall_at(uidoc.Document, level, b)
        self.cfg.backing = "wall" if host is not None else "new"
        note = (u"Against the wall there." if host is not None else
                u"No wall on that line: a new one is drawn behind the back bar.")

        def go():
            self.form.load()
            self.recompute()
        self.dispatch(go)
        return note + u" Check the drawing, then Place."

    def _place(self, s, e):
        self._start(self._place_in_revit, u"Working in Revit...")

    def _place_in_revit(self):
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        level = getattr(uidoc.ActiveView, "GenLevel", None)
        if level is None:
            forms.alert(u"Open a floor plan to place the counter space.")
            return u"Not placed: open a floor plan."
        if self.base is None:
            r = self._pick_in_revit()
            if self.base is None:
                return r
            self.sp = L.plan(self.cfg)
            self.checks = R.check(self.sp)
        sp, checks = self.sp, self.checks
        self._save()
        bad = [c for c in checks if c.severity == "fail"]
        if bad and not forms.alert(u"{0} check(s) fail:\n\n{1}\n\nPlace it anyway?".format(
                len(bad), u"\n".join(c.text for c in bad[:6])), yes=True, no=True):
            return u"Not placed."
        origin, U, V = self.base.frame(sp.L * B.IN)
        self.base = None                                  # used: the next counter asks again
        with forms.ProgressBar(title=u"Counter space families ({value} of {max_value})") as pb:
            fams, failed = B.ensure_families(doc, HOST_APP.app, self.resources_dir, sp,
                                             lambda i, n, name: pb.update_progress(i + 1, n))
        res = B.build(doc, sp, origin, U, V, level, B.Options(clearances=self.opts.clearances), fams)
        forms.alert(u"\n\n".join(summary(sp, res, failed)), title=u"Counter Space")
        return u"Placed as unit {0}. Select Unit and Remove Unit know it by that name.".format(res["unit"])

    def _on_closed(self, s, e):
        self._closing = True
        self._save()
        try:
            if self._exec_id is not None and hasattr(events, "delayed_unregister_exec_handlers"):
                events.delayed_unregister_exec_handlers(self._exec_id)
            else:
                events.stop_events()
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass


def wall_at(doc, level, base):
    """The straight wall whose face the base line is on, or None."""
    o, d = base.origin, base.along
    best = None
    for w in FilteredElementCollector(doc).OfClass(Wall).WhereElementIsNotElementType():
        c = getattr(w.Location, "Curve", None)
        if not isinstance(c, Line):
            continue
        a, b = c.GetEndPoint(0), c.GetEndPoint(1)
        e = (b - a).Normalize()
        if abs(e.X * d.Y - e.Y * d.X) > 0.02:
            continue
        r = o - a
        off = abs(r.X * e.Y - r.Y * e.X)
        t = r.X * e.X + r.Y * e.Y
        if off <= w.Width / 2.0 + 2.0 * B.IN and -1.0 <= t <= c.Length + 1.0:
            try:
                base_z = doc.GetElement(w.LevelId).Elevation
            except Exception:
                base_z = level.Elevation
            if abs(base_z - level.Elevation) < 4.0 and (best is None or off < best[0]):
                best = (off, w)
    return best[1] if best else None


def summary(sp, res, failed):
    msg = [u"Counter space {0} placed: {1} pieces, unit {2}.".format(C.fmt_ft_in(sp.L), res["placed"], res["unit"])]
    if res.get("zones"):
        msg.append(u"{0} clearance zones (in the 'ODI Clearances' schedule).".format(res["zones"]))
    if failed:
        msg.append(u"Families not built:\n  " + u"\n  ".join(failed))
    if res["missing"]:
        msg.append(u"Not placed (family missing): " + u", ".join(sorted(set(res["missing"]))))
    if res["notes"]:
        msg.append(u"Notes:\n  " + u"\n  ".join(res["notes"][:20]))
    return msg


def launch(resources_dir):
    if forms.activate_open_window(ENVVAR_KEY):
        return script.get_envvar(ENVVAR_KEY)
    win = CounterApp(resources_dir)
    script.set_envvar(ENVVAR_KEY, win)
    win.show(modal=False)
    return win
