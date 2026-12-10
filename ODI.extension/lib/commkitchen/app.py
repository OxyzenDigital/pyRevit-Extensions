# -*- coding: utf-8 -*-
"""Commercial Kitchen: one modeless window with two tabs, like ADA Restroom.

  Check room  the kitchen room you select, read straight from the model: equipment, devices, pipes, ducts and what is
              missing. Move, add or delete equipment in Revit and it is read again; the hood, the devices and the MEP
              are planned again around it (replan.py) and listed. Nothing changes in the model until Update model.
  Create new  the layout engine for a new kitchen (createtab.py).

Both ribbon buttons open this window. A selected kitchen opens Check room; a selected empty room opens Create new laid
out in it. The model is the only state of the Check tab, with the design settings stored on the Room (store.py).
Reading and building run in Revit's API context, checks and planning on a background thread. (Revit / IronPython.)"""

import copy
import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

import System
from System.Collections.Generic import List
from System.Threading import Thread, ThreadStart
from System.Windows import FontWeights, TextWrapping, Visibility
from System.Windows.Controls import ListBoxItem, TextBlock

from Autodesk.Revit.DB import ElementId, FamilyInstance, MEPCurve, Wall

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from commkitchen import builder as B
from commkitchen import catalog as C
from commkitchen import choices as CH
from commkitchen import createtab as CT
from commkitchen import elec as E
from commkitchen import form as FM
from commkitchen import layout as L
from commkitchen import planview as PV
from commkitchen import reader as RD
from commkitchen import replan as RPL
from commkitchen import report as RP
from commkitchen import rules as R
from commkitchen import sprites as S
from commkitchen import store as ST

ENVVAR_KEY = "ODI_COMMERCIAL_KITCHEN_WINDOW"
SEV = {"fail": (185, 28, 28), "warn": (180, 83, 9), "ok": (21, 128, 61), "info": (55, 65, 81)}
ORDER = {"fail": 0, "warn": 1, "ok": 2, "info": 3}
GREY = (107, 114, 128)
MOUNTS = {C.FLOOR: u"on the floor", C.WALL: u"on the wall", C.WALLHIGH: u"on the wall", C.HOOD: u"over the cook line",
          C.CEILING: u"in the ceiling", C.INFLOOR: u"in the floor", C.UNDER: u"under the counter", C.ROOF: u"on the roof",
          C.BURIED: u"buried outside", C.EXTERIOR: u"outside the kitchen", C.ATTACH: u"on the wall"}
VERB = {u"add": ((6, 120, 172), u"+ "), u"remove": ((185, 28, 28), u"− "), u"resize": ((180, 83, 9), u"↔ "),
        u"replace": ((180, 83, 9), u"↻ ")}


def clone(sc):
    """The scene with its own items: replan() may change them while the window shows the read ones."""
    out = []
    for i in sc.insts:
        j = copy.copy(i)
        j.guards, j.serves = list(i.guards), list(i.serves or [])
        out.append(j)
    r = S.Scene(sc.cfg, sc.W, sc.D, sc.door, out)
    r.t_wall = getattr(sc, "t_wall", 6.0)
    return r


class UpdateOpts(object):
    def __init__(self):
        self.panel, self.duct, self.circuits, self.clearances, self.group = 0, True, True, False, False


class KitchenApp(forms.WPFWindow):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"),
                                 handle_esc=False, set_owner=True)
        self._closing = False
        self._pending = False
        self._busy = False
        self._filling = False
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self.resources_dir = resources_dir
        try:
            from commkitchen import prepare as PF
            PF.apply(resources_dir)                     # plan with the real size of your prepared families
        except Exception:
            pass
        self.rr, self.room_id, self.after, self.ck_checks = None, None, None, []
        self.watch = set()
        self.ck_cfg, self.ck_opts = L.Config(), UpdateOpts()
        self.doc_key = self._doc_key(HOST_APP.doc)
        self.selected_id, self.sel_inst = None, None
        self._gen = 0

        PV.refresh_view(HOST_APP.doc)          # plans are drawn as this view shows the model
        self.plan = PV.PlanCanvas(self.cvCheck, self._plan_clicked)
        self.btnRefresh.Click += lambda s, e: self.request_refresh()
        self.btnCkFit.Click += lambda s, e: self.plan.zoom_fit()
        self.btnCkZoomIn.Click += lambda s, e: self.plan.zoom_by(1.25)
        self.btnCkZoomOut.Click += lambda s, e: self.plan.zoom_by(0.8)
        self.rbNow.Click += lambda s, e: self.draw()
        self.rbAfter.Click += lambda s, e: self.draw()
        self.chkCkMep.Click += lambda s, e: self.draw()
        self.chkCkTop.Click += lambda s, e: self.draw()
        self.btnUpdate.Click += self._update
        self.btnSuggest.Click += lambda s, e: self._job(self._suggest)
        self.btnBring.Click += lambda s, e: self._job(self._bring)
        self.btnClear.Click += lambda s, e: self._job(self._clear)
        self.chkAddMissing.Click += self._design_changed
        self.chkCkHard.Click += self._hard_changed
        for lb in (self.lbCkChecks, self.lbCkItems, self.lbUnknown, self.lbMissing):
            lb.SelectionChanged += self._list_picked
        self.tabs.SelectionChanged += self._tab_changed
        self.Closed += self._on_closed

        self.create = CT.CreateTab(self, HOST_APP.doc, resources_dir)
        self._build_form()

    def _build_form(self):
        f = self.ckform = FM.Form(self, self.pnlCkForm, self._design_changed)

        def cfg():
            return self.ck_cfg

        def opt():
            return self.ck_opts
        f.cat("design", u"Design settings of this kitchen", False)
        f.combo(opt, "panel", u"Panel", self.create.panel_pairs(), u"New circuits go on this panel")
        f.combo(cfg, "service", u"Service", CT.SERVICES)
        f.combo(cfg, "gas_route", u"Gas main", CT.GAS_ROUTES)
        f.combo(cfg, "hood_len", u"Hood length", CT.HOODS, get=lambda v: v or 0.0, put=lambda k: k or None)
        f.num(cfg, "aisle", u"Work aisle (in)", lo=36.0, hi=96.0)
        f.num(cfg, "handsink_dist", u"Hand sink reach (ft)", k=12.0, lo=60.0)
        f.num(cfg, "splash_trigger", u"Splash guard within (in)", lo=0.0)
        f.length(cfg, "ceiling_h", u"Ceiling height", default=120.0)
        f.length(cfg, "roof_h", u"Roof deck height", u"Blank: 6 ft above the ceiling", blank=True)
        f.compass(cfg, "flow_world")
        f.combo(cfg, "sewer_wall", u"On Auto, the sewer leaves through", CT.SEWERS)
        f.check(cfg, "ss_finish", u"Stainless wall at the hood")
        f.check(cfg, "tile_floor", u"Quarry tile floor")
        f.cat("upd", u"Update model draws", False)
        f.check(opt, "duct", u"Pipes, gas and ducts again around the equipment")
        f.check(opt, "circuits", u"Power circuits")
        f.check(opt, "clearances", u"Clearance zones")

    # -- routing --------------------------------------------------------------------------------------
    def route(self, mode="create", first=False):
        """Open the tab that fits the selection (Revit API context)."""
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        room = None
        try:
            room = RD.selected_room(doc, uidoc)
        except Exception:
            room = None
        if room is None:
            self.tabs.SelectedItem = self.tabCheck if mode == "check" else (
                self.tabCreate if first else self.tabs.SelectedItem)
            if first:
                self.create.recompute()
            return
        self.load(room)
        empty = self.rr is None or not any([f.inside for f in self.rr.found])
        use = empty and mode != "check"
        self.create.set_room(self._room_info(doc, room), use)
        if first and not use:
            self.create.recompute()
        self.tabs.SelectedItem = self.tabCreate if use else self.tabCheck

    def _room_info(self, doc, room):
        try:
            fr, W, D = RD._frame(room, doc.GetElement(room.LevelId))
            frames, t, ell, dd = [], 6.0, [], []
            doors = RD.doors_of(doc, room)
            for q in range(4):
                f2, w, d = RD._turn(fr, W, D, q)
                e = RD.ell_of(room, f2, w, d)
                ws = L.walls(RD.with_ell(L.Config(), e or None), w, d)
                sd, t = RD.sides(doc, room, f2, w, d, ws)
                x = RD.door_at(doc, doors[0], f2, w, d, room, ws) if doors else None
                dd.append(x and (x.wall + "", x.along, x.leaf / x.leaves, x.leaves, x.swing, x.hinge))
                frames.append((f2, w, d, sd))
                ell.append(e)
            return {"name": RD.room_name(room), "frames": frames, "ell": ell, "doors": dd, "t_wall": t, "id": B.eid_val(room.Id)}
        except Exception:
            return None

    def run_in_revit(self, fn, done=None):
        """Run fn in Revit's API context; done(text fn returned, or what went wrong). False: not queued."""
        def safe():
            r = None
            try:
                r = fn()
            except Exception:
                r = u"It failed: nothing was changed."
                forms.alert(u"Commercial Kitchen:\n\n" + traceback.format_exc())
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

    @staticmethod
    def _doc_key(doc):
        return (doc.Title, doc.PathName) if doc is not None else None

    # -- reading (Revit API context) ------------------------------------------------------------------
    def load(self, room):
        doc = HOST_APP.doc
        rid = B.eid_val(room.Id)
        if rid != self.room_id or self._doc_key(doc) != self.doc_key:
            self._load_design(room)
        try:
            rr = RD.read_room(doc, room, self.ck_cfg)
        except Exception:
            err = traceback.format_exc().strip().split("\n")[-1]
            self.rr, self.room_id = None, None
            self.dispatch(lambda: self._status(u"Could not read the room: " + err))
            return
        self.rr, self.room_id, self.doc_key = rr, rid, self._doc_key(doc)
        self.watch = set([f.elem_id for f in rr.found + rr.unknown] + [rid, rr.door_id] + list(rr.walls))
        self._gen += 1
        gen = self._gen
        self.after, self.ck_checks = None, []
        self.dispatch(self.render_read)
        th = Thread(ThreadStart(lambda: self._think(gen, rr)))
        th.IsBackground = True
        th.Start()

    def _load_design(self, room):
        """The settings this kitchen was built with; for another kitchen, those of the Create tab."""
        st = ST.load(room)
        self.ck_opts = UpdateOpts()
        if st and st.get("config"):
            self.ck_cfg = L.Config.from_dict(st["config"])
            self.ck_opts.panel = st.get("panel") or 0
            self.ck_opts.group = bool(st.get("group"))
        else:
            self.ck_cfg = L.Config.from_dict(self.create.cfg.to_dict())
            self.ck_cfg.sides = {}
            self.ck_opts.panel = self.create.opts.panel
        self.ck_cfg.W = self.ck_cfg.D = None

        def go():
            self.ckform.load()
            self.chkAddMissing.IsChecked = bool(self.ck_cfg.add_missing)
        self.dispatch(go)

    def _think(self, gen, rr):
        """Off the UI thread: the checks of the kitchen as built, then the plan of what follows from it."""
        def post(fn, *a):
            def go():
                if gen == self._gen and not self._closing:
                    try:
                        fn(*a)
                    except Exception:
                        self.txtNote.Text = traceback.format_exc()
            self.Dispatcher.BeginInvoke(System.Action(go))
        try:
            rr.scene.cfg._stop = lambda: gen != self._gen or self._closing
            fr = rr.frame                              # where it stands: the sewer follows the way the waste water goes
            rr.scene.cfg.sewer_frame = ((fr.U.X, fr.U.Y), (fr.V.X, fr.V.Y)) if fr is not None else None
            src = clone(rr.scene)
            src.cfg.sewer_frame = rr.scene.cfg.sewer_frame
            src.cfg._stop = rr.scene.cfg._stop
            checks = R.run(rr.scene)
            post(self.render_checks, checks, RP.calc_text(rr.scene.cfg, rr.scene))
            if gen != self._gen:
                return
            if not any([i.solid for i in src.insts]):
                post(self.render_after, None, [], u"")
                return
            r = RPL.replan(src)
            if gen != self._gen:
                return
            ch = R.run(r)
            post(self.render_after, r, ch, u"")
        except Exception:
            post(self.render_after, None, [], traceback.format_exc())

    def request_refresh(self):
        if self._closing or self._pending or self.room_id is None:
            return
        self._pending = True
        if not events.execute_in_revit_context(self._refresh_now):
            self._pending = False

    def _refresh_now(self):
        self._pending = False
        doc = HOST_APP.doc
        if self._closing or doc is None or self._doc_key(doc) != self.doc_key or self.room_id is None:
            return
        room = doc.GetElement(B.eid(self.room_id))
        if room is None or not room.IsValidObject:
            self.rr, self.room_id = None, None
            self.dispatch(lambda: self._status(u"The room was deleted. Select another room."))
            return
        self.load(room)

    # -- Revit events (API context) -------------------------------------------------------------------
    def on_doc_changed(self, sender, args):
        if self._closing or self.rr is None or self._busy:
            return
        try:
            doc = args.GetDocument()
            if self._doc_key(doc) != self.doc_key:
                return
            for coll in (args.GetModifiedElementIds(), args.GetDeletedElementIds()):
                for i in coll:
                    if B.eid_val(i) in self.watch:
                        self.request_refresh()
                        return
            for i in args.GetAddedElementIds():
                if isinstance(doc.GetElement(i), (FamilyInstance, MEPCurve, Wall)):
                    self.request_refresh()
                    return
        except Exception:
            pass

    def on_selection_changed(self, sender, args):
        if self._closing or self._busy:
            return
        try:
            doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
            if doc is None or uidoc is None or self.tabs.SelectedItem is not self.tabCheck:
                return
            ids = list(uidoc.Selection.GetElementIds())
            if not ids:
                return
            one = B.eid_val(ids[0])
            room = RD.selected_room(doc, uidoc) if self.chkFollow.IsChecked else None
            if room is not None and (B.eid_val(room.Id) != self.room_id or self._doc_key(doc) != self.doc_key):
                self.selected_id = one
                self.load(room)
                self.create.set_room(self._room_info(doc, room))
            elif one != self.selected_id and one in self.watch:
                self.selected_id = one
                self.dispatch(self.show_selected)
        except Exception:
            pass

    def on_context_changed(self, sender, args):
        if self._closing:
            return
        try:
            doc = HOST_APP.doc
            if doc is not None and PV.refresh_view(doc):       # another view, turned differently
                self.dispatch(self._view_turned)
            if doc is None or self._doc_key(doc) != self.doc_key:
                self._gen += 1
                self.rr, self.room_id, self.after, self.doc_key = None, None, None, self._doc_key(doc)
                self.dispatch(lambda: self._status(u"Select the kitchen room, or anything standing in it."))
        except Exception:
            pass

    def _view_turned(self):
        self.ckform.load()
        self.create.view_changed()
        self.draw()

    def _tab_changed(self, s, e):
        if e.OriginalSource is self.tabs and self.tabs.SelectedItem is self.tabCreate and self.create.sc is None and \
                not self.create._worker:
            self.create.recompute()

    def _on_closed(self, s, e):
        self._closing = True
        self._gen += 1
        self.create._gen += 1
        self.create.save_settings()
        try:
            self.create.timer.Stop()
        except Exception:
            pass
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

    # -- display ----------------------------------------------------------------------------------------
    def line(self, text, rgb=None, tag=None, bold=False):
        tb = TextBlock()
        tb.Text = text
        tb.TextWrapping = TextWrapping.Wrap
        tb.MaxWidth = 330
        tb.Foreground = PV.brush(rgb or (30, 30, 30))
        tb.Tag = tag
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        return tb

    def add(self, lb, text, rgb=None, tag=None, bold=False):
        it = ListBoxItem()
        it.Content = self.line(text, rgb, None, bold)
        it.Tag = tag
        lb.Items.Add(it)

    def fill_checks(self, lb, checks, only=None):
        lb.Items.Clear()
        for c in sorted(checks, key=lambda c: ORDER.get(c.severity, 4)):
            if only is None or only in c.keys:
                self.add(lb, c.Display, SEV.get(c.severity), c, c.severity == "fail")

    def fill_circuits(self, lb, sc):
        lb.Items.Clear()
        cs = getattr(sc, "circuits", None) or []
        if not cs:
            self.add(lb, u"No powered equipment.", GREY)
            return
        pl = E.panel_load(sc.cfg, cs)
        self.add(lb, u"{0} circuits, {1} spaces  ·  {2:.1f} kVA demand  ·  {3} A main".format(
            len(cs), pl["spaces"], pl["demand"] / 1000.0, pl["main"]), None, None, True)
        for c in cs:
            self.add(lb, u"{0}  {1}\n{2}, {3:,.0f} VA, {4:.1f} A, {5} A breaker  ·  {6}".format(
                c.number, c.label, c.volt_text, c.va, c.amps, c.breaker, c.note), None, getattr(c, "item", None))

    def describe(self, it, sc, checks, name, kind, lb):
        """The selection panel of either tab."""
        lb.Items.Clear()
        if it is None:
            name.Text, kind.Text = u"Click an item in the plan", u""
            return
        name.Text = it.label or it.eq.Label
        t = [u"{0} x {1}, {2}".format(C.fmt_ft_in(it.w), C.fmt_ft_in(it.d), MOUNTS.get(it.eq.mount, it.eq.mount))]
        if it.eq.mount in (C.FLOOR, C.WALL, C.WALLHIGH, C.HOOD):
            t[0] += u", {0} side".format(u"hood" if it.wall == "back" else it.wall)
        if it.eq.gas:
            t.append(u"Gas {0:,.0f} Btu/h: own regulator and shutoff".format(it.eq.gas))
        c = next((c for c in (getattr(sc, "circuits", None) or []) if getattr(c, "item", None) is it or it in c.members), None)
        if c is not None:
            t.append(u"Circuit {0}: {1}, {2:,.0f} VA, {3} A breaker\n{4}".format(c.number, c.volt_text, c.va, c.breaker, c.note))
        for z in it.zdefs:
            if z.kind in (S.WORK, S.KEEP):
                t.append(u"Keep clear: {0}".format(z.label))
        kind.Text = u"\n".join(t)
        self.fill_checks(lb, checks, it.key)
        if not lb.Items.Count:
            self.add(lb, u"No rule for this item.", GREY)

    def _status(self, text):
        self.txtRoom.Text, self.txtStatus.Text = u"No room", text
        self.txtStatus.Foreground = PV.brush(GREY)
        for lb in (self.lbCkChecks, self.lbCkItems, self.lbUnknown, self.lbMissing, self.lbChanges, self.lbCkCircuits):
            lb.Items.Clear()
        self.pnlCkSel.Visibility = Visibility.Collapsed
        self.btnUpdate.IsEnabled = False
        self.plan.sc = None
        self.plan.draw()

    def render_read(self):
        rr = self.rr
        if rr is None:
            return
        sc = rr.scene
        self.txtRoom.Text = u"{0}  ·  {1} x {2}  ·  {3:.0f} sf  ·  {4} items".format(
            rr.room_name or u"Room", C.fmt_ft_in(sc.W), C.fmt_ft_in(sc.D), sc.area_sf(), len(sc.insts))
        self.txtStatus.Text = u"Checking…"
        self.txtStatus.Foreground = PV.brush(GREY)
        self.btnUpdate.IsEnabled = False
        self.rbAfter.IsEnabled = False
        self.lbChanges.Items.Clear()
        self.add(self.lbChanges, u"Planning the hood, devices, pipes, ducts and circuits around the equipment…", GREY)
        self._filling = True
        try:
            self.lbCkItems.Items.Clear()
            for i in sorted(sc.insts, key=lambda i: (not i.solid, i.key)):
                self.add(self.lbCkItems, i.label or i.eq.Label, None, i)
            self.lbUnknown.Items.Clear()
            for f in rr.unknown:
                self.add(self.lbUnknown, f.name, SEV["warn"], f.elem_id)
            if rr.unknown:
                self.add(self.lbUnknown, u"Type the item's key in its 'ODI Item Key' parameter to have it checked.", GREY)
            else:
                self.add(self.lbUnknown, u"None.", GREY)
        finally:
            self._filling = False
        self.draw()

    def render_checks(self, checks, text):
        self.ck_checks = checks
        sc = self.rr.scene
        f, w = R.summary(checks)
        needs = list(getattr(sc, "needs", []) or [])
        code = [n for n in needs if n.required]
        if f:
            st = u"✗ {0} check(s) fail: {1}".format(f, next(c.text for c in checks if c.severity == "fail"))
        else:
            st = u"✓ {0} checks pass{1}".format(len([c for c in checks if c.severity == "ok"]),
                                               u", {0} warning(s)".format(w) if w else u"")
        if code:
            st = u"Missing: {0}\n{1}".format(u", ".join(sorted(set(CT.short(n.label) for n in code))), st)
        if self.rr.notes:
            st += u"\n" + u"  ".join(self.rr.notes[:3])
        self.txtStatus.Text = st
        self.txtStatus.Foreground = PV.brush((220, 38, 38) if f else (22, 163, 74))
        self.txtCkChecks.Text = u"{0} fail, {1} warning(s)".format(f, w)
        self._filling = True
        try:
            self.fill_checks(self.lbCkChecks, checks)
            self.lbMissing.Items.Clear()
            from commkitchen import assembly as A
            for n in sorted(needs, key=lambda n: not n.required):
                self.add(self.lbMissing, u"{0}: {1} ({2})\n{3}".format(CT.short(n.label), n.why, n.ref,
                                                                      A.where(n.spot, sc.W, sc.D)),
                         SEV["fail" if n.required else "warn"], n.parent)
            for s in self.rr.strays:
                self.add(self.lbMissing, u"{0} is {1} away from its {2}".format(
                    s.f.name.split(u" : ")[0], C.fmt_ft_in(s.dist), s.parent_name), SEV["warn"], s.f.elem_id)
            if not needs and not self.rr.strays:
                self.add(self.lbMissing, u"Nothing: every required item and companion is here.", SEV["ok"])
        finally:
            self._filling = False
        self.exMissing.Header = u"Missing equipment ({0})".format(len(needs)) if needs else u"Missing equipment"
        self.txtCkCalcs.Text = text
        self.fill_circuits(self.lbCkCircuits, sc)
        self.draw()
        self.show_selected()

    def render_after(self, r, checks, err):
        """The plan of what follows from the equipment as it stands."""
        from commkitchen import mep as M
        self.after, self.after_checks = r, checks
        lb = self.lbChanges
        lb.Items.Clear()
        if r is None:
            self.add(lb, err or u"No equipment yet: lay the kitchen out in the Create new tab.", SEV["warn"] if err else GREY)
            return
        for verb, text in r.changes:
            rgb, sign = VERB.get(verb, ((30, 30, 30), u""))
            self.add(lb, sign + text, rgb)
        if not r.changes:
            self.add(lb, u"The hood and the devices already fit the equipment.", SEV["ok"])
        self.add(lb, u"Pipes, gas, ducts and circuits are drawn again from the connectors.", GREY)
        for _k, t in r.failures:
            self.add(lb, u"✗ " + t, SEV["fail"])
        for t in M.problems(M.get(r))[:5]:
            self.add(lb, u"⚠ {0}".format(t), SEV["warn"])
        f, w = R.summary(checks)
        self.add(lb, u"After the update: {0} fail, {1} warning(s)".format(f, w), SEV["fail" if f else "ok"], None, True)
        for c in [c for c in checks if c.severity == "fail"][:6]:
            self.add(lb, u"✗ " + c.text, SEV["fail"])
        if getattr(r, "circuits", None):
            self.fill_circuits(self.lbCkCircuits, r)
        self.btnUpdate.Content = u"Update model ({0})".format(len(r.changes)) if r.changes else u"Update model"
        self.btnUpdate.IsEnabled = not self._busy
        self.rbAfter.IsEnabled = True
        self.draw()

    def shown(self):
        return self.after if self.rbAfter.IsChecked and self.after is not None else (
            self.rr.scene if self.rr is not None else None)

    def draw(self):
        sc = self.shown()
        if sc is None:
            return
        self.plan.show_mep = bool(self.chkCkMep.IsChecked)
        self.plan.show_top = bool(self.chkCkTop.IsChecked)
        fr = self.rr.frame if self.rr is not None else None
        self.plan.turn(PV.turn_of(fr.U, fr.V) if fr is not None else None, u"As in the Revit view" if fr else None)
        self.plan.show(sc, self.after_checks if sc is self.after else self.ck_checks, self._inst(sc))

    def _inst(self, sc):
        if self.selected_id is None or sc is None:
            return None
        return next((i for i in sc.insts if i.elem_id == self.selected_id), None)

    def show_selected(self):
        sc = self.shown()
        it = self._inst(sc) or (self.sel_inst if sc is not None and self.sel_inst in sc.insts else None)
        self.pnlCkSel.Visibility = Visibility.Visible if it is not None else Visibility.Collapsed
        if it is not None:
            self.describe(it, sc, self.after_checks if sc is self.after else self.ck_checks, self.txtCkName,
                          self.txtCkKind, self.lbCkSel)
            plug = it.key in CH.PLUGGABLE
            self.chkCkHard.Visibility = Visibility.Visible if plug else Visibility.Collapsed
            self.chkCkHard.IsChecked = plug and it.key in (self.ck_cfg.hardwired or [])
            self.chkCkHard.Tag = it.key
        self.plan.select(it)

    # -- picking ------------------------------------------------------------------------------------------
    def _plan_clicked(self, inst):
        self._pick(inst, inst.elem_id if inst is not None else None)

    def _pick(self, inst, elem_id):
        self.sel_inst, self.selected_id = inst, elem_id
        self.show_selected()
        if elem_id is None:
            return

        def go():
            try:
                HOST_APP.uidoc.Selection.SetElementIds(List[ElementId]([B.eid(elem_id)]))
            except Exception:
                pass
        events.execute_in_revit_context(go)

    def _list_picked(self, s, e):
        if self._filling or s.SelectedItem is None or self.rr is None:
            return
        tag = s.SelectedItem.Tag
        if tag is None:
            return
        if hasattr(tag, "keys") and hasattr(tag, "severity"):
            tag = next((i for k in tag.keys for i in self.rr.scene.insts if i.key == k), None)
        if tag is None:
            return
        if hasattr(tag, "elem_id"):
            self._pick(tag, tag.elem_id)
        else:
            self._pick(None, tag)

    # -- design settings ------------------------------------------------------------------------------------
    def _design_changed(self, s=None, e=None):
        self.ckform.store()
        self.ck_cfg.add_missing = bool(self.chkAddMissing.IsChecked)
        if self.ck_cfg.roof_h is not None and self.ck_cfg.roof_h <= self.ck_cfg.ceiling_h + 12.0:
            self.ck_cfg.roof_h = None
        self.request_refresh()

    def _hard_changed(self, s, e):
        k = self.chkCkHard.Tag
        have = [x for x in (self.ck_cfg.hardwired or []) if x != k]
        self.ck_cfg.hardwired = have + [k] if self.chkCkHard.IsChecked else have
        self.request_refresh()

    # -- changes to the model ---------------------------------------------------------------------------------
    def _job(self, fn):
        if self.rr is None or self._busy:
            return
        self._busy = True
        self.btnUpdate.IsEnabled = False
        self.txtNote.Text = u"Working in Revit…"
        if not self.run_in_revit(fn, self._job_done):
            self._job_done(u"Revit is busy: try again.")

    def _job_done(self, text):
        self._busy = False

        def go():
            self.txtNote.Text = text or u""
            self.btnUpdate.IsEnabled = self.after is not None
        self.dispatch(go)
        self.request_refresh()

    def _room(self):
        return HOST_APP.doc.GetElement(B.eid(self.room_id))

    def _update(self, s, e):
        if self.after is not None and not self._pending:
            self._job(self._update_in_revit)

    def _update_in_revit(self):
        doc = HOST_APP.doc
        r, rr, o = self.after, self.rr, self.ck_opts
        if r is None or self._doc_key(doc) != self.doc_key:
            return u"The room was being read again: click Update model once more."
        mp = None
        if o.duct:
            from commkitchen import mep as M
            mp = M.get(r)
        fams, failed = CT.ensure(doc, self.resources_dir, B.needed_families(r, mp))
        opts = B.Options(duct=o.duct, circuits=o.circuits, panel_id=o.panel or None, clearances=o.clearances, group=o.group)
        res = B.update(doc, r, rr.frame, self._room(), opts, fams, rr.door_id)
        head = u"Kitchen updated: {0} placed, {1} moved or resized, {2} old parts removed.".format(
            res["placed"], res.get("moved", 0), res["removed"])
        msg = CT.summary(res, failed)
        if msg:
            forms.alert(u"\n\n".join([head] + msg), title=u"Commercial Kitchen")
        return head + u" One undo takes it back."

    def _suggest(self):
        needs = list(getattr(self.rr.scene, "needs", []) or [])
        if not needs:
            return u"Nothing is missing."
        n, notes = B.draw_suggestions(HOST_APP.doc, self.rr.scene, self.rr.frame, self._room())
        lost = [x.label for x in needs if x.spot is None]
        return u"{0} suggested spot(s) shown as Information zones.{1} {2}".format(
            n, (u" No free spot for: " + u", ".join(lost)) if lost else u"", u" ".join(notes))

    def _bring(self):
        st = self.rr.strays
        if not st:
            return u"Every companion is where it belongs."
        return u"{0} item(s) moved back beside what they belong with.".format(RD.bring_back(HOST_APP.doc, st))

    def _clear(self):
        n, notes = B.draw_clearances(HOST_APP.doc, self.rr.scene, self.rr.frame, self._room(), self.rr.door_id)
        return u"{0} clearance zones placed. {1}".format(n, u" ".join(notes))


def launch(resources_dir, mode="create"):
    """Ribbon button entry: open the window (or bring it up) on the tab that fits the selection."""
    if forms.activate_open_window(ENVVAR_KEY):
        win = script.get_envvar(ENVVAR_KEY)
        if win is not None:
            try:
                win.route(mode)
            except Exception:
                pass
        return win
    win = KitchenApp(resources_dir)
    script.set_envvar(ENVVAR_KEY, win)
    events.handle("doc-changed")(win.on_doc_changed)
    events.handle("view-activated", "doc-closed")(win.on_context_changed)
    if not HOST_APP.is_older_than(2023):
        events.handle("selection-changed")(win.on_selection_changed)
    win.route(mode, first=True)
    win.show(modal=False)
    return win
