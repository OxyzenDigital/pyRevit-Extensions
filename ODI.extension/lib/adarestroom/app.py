# -*- coding: utf-8 -*-
"""ADA Restroom: one modeless window with two tabs, on the shared UI kit (odishared.ui, docs/UI_STANDARD.md).

  Create  the layout engine for a new single-user restroom (or a placed one, to edit), placed in Revit.
  Check   the room you select, read straight from the model: its items recognized as sprites, their
          clearances, the ADA checks; follows every change you make in Revit. Select an item (here or in
          Revit) to see it and its clearances highlighted, its checks, and swap its family / type.

The ADA Restroom ribbon button opens this window; what is selected decides the tab: a room
(or anything in one) opens Check, a placed restroom with no room opens Create to edit it, nothing opens Create. The model is the only state of the Check tab: Revit events mark the room dirty and it is read
again in Revit's API context (execute_in_revit_context). (Revit / IronPython.)"""

import os
import traceback

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

import System
from System.Collections.Generic import List
from System.Windows import FontWeights, TextWrapping, Visibility
from System.Windows.Controls import TextBlock

from Autodesk.Revit.DB import ElementId, FamilyInstance, FamilySymbol, FilteredElementCollector, Transaction, \
    TransactionStatus

from pyrevit import forms, script, HOST_APP
from pyrevit.revit import events
try:
    from pyrevit import EXEC_PARAMS
except Exception:
    EXEC_PARAMS = None

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import createtab as CT
from adarestroom import dwv as DWV
from adarestroom import edit as E
from adarestroom import overlay as OV
from adarestroom import planview as PV
from adarestroom import prepare as PF
from adarestroom import roommodel as RM
from adarestroom import multiread as MR
from adarestroom import roomscene as RS
from adarestroom import rules as R
from adarestroom import sprites as SP
from adarestroom import standards as ST
from odishared.ui import checks as UC
from odishared.ui import review as RV
from odishared.ui import severity as SV
from odishared.ui import theme as UT
from odishared.ui import window as UW

ENVVAR_KEY = "ODI_ADA_RESTROOM_WINDOW"
NAMES = {"wc": u"Water closet", "lav": u"Lavatory", "urinal": u"Urinal", "floor_drain": u"Floor drain"}
KINDS = {SP.FIXTURE: u"Plumbing fixture", SP.ACCESSORY: u"Accessory", SP.BAR: u"Grab bar",
         SP.EXTERIOR: u"Outside the room", SP.CEILING: u"Ceiling device", SP.FLOOR: u"Floor"}
DOOR_REFS = ("ADA 404", "ADA 603.2.3", "IBC 1020", "IBC 1005")
CHECK_WALL_T = 6.0          # inches of wall drawn around a room read from the model


def _eid(i):
    try:
        return ElementId(System.Int64(i))
    except Exception:
        return ElementId(int(i))


def role_name(key):
    if key in NAMES:
        return NAMES[key]
    a = C.ACC.get(key)
    return a.Label.split(u" (")[0].split(u",")[0].strip() if a is not None else key.replace("_", " ")


def _sym_name(s):
    return u"{0} : {1}".format(s.FamilyName, B.elem_name(s))


def _placement(s):
    try:
        return s.Family.FamilyPlacementType
    except Exception:
        return None


class _Opt(object):
    def __init__(self, key, label, symbol=None):
        self.Key, self.Label, self.symbol = key, label, symbol


class RestroomApp(forms.WPFWindow, UW.Bridge):
    def __init__(self, resources_dir):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "app.xaml"),
                                 handle_esc=False, set_owner=True)
        UT.apply(self)
        self.bridge(status=self.statusLabel, busy_buttons=[self.btnEditLayout, self.btnSelectWhole,
                                                          self.btnReconnect, self.btnRebuildSystems,
                                                          self.btnConnectExact])
        self._closing = False
        self._pending = False
        self._exec_id = getattr(EXEC_PARAMS, "exec_id", None) if EXEC_PARAMS is not None else None
        self.rr = None
        self.room_id = None
        self.restroom = None          # an element of the restroom the tool placed in the checked room (its id)
        self.doc_key = self._doc_key(HOST_APP.doc)
        self.selected = set()         # element ids (int) selected in Revit / clicked here
        self.focus = None             # the one element the selection panel shows
        self.overlay = OV.Overlay(HOST_APP.uidoc)
        self._filling = False

        PV.refresh_view(HOST_APP.doc)          # plans are drawn as this view shows the model
        self.plan = PV.PlanCanvas(self.cvCheck, self._plan_clicked, win=self, on_mark=self._mark_clicked)
        self.chkCkMarks.Click += self._marks_toggled
        self.btnRefresh.Click += lambda s, e: self.request_refresh()
        self.btnCkFit.Click += lambda s, e: self.plan.zoom_fit()
        self.btnCkZoomIn.Click += lambda s, e: self.plan.zoom_by(1.25)
        self.btnCkZoomOut.Click += lambda s, e: self.plan.zoom_by(1.0 / 1.25)
        self.btnEditLayout.Click += self._edit_layout
        self.btnSelectWhole.Click += self._select_whole
        self.btnReconnect.Click += self._reconnect
        self.btnRebuildSystems.Click += self._rebuild_systems
        self.btnConnectExact.Click += self._connect_exact
        self.chkInView.Checked += self._in_view_changed
        self.chkInView.Unchecked += self._in_view_changed
        self.tbCorridor.LostFocus += self._corridor_tidy
        self.tbCorridor.KeyUp += self._corridor_key
        self.lbCkItems.SelectionChanged += self._list_picked
        self.lbUnknown.SelectionChanged += self._list_picked
        self.lbChanged.SelectionChanged += self._list_picked
        self.cbCkSwap.SelectionChanged += self._swap_picked
        self.tabs.SelectionChanged += self._tab_changed
        self.Closed += self._on_closed

        self.create = CT.CreateTab(self, HOST_APP.doc, resources_dir)

    # -- routing ---------------------------------------------------------------------------------
    def route(self, first=False, prefer=None):
        """Open the tab that fits what is selected in Revit (call in Revit API context).

        Part of a placed restroom selected: Create opens it for editing as it stands in the model (walls, door,
        fixtures as built), and Check reads its room. A room the tool did not place: Check reads it and Create
        lays a new restroom out within its walls. Show Check when a room is available so the existing layout is
        visible first. With nothing selected, start a new optimized layout."""
        doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
        ids = list(uidoc.Selection.GetElementIds())
        if not ids:
            self.create.start_new()
            self.create._smallest(None, None)
            self.tabs.SelectedItem = self.tabCreate
            return
        room = RS.selected_room(doc, uidoc) if ids else None
        mine = E.belongs(doc, ids) if ids else None
        if mine is not None and self.create.start_edit(mine):
            if room is not None:
                self.selected = set(B.eid_val(i) for i in ids)
                self.load(room)
            self.tabs.SelectedItem = self.tabCheck if room is not None else self.tabCreate
            return
        if room is not None:                    # a room the tool did not place: both tabs work within its walls
            self.selected = set(B.eid_val(i) for i in ids)
            self.load(room)
            self.create.start_in_room(room)
            self.tabs.SelectedItem = self.tabCheck
            return
        if first:
            self.create.start_new()
            self.tabs.SelectedItem = self.tabCreate

    def _last_tab(self):
        try:
            return getattr(script.get_config("ada_restroom"), "last_tab", "create") or "create"
        except Exception:
            return "create"

    def _remember_tab(self):
        try:
            cfg = script.get_config("ada_restroom")
            cfg.last_tab = "check" if self.tabs.SelectedItem is self.tabCheck else "create"
            script.save_config()
        except Exception:
            pass

    def after_build(self, res):
        """After Place / Update (API context): show the new room in the Check tab when there is one."""
        doc = HOST_APP.doc
        rooms = [doc.GetElement(i) for i in (res.get("rooms") or [])]
        rooms = [r for r in rooms if r is not None]
        if not rooms:
            return
        self.selected = set()
        self.load(rooms[0])                 # ready in Check; the window stays on this tab

    # -- Revit side ------------------------------------------------------------------------------
    def cfg_kw(self):
        t = self.tbCorridor.Text.strip()
        cw = self.create.parse_length(t) if t else None
        return {"corridor_w": cw}

    @staticmethod
    def _doc_key(doc):
        return (doc.Title, doc.PathName) if doc is not None else None

    def load(self, room):
        """Read the room (call in Revit API context) and redraw."""
        doc = HOST_APP.doc
        try:
            self.rr = MR.read_room(doc, room) or RS.read_room(doc, room, self.cfg_kw())     # a multi-user room, else
        except Exception:
            self.rr = None
            err = traceback.format_exc()
            self._dispatch(lambda: self._set_status(u"Could not read the room:\n" + err))
            return
        if self.rr.ok and not getattr(self.rr, "multi", False):
            try:
                from adarestroom import tiein as TI
                self.rr.checks = list(self.rr.checks) + TI.fixture_connector_checks(doc, self.rr.found)
            except Exception:
                self.rr.checks = list(self.rr.checks) + [R.Check(
                    False, u"Pipes", u"Fixture connector checks could not run:\n" + traceback.format_exc(), "warn")]
        if self.rr.ok and self.rr.rid:
            try:
                from adarestroom import tiein as TI
                self.rr.checks = list(self.rr.checks) + TI.room_checks(doc, self.rr.rid)
            except Exception:
                self.rr.checks = list(self.rr.checks) + [R.Check(
                    False, u"Pipes", u"Network checks could not run:\n" + traceback.format_exc(), "warn")]
        if self.rr.ok:
            try:
                from adarestroom import powercheck
                self.rr.checks = list(self.rr.checks) + powercheck.room_checks(doc, room)
            except Exception:
                self.rr.checks = list(self.rr.checks) + [R.Check(
                    False, u"Power", u"Circuit checks could not run:\n" + traceback.format_exc(), "warn")]
        self.room_id = self.rr.room_id
        self.doc_key = self._doc_key(doc)
        self.restroom = E.belongs(doc, [_eid(f.elem_id) for f in self.rr.found if f.source == "tag"])
        self._show_in_view()
        self._dispatch(self.render)

    def request_refresh(self):
        """Coalesce change notifications into one read when Revit is idle."""
        if self._closing or self._pending or self.room_id is None:
            return
        self._pending = True
        if not events.execute_in_revit_context(self._refresh_now):
            self._pending = False

    def _refresh_now(self):
        self._pending = False
        if self._closing:
            return
        doc = HOST_APP.doc
        if doc is None or self._doc_key(doc) != self.doc_key:
            return
        room = doc.GetElement(_eid(self.room_id))
        if room is None or not room.IsValidObject:
            self.rr, self.room_id = None, None
            self.overlay.clear()
            self._dispatch(lambda: self._set_status(u"The room was deleted. Select another room."))
            return
        self.load(room)

    def _show_in_view(self):
        try:
            on_check = self.tabs.SelectedItem is self.tabCheck
            if self.chkInView.IsChecked and on_check and self.rr is not None and not getattr(self.rr, "multi", False):
                self.overlay.show(self.rr, self.sel_key())
            else:
                self.overlay.clear()
        except Exception:
            pass

    # -- Revit events (raised in API context) ----------------------------------------------------
    def on_doc_changed(self, sender, args):
        if self._closing or self.rr is None:
            return
        try:
            if self._doc_key(args.GetDocument()) != self.doc_key:
                return
            ids = set()
            for coll in (args.GetModifiedElementIds(), args.GetDeletedElementIds()):
                for i in coll:
                    ids.add(B.eid_val(i))
            added = args.GetAddedElementIds().Count
            if added or (ids & self.rr.watch):
                self.request_refresh()
        except Exception:
            pass

    def on_selection_changed(self, sender, args):
        if self._closing:
            return
        try:
            doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
            if doc is None or uidoc is None:
                return
            ids = list(uidoc.Selection.GetElementIds())
            self.selected = set(B.eid_val(i) for i in ids)
            if self.focus not in self.selected:
                self.focus = B.eid_val(ids[0]) if ids else None
            on_check = self.tabs.SelectedItem is self.tabCheck
            room = RS.selected_room(doc, uidoc) if (self.chkFollow.IsChecked and on_check and ids) else None
            if room is not None and (B.eid_val(room.Id) != self.room_id or self._doc_key(doc) != self.doc_key):
                self.load(room)
            else:
                self._show_in_view()
                self._dispatch(self.show_selected)
        except Exception:
            pass

    def on_context_changed(self, sender, args):
        """View activated / document closed: follow the active document."""
        if self._closing:
            return
        try:
            doc, uidoc = HOST_APP.doc, HOST_APP.uidoc
            if doc is None:
                self.rr, self.room_id = None, None
                self._dispatch(lambda: self._set_status(u"No active document."))
                return
            if PV.refresh_view(doc):            # another view, turned differently: draw the plans as it shows them
                self._dispatch(self._view_turned)
            if self._doc_key(doc) != self.doc_key:
                try:
                    self.overlay.close()
                except Exception:
                    pass
                self.overlay = OV.Overlay(uidoc)
                self.rr, self.room_id, self.doc_key = None, None, self._doc_key(doc)
                room = RS.selected_room(doc, uidoc)
                if room is not None:
                    self.load(room)
                else:
                    self._dispatch(lambda: self._set_status(u"Select a room, or anything standing in it."))
        except Exception:
            pass

    def _view_turned(self):
        self.create.view_changed()
        if self.rr is not None:
            self.plan.show(self.plan_data(), self._plan_ids())

    # -- UI events -----------------------------------------------------------------------------
    def _dispatch(self, fn):
        """fn on the window's thread: at once when already there (the bridge's dispatch queues it)."""
        if self._closing:
            return
        try:
            if self.Dispatcher.CheckAccess():
                fn()
            else:
                self.dispatch(fn)
        except Exception:
            pass

    def _tab_changed(self, sender, args):
        if args.OriginalSource is not self.tabs:
            return
        self._remember_tab()
        events.execute_in_revit_context(self._show_in_view)

    def _corridor_key(self, sender, args):
        if str(args.Key) == "Return":
            self._corridor_tidy(sender, None)

    def _corridor_tidy(self, sender, args):
        t = self.tbCorridor.Text.strip()
        if t:
            v = self.create.parse_length(t)
            if v is not None and v > 0:
                txt = self.create.format_length(v)
                if txt != self.tbCorridor.Text:
                    self.tbCorridor.Text = txt
        self.request_refresh()

    def _in_view_changed(self, sender, args):
        events.execute_in_revit_context(self._show_in_view)

    def _select_in_revit(self, ids):
        ids = [i for i in ids if i is not None]
        self.selected = set(ids)
        self.focus = ids[0] if ids else None
        self.show_selected()

        def go():
            try:
                HOST_APP.uidoc.Selection.SetElementIds(List[ElementId]([_eid(i) for i in ids]))
            except Exception:
                pass
        events.execute_in_revit_context(go)

    def _list_picked(self, sender, args):
        if self._filling:
            return
        ids = [it.Tag for it in sender.SelectedItems if it.Tag is not None] if hasattr(sender, "SelectedItems") \
            else ([sender.SelectedItem.Tag] if sender.SelectedItem is not None else [])
        if ids:
            self._select_in_revit(ids)

    def check_ids(self, check):
        """Element ids (int) of the items a check is about, in the room read from the model."""
        rr = self.rr
        if rr is None or not rr.ok:
            return []
        keys = set(getattr(check, "keys", None) or ())
        out = [i.elem_id for i in rr.scene.insts if i.key in keys and i.elem_id is not None]
        element_id = getattr(check, "element_id", None)
        if element_id is not None and element_id not in out:
            out.append(element_id)
        if "door" in keys and rr.door_id is not None:
            out.append(rr.door_id)
        out += [f.elem_id for f in rr.unknown if f.name in keys]
        return out

    def _check_picked(self, check):
        ids = self.check_ids(check)
        if ids:
            self._show_in_revit(ids)

    def _mark_clicked(self, sid, check):
        ids = self.check_ids(check) if sid == "door" else [sid]
        if ids and not isinstance(ids[0], (str, type(u""))):
            self._show_in_revit(ids)

    def _marks_toggled(self, sender, args):
        self.plan.marks = bool(self.chkCkMarks.IsChecked)
        self.plan.draw()

    def _show_in_revit(self, ids):
        """Select the items in Revit and zoom the view to them (odishared.ui.review)."""
        ids = [i for i in ids if i is not None]
        self.selected = set(ids)
        self.focus = ids[0] if ids else None
        self.show_selected()
        events.execute_in_revit_context(lambda: RV.show(HOST_APP.uidoc, [_eid(i) for i in ids]))

    def _plan_clicked(self, sel_id):
        rr = self.rr
        if rr is None:
            return
        eid = rr.door_id if sel_id == "door" else sel_id
        if eid is None or isinstance(eid, (str, type(u""))):
            return
        self._select_in_revit([eid])

    def _edit_layout(self, sender, args):
        mine = self.restroom
        if mine is None:
            return

        def go():
            if self.create.start_edit(mine):
                self._dispatch(lambda: setattr(self.tabs, "SelectedItem", self.tabCreate))
        self.run_in_revit(go)

    def _select_whole(self, sender, args):
        """Select everything of the restroom in Revit: to move, copy or delete it as one."""
        mine = self.restroom
        if mine is None:
            return

        def go():
            doc = HOST_APP.doc
            infos = E.all_infos(doc, self.create.level)
            info = E.find(doc, mine, infos)
            if info is None:
                return
            ids, notes = E.whole(doc, info, infos)
            HOST_APP.uidoc.Selection.SetElementIds(List[ElementId](ids))
            return u"{0} elements selected. ".format(len(ids)) + u" ".join(notes)
        self.run_in_revit(go, lambda txt, err: self.say(err or txt or u"", SV.FAIL if err else None))

    def _reconnect(self, sender, args):
        """Join the fixtures to the pipes that meet them; audit and update DWV, water, HVAC, and electrical."""
        mine = self.restroom
        if mine is None:
            return
        has_ui = hasattr(self.create, "chk")
        if has_ui:
            mep_opt = CT._mep_options(self.create)
            chosen_dwv = CT._dwv_options(self.create)
            room_id = getattr(self, "room_id", None)
            calc = getattr(self.create, "calc", None)
        else:
            mep_opt, chosen_dwv, room_id, calc = None, None, None, None
        dwv_state = [chosen_dwv]

        def go():
            doc = HOST_APP.doc
            infos = E.all_infos(doc, self.create.level)
            info = E.find(doc, mine, infos)
            if info is None:
                return u"The restroom's frame can't be read back: nothing to reconnect."
            t = Transaction(doc, u"ODI Restroom - reconnect pipes")
            t.Start()
            n, left = DWV.reconnect(doc, DWV.fixtures_of(doc, info))
            t.Commit() if n else t.RollBack()
            txt = u"{0} pipe connection(s) made.".format(n)
            drains = sorted(set(role_name(B.parse_tag(e)[1]) for e, k in left if k == "Sanitary"))
            water = [1 for e, k in left if k != "Sanitary" and B.parse_tag(e)[1] != "floor_drain"]     # its primer line ends below it
            opt = DWV.options_of(doc, info, infos) if drains else None
            what = ([u"the drains and vents (no drain pipe lines up with: {0})".format(u", ".join(drains))]
                    if opt is not None else []) + \
                   ([u"the cold and hot water ({0} water connection(s) have no pipe in line)".format(len(water))]
                    if water else [])

            room = doc.GetElement(_eid(room_id)) if (has_ui and room_id is not None) else None
            need_hvac = False
            need_elec = False
            hvac_action = "add_new"
            elec_action = "add_new"
            if has_ui:
                from adarestroom import hvac as HVAC
                from adarestroom import elec as ELEC
                from adarestroom import systemaudit as SA
                audit = None
                if room is not None:
                    try:
                        audit = SA.scan_room_systems(
                            doc, room, calc,
                            {"ceiling_h": mep_opt["ceiling_h"], "need_conduit": mep_opt["want_conduit"]},
                        )
                    except Exception:
                        audit = None
                h_dec = audit.get("hvac") if audit else None
                e_dec = audit.get("elec") if audit else None
                if mep_opt.get("want_hvac") and (h_dec is None or h_dec.action in (SA.ACTION_ADD_NEW, SA.ACTION_PROPOSE_REBUILD)):
                    need_hvac = True
                    hvac_action = h_dec.action if h_dec is not None else SA.ACTION_ADD_NEW
                if (mep_opt.get("want_circuits") or mep_opt.get("want_conduit")) and (
                        e_dec is None or e_dec.action in (SA.ACTION_ADD_NEW, SA.ACTION_PROPOSE_REBUILD)):
                    need_elec = True
                    elec_action = e_dec.action if e_dec is not None else SA.ACTION_ADD_NEW

            changed = bool(n)
            rebuild_dwv_water = False
            if what and forms.alert(
                    u"Rebuild {0} of this restroom (and those in the same row) to meet the fixtures? Pipes you joined to "
                    u"them yourself, like the building sewer or supply, have to be joined again.".format(
                        u" and ".join(what)), yes=True, no=True, title="Reconnect pipes"):
                if has_ui and not self.Dispatcher.CheckAccess():
                    from System import Func
                    from System.Windows.Threading import DispatcherPriority

                    def _pick_dwv():
                        ok = bool(CT.PS.SelectionWindow(self, self.create.c).ShowDialog())
                        if ok:
                            self.create._save_last()
                            dwv_state[0] = CT._dwv_options(self.create)
                        return ok

                    dlg_ok = self.Dispatcher.Invoke(DispatcherPriority.Normal, Func[object](_pick_dwv))
                else:
                    dlg_ok = CT.PS.SelectionWindow(self, self.create.c).ShowDialog()
                    if dlg_ok and has_ui:
                        self.create._save_last()
                        dwv_state[0] = CT._dwv_options(self.create)
                if not dlg_ok:
                    return txt + u" Network rebuild cancelled."
                rebuild_dwv_water = True
            elif what:
                if drains:
                    txt += u" No drain pipe meets: {0}.".format(u", ".join(drains))
                if water:
                    txt += u" {0} water connection(s) have no pipe in line.".format(len(water))

            def _run_dwv_water():
                wopt = dict(opt or {}, ceiling_h=(opt or {}).get("ceiling_h", 96.0))
                chosen = dwv_state[0] if has_ui else CT._dwv_options(self.create)
                for key in ("pipe_type", "wye_family", "cw_pipe_type", "hw_pipe_type"):
                    wopt[key] = chosen[key]
                if "trap_primer" in chosen:
                    wopt["trap_primer"] = chosen["trap_primer"]
                return DWV.build_networks(doc, HOST_APP.app, [info.gid], wopt, self.create.resources_dir,
                                          want_dwv=opt is not None, want_water=bool(water))

            mep_issues = []
            if rebuild_dwv_water and not has_ui:
                _run_dwv_water()
                changed = True
                if opt is not None:
                    txt = u"Drains and vents rebuilt."
                if water:
                    txt = (txt + u" " if opt is not None else u"") + u"Water network rebuilt."
            elif has_ui and (rebuild_dwv_water or need_hvac or need_elec):
                from odishared import mepclash as MC
                rows = DWV.row_infos(doc, infos, [B.eid_val(info.gid)])
                rids = set(i.rid for row in rows for i in row if i.rid)
                if not rids and getattr(info, "rid", None):
                    rids = set([info.rid])
                if rids:
                    t_clr = Transaction(doc, u"ODI clear MEP issue markers")
                    if t_clr.Start() == TransactionStatus.Started:
                        try:
                            MC.clear_issue_markers(doc, rids)
                            if t_clr.Commit() != TransactionStatus.Committed and t_clr.GetStatus() == TransactionStatus.Started:
                                t_clr.RollBack()
                        except Exception:
                            if t_clr.GetStatus() == TransactionStatus.Started:
                                t_clr.RollBack()

                mep_notes = []
                if rebuild_dwv_water:
                    try:
                        built_dwv = _run_dwv_water()
                        changed = True
                        if opt is not None:
                            txt = u"Drains and vents rebuilt."
                        if water:
                            txt = (txt + u" " if opt is not None else u"") + u"Water network rebuilt."
                        if isinstance(built_dwv, dict):
                            for err_line in (built_dwv.get("errors") or ()):
                                mep_issues.append(err_line)
                            for r in (built_dwv.get("dwv") or ()):
                                for f in (r.get("failed") or ()):
                                    mep_issues.append(u"DWV: {0}".format(f))
                            for r in (built_dwv.get("water") or ()):
                                for f in (r.get("failed") or ()):
                                    mep_issues.append(u"Water: {0}".format(f))
                    except Exception as ex:
                        mep_issues.append(u"DWV/Water failed: {0}".format(ex))

                if need_hvac:
                    try:
                        h_res = HVAC.build(doc, [info.gid], dict(mep_opt, action=hvac_action))
                        changed = True
                        h_fail = [f for r in (h_res or ()) for f in (r.get("failed") or ())]
                        if h_fail:
                            mep_issues.extend(u"HVAC: {0}".format(f) for f in h_fail)
                        else:
                            mep_notes.append(u"HVAC updated")
                    except Exception as ex:
                        mep_issues.append(u"HVAC failed: {0}".format(ex))

                if need_elec:
                    try:
                        e_res = ELEC.build(doc, [info.gid], dict(mep_opt, action=elec_action))
                        changed = True
                        e_fail = [f for r in (e_res or ()) for f in (r.get("failed") or ())]
                        if e_fail:
                            mep_issues.extend(u"Electrical: {0}".format(f) for f in e_fail)
                        else:
                            mep_notes.append(u"Electrical updated")
                    except Exception as ex:
                        mep_issues.append(u"Electrical failed: {0}".format(ex))

                if mep_notes:
                    txt += u" " + u"; ".join(mep_notes) + u"."
            elif has_ui and not what and not need_hvac and not need_elec:
                txt += u" Audited HVAC & Electrical systems already meet requirements."

            if has_ui and changed and room is not None:
                self.load(room)
            if has_ui and mep_issues:
                return (txt + u" Updated with MEP issues (see 3D markers).", mep_issues)
            return txt

        def done(res, err):
            if err:
                self.say(u"Update systems: " + err, SV.FAIL)
                self._show_error(u"Update systems failed", err)
            elif isinstance(res, tuple):
                txt, issues = res
                self.say(txt, SV.WARN)
                self._show_error(u"Update completed with MEP issues (3D markers placed)", u"\n".join(issues))
            else:
                txt = res
                self.say(txt, SV.WARN if (u"No drain" in txt or u"Not connected" in txt or u"no pipe" in txt or
                                          u"failed" in txt.lower()) else SV.OK)
        self.run_in_revit(go, done, u"Updating restroom systems…")

    def _rebuild_systems(self, sender, args):
        """Choose pipe/duct types and explicitly purge & rebuild the selected restroom networks independently."""
        mine = self.restroom
        if mine is None:
            return
        dlg = CT.PS.SelectionWindow(self, self.create.c, rebuild_mode=True)
        if not dlg.ShowDialog():
            return
        self.create._save_last()
        scope = dict(dlg.rebuild_scope)
        chosen_dwv = CT._dwv_options(self.create)
        mep_opt = CT._mep_options(self.create)
        room_id = getattr(self, "room_id", None)
        level = self.create.level
        resources_dir = self.create.resources_dir

        def go():
            from odishared import mepclash as MC
            doc = HOST_APP.doc
            infos = E.all_infos(doc, level)
            info = E.find(doc, mine, infos)
            if info is None:
                raise ValueError(u"The restroom's frame could not be read back.")
            if not any(scope.values()):
                return (u"No systems selected to rebuild.", [])
            wopt = dict(DWV.options_of(doc, info, infos) or {})
            for k, v in chosen_dwv.items():
                if v is not None:
                    wopt[k] = v
            if not wopt.get("ceiling_h"):
                wopt["ceiling_h"] = mep_opt["ceiling_h"]

            rows = DWV.row_infos(doc, infos, [B.eid_val(info.gid)])
            rids = set(i.rid for row in rows for i in row if i.rid)
            if not rids and getattr(info, "rid", None):
                rids = set([info.rid])
            if rids:
                t_clr = Transaction(doc, u"ODI clear MEP issue markers")
                if t_clr.Start() == TransactionStatus.Started:
                    try:
                        MC.clear_issue_markers(doc, rids)
                        if t_clr.Commit() != TransactionStatus.Committed and t_clr.GetStatus() == TransactionStatus.Started:
                            t_clr.RollBack()
                    except Exception:
                        if t_clr.GetStatus() == TransactionStatus.Started:
                            t_clr.RollBack()

            report_lines = []
            issues = []
            rebuilt = []

            if scope.get("dwv"):
                try:
                    dwv_res, wye_name = DWV.build(doc, HOST_APP.app, [info.gid], wopt, resources_dir)
                    rebuilt.append(u"DWV ({0}, wye: {1})".format(
                        wopt.get("pipe_type") or u"Auto", wye_name or u"Auto"))
                    report_lines += [u"", u"DWV network (wye family: {0}):".format(wye_name)]
                    for r in dwv_res or []:
                        report_lines += DWV.report(r)
                        for f in (r.get("failed") or ()):
                            issues.append(u"DWV: {0}".format(f))
                except Exception as ex:
                    msg = u"DWV network failed: {0}".format(ex)
                    issues.append(msg)
                    report_lines += [u"", msg]

            if scope.get("water"):
                from adarestroom import supply as SUP
                try:
                    water_res = SUP.build(doc, [info.gid], dict(wopt, app=HOST_APP.app))
                    rebuilt.append(u"Water (CW: {0}, HW: {1})".format(
                        wopt.get("cw_pipe_type") or u"Auto", wopt.get("hw_pipe_type") or u"Auto"))
                    report_lines += [u"", u"Domestic water network:"]
                    for r in water_res or []:
                        report_lines += SUP.report(r)
                        for f in (r.get("failed") or ()):
                            issues.append(u"Water: {0}".format(f))
                except Exception as ex:
                    msg = u"Water network failed: {0}".format(ex)
                    issues.append(msg)
                    report_lines += [u"", msg]

            if scope.get("hvac"):
                from adarestroom import hvac as HVAC
                try:
                    h_res = HVAC.build(doc, [info.gid], dict(mep_opt, action="rebuild"))
                    rebuilt.append(u"HVAC ({0})".format(mep_opt.get("duct_type") or u"Auto"))
                    report_lines += [u"", u"HVAC ductwork:"]
                    for r in h_res or []:
                        report_lines += HVAC.report(r)
                    h_fail = [f for r in (h_res or ()) for f in (r.get("failed") or ())]
                    if h_fail:
                        issues.extend(u"HVAC: {0}".format(f) for f in h_fail)
                except Exception as ex:
                    msg = u"HVAC ductwork failed: {0}".format(ex)
                    issues.append(msg)
                    report_lines += [u"", msg]

            if scope.get("elec"):
                from adarestroom import elec as ELEC
                try:
                    e_res = ELEC.build(doc, [info.gid], dict(mep_opt, action="rebuild"))
                    rebuilt.append(u"Electrical ({0})".format(mep_opt.get("conduit_type") or u"Auto"))
                    report_lines += [u"", u"Electrical & lighting:"]
                    for r in e_res or []:
                        report_lines += ELEC.report(r)
                    e_fail = [f for r in (e_res or ()) for f in (r.get("failed") or ())]
                    if e_fail:
                        issues.extend(u"Electrical: {0}".format(f) for f in e_fail)
                except Exception as ex:
                    msg = u"Electrical network failed: {0}".format(ex)
                    issues.append(msg)
                    report_lines += [u"", msg]

            if room_id is not None:
                room = doc.GetElement(_eid(room_id))
                if room is not None and room.IsValidObject:
                    self.load(room)

            if report_lines and not report_lines[0]:
                report_lines = report_lines[1:]
            if report_lines:
                self.create._dispatch(lambda lines=list(report_lines): self.create._show_placed(lines))

            if issues:
                prefix = u"Rebuilt with MEP issues (see 3D markers / Placed last)"
                txt = (prefix + u": " + u"; ".join(rebuilt) + u".") if rebuilt else (prefix + u".")
                return (txt, issues)
            return (u"Rebuilt: " + u"; ".join(rebuilt) + u".", [])

        def done(res, err):
            if err:
                self.say(u"Rebuild systems: " + err, SV.FAIL)
                self._show_error(u"Rebuild systems failed", err)
            else:
                txt, issues = res
                if issues:
                    self.say(txt, SV.WARN)
                    self._show_error(u"Rebuild completed with MEP issues (3D markers placed)", u"\n".join(issues))
                else:
                    self.say(txt, SV.OK)

        self.run_in_revit(go, done, u"Rebuilding restroom systems…")

    def _connect_exact(self, sender, args):
        room_id, doc_key = self.room_id, self.doc_key
        if room_id is None:
            return

        def go():
            from adarestroom import tiein as TI
            doc = HOST_APP.doc
            if doc is None or self._doc_key(doc) != doc_key:
                raise ValueError(u"The active document changed. Select the room again.")
            room = doc.GetElement(_eid(room_id))
            if room is None:
                raise ValueError(u"The room no longer exists.")
            rr = RS.read_room(doc, room)
            if not rr.ok:
                raise ValueError(rr.message or u"The room could not be read.")
            plan = TI.direct_connection_plan(doc, room, rr.found)
            if plan["issues"]:
                raise ValueError(u"Connectors could not be inspected: " + u"; ".join(plan["issues"][:5]))
            if not plan["pairs"]:
                return (u"No unique, same-service, same-size pipe ends already meet the fixtures. "
                        u"Nothing was changed.", False)
            lines = [u"Fixture {0}, connector {1} -> pipe {2}, connector {3}".format(f[0], f[1], p[0], p[1])
                     for f, p in plan["pairs"][:10]]
            if len(plan["pairs"]) > len(lines):
                lines.append(u"... and {0} more".format(len(plan["pairs"]) - len(lines)))
            if not forms.alert(u"Connect {0} matching end(s)?\n\n{1}\n\nOnly uniquely matched, coincident, "
                               u"same-size ends of the same service are connected only when their assigned "
                               u"systems do not conflict. Pipes are not routed or moved; "
                               u"other missing systems still need review.".format(
                                   len(plan["pairs"]), u"\n".join(lines)),
                               yes=True, no=True, title="Apply pipe connection repair"):
                return (u"Connection repair cancelled.", False)
            fresh = RS.read_room(doc, room)
            if not fresh.ok:
                raise ValueError(fresh.message or u"The room could not be read again.")
            n = TI.apply_direct_connections(doc, room, fresh.found, plan)
            self.load(room)
            return (u"{0} matching pipe end(s) connected. Review the remaining systems and checks.".format(n), True)

        def done(result, err):
            if err:
                self.say(u"Connection repair: " + err, SV.FAIL)
            elif result:
                self.say(result[0], SV.OK if result[1] else SV.WARN)
        self.run_in_revit(go, done, u"Checking matching pipe ends…")

    def _on_closed(self, sender, args):
        self._closing = True
        ov = self.overlay

        def cleanup():
            try:
                ov.close()
            except Exception:
                pass
        events.execute_in_revit_context(cleanup)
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

    # -- selection -------------------------------------------------------------------------------
    def sel_key(self):
        """'door', the item key of the focused element, or None."""
        rr = self.rr
        if rr is None or self.focus is None or not rr.ok:
            return None
        if self.focus == rr.door_id:
            return "door"
        for i in rr.scene.insts:
            if i.elem_id == self.focus and not i.other:
                return i.key
        return None

    def _plan_ids(self):
        rr = self.rr
        out = set(self.selected)
        if rr is not None and rr.door_id in out:
            out.add("door")
        return out

    def show_selected(self):
        rr = self.rr
        self.plan.select(self._plan_ids())
        self.pnlCkSelChecks.Children.Clear()
        self.pnlCkSwap.Visibility = Visibility.Collapsed
        if rr is None or not rr.ok or self.focus is None:
            self.pnlCkSel.Visibility = Visibility.Collapsed
            return
        key = self.sel_key()
        unk = [f for f in rr.unknown if f.elem_id == self.focus]
        if key is None and not unk:
            self.pnlCkSel.Visibility = Visibility.Collapsed
            return
        self.pnlCkSel.Visibility = Visibility.Visible
        more = len(self.selected) - 1
        sc = rr.scene
        if unk:
            f = unk[0]
            self.txtCkName.Text = u"Not recognized"
            self.txtCkKind.Text = u"{0}: {1}".format(f.category, f.label)
            b = f.box
            self.txtCkDims.Text = u'{0:g}" x {1:g}" in plan, {2:g}"-{3:g}" AFF'.format(
                round(b[2] - b[0], 1), round(b[3] - b[1], 1), round(b[4], 1), round(b[5], 1))
            self.txtCkZones.Text = (u"Rename the family or type (e.g. with 'lavatory', 'grab bar', 'soap') to have "
                                    u"it checked, or swap it for a family that is. Until then it counts as an obstacle.")
            mine = [c for c in rr.checks if f.name in (c.keys or ())]
        elif key == "door":
            d = sc.door
            self.txtCkName.Text = u"Door"
            self.txtCkKind.Text = u"In the {0} wall, swings {1}".format(d["wall"], d["swing"])
            self.txtCkDims.Text = u'Leaf {0}, clear {1:g}"'.format(C.fmt_ft_in(d["leaf"]), round(d["clear"], 1))
            self.txtCkZones.Text = u'Clearance: maneuvering, {0} side, {1:g}" deep, {2:g}" beyond the latch'.format(
                u"pull" if d["swing"] == "in" else u"push", C.PULL_DEPTH if d["swing"] == "in" else C.PUSH_DEPTH,
                C.PULL_LATCH if d["swing"] == "in" else C.PUSH_LATCH)
            mine = [c for c in rr.checks if c.ref.startswith(DOOR_REFS) or "door" in (c.keys or ()) or c.zone == "door"]
        else:
            inst = [i for i in sc.insts if i.key == key][0]
            f = getattr(inst, "found", None)
            self.txtCkName.Text = role_name(key) + (u"   (+{0} more selected)".format(more) if more > 0 else u"")
            self.txtCkKind.Text = KINDS.get(inst.kind, inst.kind) + (
                u"" if f is None or f.source == "tag" else u"  ·  recognized by its name")
            self.txtCkDims.Text = u'{0:g}" wide x {1:g}" deep, {2:g}"-{3:g}" AFF, on the {4} wall'.format(
                round(inst.w, 1), round(inst.d, 1), round(inst.z0, 1), round(inst.z1, 1), inst.wall or u"floor")
            zones = [z.label for z in inst.spr.zones]
            self.txtCkZones.Text = (u"Clearance: " + u"; ".join(zones)) if zones else u"No clearance of its own."
            mine = [c for c in rr.checks if key in (c.keys or ()) or c.zone == key]
        UC.fill(self, self.pnlCkSelChecks, mine)
        if not mine and not unk:
            self.pnlCkSelChecks.Children.Add(self._line(u"No rule for this item.", "grey"))
        self._fill_swap()

    # -- swap the selected element's family / type -------------------------------------------------
    def _fill_swap(self):
        doc = HOST_APP.doc
        e = doc.GetElement(_eid(self.focus)) if (doc is not None and self.focus is not None) else None
        if not isinstance(e, FamilyInstance) or e.Category is None:
            return
        cat_id = e.Category.Id
        cur = e.Symbol
        ptype = _placement(cur)
        syms = [s for s in FilteredElementCollector(doc).OfClass(FamilySymbol) if s.Category is not None
                and s.Category.Id == cat_id and _placement(s) == ptype]   # same host kind, or Revit refuses
        std = self._standard_for(doc, e)                # yours may attach another way: the tool replaces the element
        if std is not None and all(s.Id != std.Id for s in syms):
            syms.append(std)
        if len(syms) < 2:
            return
        syms.sort(key=lambda s: (s.FamilyName != cur.FamilyName, _sym_name(s).lower()))
        opts = [_Opt(B.eid_val(s.Id), _sym_name(s), s) for s in syms]
        self._filling = True
        try:
            self.cbCkSwap.ItemsSource = opts
            for i, o in enumerate(opts):
                if o.Key == B.eid_val(cur.Id):
                    self.cbCkSwap.SelectedIndex = i
            self.cbCkSwap.Tag = self.focus
        finally:
            self._filling = False
        in_group = e.GroupId != ElementId.InvalidElementId
        self.txtCkSwapHint.Text = (u"Picking one swaps this element's type in the model" +
                                   (u" (it is in a group: the group's other copies change too)." if in_group else u"."))
        self.pnlCkSwap.Visibility = Visibility.Visible

    def _standard_for(self, doc, e):
        """The type of your standard for a placed item (None: no standard, or not in the project)."""
        try:
            ST.sync(self.create.resources_dir)
            role = B.parse_tag(e)[1]
            if not any(role in ST.BY_NAME[n].item_keys or ST.BY_NAME[n].key == "light" for n in ST.current()):
                return None                             # nothing to read the restrooms for
            for _slot, rec, _mine, _all in PF.swappable(doc, [e.Id]):
                return PF.find_type(doc, rec["family"], rec["type"])
        except Exception:
            pass
        return None

    def _swap_picked(self, sender, args):
        if self._filling:
            return
        o = self.cbCkSwap.SelectedItem
        target = self.cbCkSwap.Tag
        if o is None or target is None:
            return

        def go():
            doc = HOST_APP.doc
            e = doc.GetElement(_eid(target))
            if e is None or e.Symbol.Id == o.symbol.Id:
                return
            if _placement(o.symbol) != _placement(e.Symbol):
                notes = []
                for slot, rec, mine, _all in PF.swappable(doc, [e.Id]):
                    PF.swap_placed(doc, slot, o.symbol, rec, mine, notes)
                return u" ".join(notes) or u"Swapped to {0}.".format(o.Label)
            t = Transaction(doc, u"ODI Restroom - swap {0}".format(o.Label))
            t.Start()
            try:
                if not o.symbol.IsActive:
                    o.symbol.Activate()
                e.ChangeTypeId(o.symbol.Id)
                if t.Commit() != TransactionStatus.Committed:
                    raise Exception(u"Revit refused the swap to {0}.".format(o.Label))
            except Exception:
                if t.GetStatus() == TransactionStatus.Started:
                    t.RollBack()
                raise
            return u"Swapped to {0}.".format(o.Label)
        self.run_in_revit(go, lambda txt, err: self.say(
            u"Could not swap: " + err if err else txt or u"", SV.FAIL if err else None))

    # -- display ---------------------------------------------------------------------------------
    def _show_error(self, title, detail):
        """Show a stopping error dialog on the UI thread, truncating very long details."""
        if getattr(self, "Dispatcher", None) is not None and not self.Dispatcher.CheckAccess():
            self.dispatch(self._show_error, title, detail)
            return
        body = (detail or u"").strip()
        if len(body) > 2500:
            body = body[:2500] + u"\n\n... (truncated; see Placed last on Create tab for full details)"
        forms.alert(body, title=title or u"ADA Restroom Error")

    def _set_status(self, text):
        self.txtRoom.Text = u"No room"
        self.txtStatus.Text = text
        self.pnlCkChecks.Children.Clear()
        self.txtCkChecks.Text = u"Checks"
        self.lbCkItems.Items.Clear()
        self.lbUnknown.Items.Clear()
        self.lbChanged.Items.Clear()
        self.btnEditLayout.Visibility = self.btnSelectWhole.Visibility = self.btnReconnect.Visibility = \
            self.btnRebuildSystems.Visibility = self.btnConnectExact.Visibility = Visibility.Collapsed
        self.plan.show(None)

    def _line(self, text, color=None, tag=None, bold=False):
        tb = TextBlock()
        tb.Text = text
        tb.TextWrapping = TextWrapping.Wrap
        tb.MaxWidth = 296
        if color is None:
            tb.SetResourceReference(TextBlock.ForegroundProperty, "KitText")
        elif color == "grey":
            tb.SetResourceReference(TextBlock.ForegroundProperty, "KitTextLight")
        else:                                           # a severity
            tb.Foreground = UT.sev_brush(color, UT.is_dark(self))
        tb.Tag = tag
        if bold:
            tb.FontWeight = FontWeights.SemiBold
        return tb

    @staticmethod
    def _size_change(rr):
        st = rr.settings or {}
        if not st.get("W") or (abs(st["W"] - rr.W) < 0.25 and abs(st["D"] - rr.D) < 0.25):
            return None
        return u"Walls: now {0} x {1}, placed {2} x {3}".format(
            C.fmt_ft_in(rr.W), C.fmt_ft_in(rr.D), C.fmt_ft_in(st["W"]), C.fmt_ft_in(st["D"]))

    def plan_data(self):
        rr = self.rr
        if getattr(rr, "multi", False):
            return MR.plan_data(rr, PV, CHECK_WALL_T)
        fr, sc = rr.frame, rr.scene
        f = PV.as_in_view(lambda u, v: RM.from_frame(fr, u, v))       # as the Revit view shows it
        co = rr.corridor
        corridor = None
        if co is not None:
            by_a = {}
            for a, z, hit, t_out in co["rays"]:
                cur = by_a.get(a, "none")
                if cur == "none" or (hit is not None and (cur is None or hit < cur)):
                    by_a[a] = hit
            typed = self.tbCorridor.Text.strip()
            if typed:
                label = u"CORRIDOR {0} (entered)".format(typed)
            elif co["depth"] is None:
                label = u"CORRIDOR open (nothing within {0})".format(C.fmt_ft_in(RS.RAY_RANGE))
            else:
                label = u"CORRIDOR {0} (measured)".format(C.fmt_ft_in(co["depth"]))
            corridor = {"depth": co["depth"], "label": label,
                        "rays": [(a, h, co["need"]) for a, h in sorted(by_a.items())]}
        ids = dict((id(i), i.elem_id) for i in sc.insts if i.elem_id is not None)
        ceiling = []
        for x in getattr(sc, "ceiling", None) or ():
            try:
                ceiling.append((x.u, x.v, x.key))
            except Exception:
                pass
        unknown = [((f_.box[0], f_.box[1], f_.box[2], f_.box[3]), f_.elem_id) for f_ in rr.unknown]
        return PV.PlanData(sc, f, boundary=rr.boundary, wall_t=CHECK_WALL_T, corridor=corridor, checks=rr.checks,
                           ceiling=ceiling, ids=ids, unknown=unknown)

    def render(self):
        rr = self.rr
        if rr is None:
            return
        if not rr.ok:
            self._set_status(rr.message)
            self.txtRoom.Text = rr.name or u"Room"
            return
        dw = rr.scene.door["wall"] if rr.scene.door is not None else "front"
        along, deep = (rr.W, rr.D) if dw in ("front", "back") else (rr.D, rr.W)
        self.txtRoom.Text = u"{0}   ·   {1} along the corridor x {2} deep   ·   {3:.1f} sf".format(
            rr.name, C.fmt_ft_in(along), C.fmt_ft_in(deep), rr.W * rr.D / 144.0)
        fails = [c for c in rr.checks if SV.of(c) == SV.FAIL]
        st = SV.headline(rr.checks) + (u"  " + fails[0].text if fails else u"")
        if rr.message:
            st += u"\n" + rr.message
        if rr.scene.door is None:
            st += u"\nNo door found in the room's walls."
        co = rr.corridor
        if self.tbCorridor.Text.strip():
            self.txtCorridorHow.Text = u"entered"
        elif co is not None:
            self.txtCorridorHow.Text = (u"measured: open" if co["depth"] is None else
                                        u"measured {0}".format(C.fmt_ft_in(co["depth"])))
        else:
            self.txtCorridorHow.Text = u"blank = measure"
        self.txtStatus.Text = st
        self.txtStatus.Foreground = UT.sev_brush(SV.worst(rr.checks), UT.is_dark(self))
        self.txtCkChecks.Text = SV.headline(rr.checks)
        show = Visibility.Visible if self.restroom is not None else Visibility.Collapsed
        self.btnEditLayout.Visibility = self.btnSelectWhole.Visibility = self.btnReconnect.Visibility = \
            self.btnRebuildSystems.Visibility = show
        self.btnConnectExact.Visibility = Visibility.Collapsed if getattr(rr, "multi", False) else Visibility.Visible
        self.expChanged.Visibility = show

        self._filling = True
        try:
            UC.fill(self, self.pnlCkChecks, rr.checks, on_pick=self._check_picked)
            self.lbCkItems.Items.Clear()
            bad = PV.failing(rr.checks)[0]
            listed = [i for i in rr.scene.insts if not i.other and (not getattr(rr, "multi", False) or i.label)]
            for inst in sorted(listed, key=lambda i: (i.kind != SP.FIXTURE, i.key)):
                f = getattr(inst, "found", None)
                how = u"" if f is None or f.source == "tag" else u"  (by name)"
                self.lbCkItems.Items.Add(self._line(u"{0}{1}  -  {2}{3}".format(
                    u"✗ " if inst.key in bad else u"", role_name(inst.key), f.label if f is not None else u"", how),
                    SV.FAIL if inst.key in bad else None, inst.elem_id))
            self.lbChanged.Items.Clear()
            for key, what, eid in rr.changes:
                self.lbChanged.Items.Add(self._line(u"{0}: {1}".format(role_name(key), what) if key else what,
                                                    None, eid))
            size = self._size_change(rr)
            if size:
                self.lbChanged.Items.Add(self._line(size))
            n = self.lbChanged.Items.Count
            self.txtChanged.Text = u"{0} since it was placed".format(n) if n else (
                u"Nothing since it was placed." if rr.settings else
                u"Placed by an earlier version: nothing was noted to compare with. Update it once to start.")
            self.lbUnknown.Items.Clear()
            for f in rr.unknown:
                self.lbUnknown.Items.Add(self._line(u"{0}: {1}".format(f.category, f.label), SV.WARN, f.elem_id))
            self.txtUnknown.Text = u"Not recognized ({0})".format(len(rr.unknown)) if rr.unknown else u"None."
        finally:
            self._filling = False
        self.plan.show(self.plan_data(), self._plan_ids())
        self.show_selected()


def launch(resources_dir, prefer=None):
    """Ribbon button entry: open the window (or bring it up, odishared.ui.window.launch) on the tab that fits the
    selection (or the tab named by `prefer`)."""
    made = []

    def make():
        win = RestroomApp(resources_dir)
        events.handle("doc-changed")(win.on_doc_changed)
        events.handle("view-activated", "doc-closed")(win.on_context_changed)
        if not HOST_APP.is_older_than(2023):
            events.handle("selection-changed")(win.on_selection_changed)
        win.route(first=True, prefer=prefer)
        made.append(win)
        return win
    win = UW.launch(ENVVAR_KEY, make)
    if win is not None and not made:
        try:
            win.route(prefer=prefer)
        except Exception:
            pass
    return win
