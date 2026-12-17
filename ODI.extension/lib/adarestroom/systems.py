# -*- coding: utf-8 -*-
"""The restroom's pipes, ducts, conduit and circuits as the window sees them: what is asked for, building or updating
them (roughin + elec), what stands now and where each system is cut off. One path for Place, Update and the Check tab's
Update systems: only what changed is drawn again. (Revit / IronPython.)"""

import traceback

from Autodesk.Revit.DB import Transaction, XYZ
from Autodesk.Revit.DB.Plumbing import Pipe
from Autodesk.Revit.DB.Mechanical import Duct

from odishared.ui import severity as SV

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import dwv as DWV
from adarestroom import elec as ELEC
from adarestroom import roughin as RI
from adarestroom import roughmath as R
from adarestroom import systemaudit as SA
from adarestroom import tiein as TI

# which settings box asks for which systems, and the audit's name for them
ASKED = (("chkDwv", "dwv", ("san",)), ("chkPipes", "water", ("cw", "hw")), ("chkHvacDuct", "hvac", ("exh", "sup")),
         ("chkConduit", "elec", ("el",)))
ORDER = ("san", "cw", "hw", "exh", "sup", "el")
CUT = RI.PIPES + tuple(RI.DUCTS)           # the systems with a cut-off (conduit stubs up into the ceiling)


class Lines(list):
    """Result lines for the window; ok: nothing in them is left to fix."""
    ok = True


def _opt(options, key):
    return next((o for o in options if o.Key == key), None)


def options(st):
    """roughin.build options from saved settings (createtab.save_store, or a placed restroom's)."""
    try:
        inv = abs(float((st.get("tbInvert") or u"").strip() or 0.0))
    except (ValueError, AttributeError):
        inv = 0.0
    ch, sl = _opt(C.CEILING_HEIGHTS, st.get("ceiling_h")), _opt(C.DWV_SLOPES, st.get("dwv_slope"))
    return {"outlet": st.get("dwv_outlet") or "hi", "invert": inv or None, "slope": sl.slope if sl is not None else 0.25,
            "flow": st.get("flow_world"), "flow_lead": st.get("flow_lead") or [], "ceiling_h": ch.inches if ch is not None else 96.0,
            "pipe_type": st.get("dwv_pipe_type") or None, "cw_pipe_type": st.get("cw_pipe_type") or None,
            "hw_pipe_type": st.get("hw_pipe_type") or None, "duct_type": st.get("duct_type") or None,
            "conduit_type": st.get("conduit_type") or None}


def wanted(st, actions=None):
    """The systems the settings ask for. actions: {audit discipline: systemaudit action}: what stands in a room that
    was there already is kept or left out."""
    out = []
    for box, disc, systems in ASKED:
        act = (actions or {}).get(disc)
        if st.get(box) and act not in (SA.ACTION_SKIP, SA.ACTION_KEEP_TIEIN, SA.ACTION_CONNECT_EXACT):
            out += systems
    return tuple(s for s in ORDER if s in out)


def circuit_options(st, action=None):
    """elec.build options, or None when no circuits are asked for. Without an action the circuits that fit are kept."""
    if not st.get("chkElecCircuits") or action == SA.ACTION_SKIP:
        return None
    panel = st.get("elec_panel")
    return {"action": action or SA.ACTION_KEEP_TIEIN, "panel_id": int(panel) if panel else None}


def build(doc, restroom_ids, opt, systems, circuits=None, extra_rids=None):
    """Bring the systems of the rows holding these restrooms up to date. circuits: None, or elec.build options. Returns
    Lines."""
    lines = Lines()
    if systems:
        lines.append(u"Pipes, ducts and conduit:")
        try:
            for r in RI.build(doc, restroom_ids, dict(opt, systems=systems), extra_rids):
                lines.extend(RI.report(r))
                lines.ok = lines.ok and r["ok"]
        except Exception as ex:
            lines.ok = False
            lines.extend([u"  Fix: not updated, the model is as it was ({0})".format(ex), traceback.format_exc()])
    if circuits is not None:
        lines.append(u"Circuits:")
        try:
            for r in ELEC.build(doc, restroom_ids, dict(circuits, want_circuits=True, want_conduit=False,
                                                        ceiling_h=opt["ceiling_h"])):
                lines.extend(ELEC.report(r))
                lines.ok = lines.ok and not r.get("failed")
        except Exception as ex:
            lines.ok = False
            lines.extend([u"  Fix: circuits not updated ({0})".format(ex), traceback.format_exc()])
    return lines


# ---------------------------------------------------------------------------
# What stands now, and where it is cut off
# ---------------------------------------------------------------------------
def row_of(doc, gid):
    """tiein.Row of the row holding the restroom whose frame is gid."""
    rows = DWV.row_infos(doc, DWV._infos(doc), [B.eid_val(gid)])
    if not rows:
        raise ValueError(u"The restroom's frame could not be read back.")
    return TI.Row(doc, rows[0])


class State(object):
    """One system of a row: key, name, count (pieces), text, sev, ids; chosen: a cut-off picked and not built yet."""

    def __init__(self, key, name, count, text, sev, ids, chosen):
        self.key, self.name, self.count, self.text, self.sev, self.ids, self.chosen = \
            key, name, count, text, sev, ids, chosen


def states(doc, gid):
    """[State] of the row holding the restroom whose frame is gid. Read only."""
    row = row_of(doc, gid)
    stored, out = row.stored(), []
    for s in ORDER:
        els = RI._own(doc, row, s)
        ids = [int(B.eid_val(e.Id)) for e in els]
        t = stored.get(s) or {}
        want, chosen = t.get("want"), False
        if not els:
            txt, sev = u"not drawn", None
        elif s not in CUT:
            txt, sev = u"stubbed up above the ceiling", SV.OK
        else:
            at = t.get("end") or t.get("pt")
            on = at is not None and RI.goes_on(doc, XYZ(*at), RI._domain(s), [e.Id for e in els], True) is not None
            dia = u" {0}".format(B.C.fmt_pipe(t["dia"])) if t.get("dia") else u""
            txt, sev = (u"{0}, joined to yours at its cut-off".format(dia.strip()), SV.OK) if on else \
                (u"{0}, open at its cut-off".format(dia.strip()), None)
            txt = txt.lstrip(u", ")
        if want:
            chosen = True
            txt += u"; next update: " + (u"to the end you picked" if want.get("pt") else u"back to the row's end")
            sev = SV.WARN
        out.append(State(s, R.LABEL[s], len(els), txt, sev, ids, chosen))
    return out


def picked(doc, gid, s, element, pt):
    """Choose the open end of `element` nearest pt (XYZ) as the cut-off of system s; the next update runs to it. None:
    back to the end of the row. One undo step."""
    row = row_of(doc, gid)
    con = None
    if element is not None:
        if B.parse_tag(element)[0] in row.rids:
            raise ValueError(u"That piece is the restroom's own: pick one of yours.")
        con = RI.open_end(element, s, pt)
    with Transaction(doc, "ODI restroom: cut-off of " + R.LABEL[s].lower()) as t:
        t.Start()
        RI.set_cut(doc, row, s, con)
        t.Commit()


def can_pick(element, s):
    """Selection filter: a pipe or pipe fitting for a pipe system, a duct or duct fitting for a duct."""
    if element is None:
        return False
    if isinstance(element, Pipe):
        return s in RI.PIPES
    if isinstance(element, Duct):
        return s in RI.DUCTS
    return any(c.Domain == RI._domain(s) and not c.IsConnected for c in DWV._connectors(element))
