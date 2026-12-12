# -*- coding: utf-8 -*-
"""Build the domestic water network (cold and hot) of a row of restrooms as connected Revit pipes and fittings.

Like dwv.py it works from what is in the model: the row's restrooms are read back, and each fixture's cold and hot
water connectors give where its branch ends. supplymath.plan() lays the network out and sizes it; this module draws
it with the project's water pipe type (its routing preferences give the elbows and tees), connects the branches to
the fixtures, gives the pipes the Domestic Cold / Hot Water system types, and tags everything ROLE=sup_* with the rid
of the row's first room, so it can be removed and rebuilt when the row changes. The mains end open at the row's
feed end, for the building supply."""

from Autodesk.Revit.DB import BuiltInCategory, ElementId, FamilyInstance, FilteredElementCollector, XYZ

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import dwv as DWV
from adarestroom import supplymath as S

IN = B.IN
ROLE = "sup_"
SPECS = {"wc": C.WATER_CLOSETS, "lav": C.LAVATORIES, "urinal": C.URINALS}
WANT = {"cw": "DomesticColdWater", "hw": "DomesticHotWater"}


def _spec(info, role):
    opts = SPECS.get(role)
    if not opts:
        return None
    key = (info.settings or {}).get(role)
    for o in opts:
        if o.Key == key:
            return o
    return opts[0]


def water_connectors(inst):
    """{'cw' / 'hw': Connector} of a fixture's open-or-not domestic water connectors."""
    out = {}
    for c in DWV._connectors(inst):
        try:
            k = str(c.PipeSystemType)
        except Exception:
            continue
        for key, want in WANT.items():
            if k == want and key not in out:
                out[key] = c
    return out


def gather(doc, row, rf, p_main):
    """[supplymath.Fixture], {fixture key: {key: Connector}}, notes, for one row."""
    fixtures, cons, notes, count = [], {}, [], {}
    for inf in row:
        t = inf.t or 0.0
        for mid in inf.member_ids:
            e = doc.GetElement(mid)
            if not isinstance(e, FamilyInstance):
                continue
            role = B.parse_tag(e)[1]
            spec = _spec(inf, role)
            if spec is None:
                continue
            wc = water_connectors(e)
            if not wc:
                if spec.cw:
                    notes.append(u"{0} has no water connector: no branch drawn to it.".format(DWV._name(e.Symbol)))
                continue
            count[role] = count.get(role, 0) + 1
            key = u"{0}{1}".format(DWV.SHORT.get(role, role).lower(), count[role])
            con, branch = {}, {}
            for k, c in wc.items():
                size = spec.cw if k == "cw" else spec.hw
                if not size:
                    continue
                into = c.CoordinateSystem.BasisZ                  # points out of the fixture, into the wall
                dw = XYZ(into.X, into.Y, 0.0)
                if dw.GetLength() < 0.5:                          # a connector facing down / up: riser on the spot
                    riser = rf.apz(c.Origin)[:2]
                else:
                    dw = dw.Normalize()
                    s, found = DWV._wall_center_offset(doc, c.Origin, dw, 0.5, t + B.DEFAULT_CHASE_IN / 2.0)
                    riser = rf.apz(c.Origin.Add(dw.Multiply(s * IN)))[:2]
                con[k] = (rf.apz(c.Origin), riser)
                branch[k] = max(size, round(c.Radius * 24.0 * 4.0) / 4.0)
            if con:
                fixtures.append(S.Fixture(key, con, spec.wsfu, spec.wsfu_h, branch, spec.flush_valve))
                cons[key] = dict((k, wc[k]) for k in con)
    return fixtures, cons, notes


def setup(doc, notes):
    """Inside a transaction. {ptype, cw, hw, sizes} or None."""
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    from Autodesk.Revit.DB.Plumbing import PipingSystemType
    ptype, systems = B._pipe_setup(doc)
    if ptype is None:
        notes.append(u"Water network skipped: no Pipe Type in the project (load a plumbing template).")
        return None
    for key, cls, nm in (("cw", MSC.DomesticColdWater, "Domestic Cold Water"),
                         ("hw", MSC.DomesticHotWater, "Domestic Hot Water")):
        if key not in systems:
            try:
                systems[key] = PipingSystemType.Create(doc, cls, nm).Id
                notes.append(u"Piping system type {0} created.".format(nm))
            except Exception as ex:
                notes.append(u"Piping system type {0} missing and not created: {1}".format(nm, ex))
                return None
    return {"ptype": ptype, "cw": systems["cw"], "hw": systems["hw"], "sizes": set()}


def remove_network(doc, rids):
    """Delete the water network elements tagged with one of rids. Returns the count."""
    from System.Collections.Generic import List
    from Autodesk.Revit.DB import ElementMulticategoryFilter
    rids = set(r for r in rids if r)
    cats = List[BuiltInCategory]([BuiltInCategory.OST_PipeCurves, BuiltInCategory.OST_PipeFitting])
    ids = [e.Id for e in FilteredElementCollector(doc).WherePasses(ElementMulticategoryFilter(cats))
           .WhereElementIsNotElementType()
           if (B.parse_tag(e)[1] or "").startswith(ROLE) and B.parse_tag(e)[0] in rids]
    if ids:
        ids += [o.Id for o in DWV._auto_fittings(doc, ids)]
        doc.Delete(List[ElementId](ids))
    return len(ids)


def remove_stubs(doc, rids):
    """The loose CW / HW stubs earlier versions drew per fixture (roles cw_* / hw_*). Returns the count."""
    from System.Collections.Generic import List
    rids = set(r for r in rids if r)
    ids = [e.Id for e in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_PipeCurves)
           .WhereElementIsNotElementType()
           if (B.parse_tag(e)[1] or "").startswith(("cw_", "hw_")) and B.parse_tag(e)[0] in rids]
    if ids:
        doc.Delete(List[ElementId](ids))
    return len(ids)


def build_row(doc, row, opt, ties=None):
    """Draw one row's network. Inside a transaction. Returns {ids, plan, notes, failed}. ties: {'cw' / 'hw':
    tie-in dict}: the main's feed end is routed there (tiein)."""
    ties = ties or {}
    notes = []
    rf, _fx, kw, gnotes, ref = DWV.gather(doc, row, opt.get("ceiling_h", 96.0))
    fixtures, cons, fnotes = gather(doc, row, rf, kw["p_main"])
    notes += [n for n in gnotes if n.startswith(u"No wall behind")] + fnotes
    feed = "hi" if opt.get("outlet") == "hi" else "lo"
    reach = {}
    for k, t in (ties or {}).items():                    # the main starts out at the tie-in, never past it
        if t:
            reach[k] = rf.apz(XYZ(*t["pt"]))[0]
    pl = S.plan(fixtures, kw["p_main"], opt.get("ceiling_h", 96.0), kw["a_lo"], kw["a_hi"], feed, reach)
    ss = setup(doc, notes)
    if ss is None or not pl.runs:
        if not pl.runs:
            notes.append(u"No fixture has a water connector: no water network.")
        return {"ids": [], "plan": pl, "notes": notes, "failed": []}
    net = DWV.Net(doc, rf, ss, ref.rid, notes)
    ends = dict(((k, f), at) for k, at, f in pl.ends)
    pipes = []
    for i, (key, a, b, dia, role) in enumerate(pl.runs):
        # the last piece of a branch ends on the fixture's connector: Revit connects it
        hit = [f for (k, f), at in ends.items() if k == key and max(abs(x - y) for x, y in zip(at, b)) < 0.05]
        b2 = cons[hit[0]][key] if hit and not cons[hit[0]][key].IsConnected else b
        try:
            pipes.append(net.pipe(key, a, b2, dia, ROLE + key + "_" + role[4:]))
        except Exception as ex:
            net.failed.append(u"{0} pipe at {1}: {2}".format(key.upper(), DWV._fmt(a), ex))
            pipes.append(None)
    doc.Regenerate()
    for kind, key, at, role, idx in pl.joints:
        got = [pipes[i] if i is not None else None for i in idx]
        tag = ROLE + key + "_" + role[4:]
        if None in got:
            net.failed.append(u"{0} {1} at {2}: a piece is missing".format(key.upper(), kind, DWV._fmt(at)))
        elif kind == "elbow":
            net.elbow(got[0], got[1], at, tag)
        else:
            net.tee(got[0], got[1], got[2], at, tag)
    doc.Regenerate()
    if ties:
        from adarestroom import tiein as TI
        for key, at in pl.feed.items():
            t = ties.get(key)
            if not t:
                continue
            start = TI.open_end_near(doc, rf.xyz(at), net.ids)
            dia = max([r[3] for r in pl.runs if r[0] == key and r[4] == "sup_main"] or [1.0])
            TI.to_tie(net, start, t, key, dia, ROLE + key + "_main")
        doc.Regenerate()
    for o in DWV._auto_fittings(doc, net.ids):
        net.keep(o, ROLE + "reducer")
    from Autodesk.Revit.DB.Plumbing import Pipe
    for i in net.ids:
        e = doc.GetElement(i)
        if isinstance(e, Pipe):
            k = (B.parse_tag(e)[1] or "")[len(ROLE):len(ROLE) + 2]
            try:
                e.SetSystemType(ss[k])
            except Exception:
                pass
    left = [f for f, cc in cons.items() for k, c in cc.items() if not c.IsConnected]
    if left:
        net.failed.append(u"not connected to the fixture: " + u", ".join(sorted(set(left))))
    return {"ids": net.ids, "plan": pl, "notes": notes, "failed": net.failed}


def build(doc, restroom_ids, opt):
    """Own transaction. Builds (or rebuilds) the water network of every row containing one of the restrooms.
    opt: ceiling_h, outlet ('lo' / 'hi': the feed end; the drains' outlet end by default)."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    from adarestroom import pipetypes as PT
    from adarestroom import tiein as TI
    type_notes = []
    if opt.get("app") is not None:
        PT.ensure(doc, opt["app"], type_notes, (PT.WATER,))  # outside the transaction (opens the template)
    infos = DWV._infos(doc)
    rows = DWV.row_infos(doc, infos, [B.eid_val(g) for g in restroom_ids])
    results = []
    t = Transaction(doc, "ODI domestic water network")
    t.Start()
    try:
        for row in rows:
            R = TI.Row(doc, row, opt.get("extra_rids") or ())
            pnotes = list(type_notes)
            ties, n_del, kept = TI.purge(doc, R, ("cw", "hw"), pnotes)
            rids = list(R.rids)
            remove_network(doc, rids)
            remove_stubs(doc, rids)
            r = build_row(doc, row, opt, dict((k, v) for k, v in ties.items() if v))
            fin = TI.finish(doc, R, ("cw", "hw"), pnotes)
            r["notes"] = pnotes + r["notes"]
            r.update(purged=n_del, kept=kept, clean=fin["clean"], clean_lines=fin["lines"], names=fin["names"])
            results.append(r)
        t.Commit()
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        raise
    return results


def report(r):
    pl = r["plan"]
    lines = [u"  " + x for x in pl.lines]
    lines += [u"  check: " + x for x in pl.problems]
    lines.append(u"  {0} pipes / fittings placed (ODI Item Key sup_*); CW {1:.0f} ft, HW {2:.0f} ft. The mains end open "
                 u"at the row's end for the building supply.".format(
                     len(r["ids"]), S.total_length_ft(pl, "cw"), S.total_length_ft(pl, "hw")))
    if r.get("purged"):
        lines.append(u"  {0} removed first, up to the tie-ins.".format(r["purged"]))
    if r.get("clean_lines"):
        lines.append(u"  Clean result:")
        lines += [u"  " + x for x in r["clean_lines"]]
    lines += [u"  - " + n for n in r["notes"]]
    lines += [u"  Not connected: " + x for x in r["failed"]]
    return lines
