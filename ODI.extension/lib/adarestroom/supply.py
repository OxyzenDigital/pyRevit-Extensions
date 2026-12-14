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
from adarestroom import plumbing as P
from adarestroom import supplymath as S

IN = B.IN
ROLE = "sup_"
SPECS = {"wc": C.WATER_CLOSETS, "lav": C.LAVATORIES, "urinal": C.URINALS}
WANT = {"cw": "DomesticColdWater", "hw": "DomesticHotWater"}
MAIN_Z_OFFSETS = (0.0, -3.0, -6.0)  # inches; stay at least 12 inches above the specified ceiling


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
    """Return fixtures, their connectors, notes and missing-connector errors for one row."""
    fixtures, cons, notes, errors, count = [], {}, [], [], {}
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
            missing = [k.upper() for k, size in (("cw", spec.cw), ("hw", spec.hw)) if size and k not in wc]
            if missing:
                errors.append(u"{0} is missing required {1} connector(s).".format(
                    DWV._name(e.Symbol), u" / ".join(missing)))
            if not wc:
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
    return fixtures, cons, notes, errors


PRIMER = 0.5                    # in: trap primer line (IPC 1002.4)
PRIMER_ROLE = ROLE + "cw_primer"


def floor_drains(doc, row):
    out = []
    for inf in row:
        for mid in inf.member_ids:
            e = doc.GetElement(mid)
            if isinstance(e, FamilyInstance) and (B.parse_tag(e)[1] or "").startswith("floor_drain"):
                out.append(e)
    return out


def _vertical_riser(doc, con, depth=5):
    """The vertical cold-water pipe feeding a fixture connector: walked out from the connector through the pipes
    and fittings joined to it (never through a fixture). Pipe or None."""
    from Autodesk.Revit.DB.Plumbing import Pipe
    fit = (B.eid_val(ElementId(BuiltInCategory.OST_PipeFitting)), B.eid_val(ElementId(BuiltInCategory.OST_PipeAccessory)))
    seen = set([B.eid_val(con.Owner.Id)])
    todo = [(r.Owner, 0) for r in con.AllRefs if r.Owner is not None]
    while todo:
        e, d = todo.pop(0)
        if B.eid_val(e.Id) in seen or d > depth:
            continue
        seen.add(B.eid_val(e.Id))
        if isinstance(e, Pipe):
            try:
                crv = e.Location.Curve
                if abs(crv.Direction.Z) > 0.99 and crv.Length > 10.0 * IN:
                    return e
            except Exception:
                pass
        elif not (e.Category is not None and B.eid_val(e.Category.Id) in fit):
            continue
        for c in DWV._connectors(e):
            for r in c.AllRefs:
                o = r.Owner
                if o is not None and o.Id != e.Id and B.eid_val(o.Id) not in seen and \
                        (isinstance(o, Pipe) or (o.Category is not None and B.eid_val(o.Category.Id) in fit)):
                    todo.append((o, d + 1))
    return None


def _primer_end(fd):
    """(connector, None) of the floor drain's primer connection, or (None, point at its body)."""
    c = water_connectors(fd).get("cw")
    if c is not None:
        return c, None
    p = fd.Location.Point if hasattr(fd.Location, "Point") else None
    return None, p


def primer(doc, net, rf, fd, lav_cws, notes):
    """Trap primer (IPC 1002.4): a tee on the cold-water riser of the nearest lavatory, 1/2" down below the floor,
    across under the floor drain and into its primer connection, joined all the way."""
    from Autodesk.Revit.DB.Plumbing import PlumbingUtils
    con, body = _primer_end(fd)
    goal = con.Origin if con is not None else body
    if goal is None or not lav_cws:
        notes.append(u"Floor drain: no lavatory cold water to take the trap primer from - add it by hand.")
        return
    lav = min(lav_cws, key=lambda c: (c.Origin.X - goal.X) ** 2 + (c.Origin.Y - goal.Y) ** 2)
    riser = _vertical_riser(doc, lav)
    if riser is None:
        net.failed.append(u"trap primer: the lavatory's cold-water riser was not found")
        return
    crv = riser.Location.Curve
    lo = crv.GetEndPoint(0) if crv.GetEndPoint(0).Z < crv.GetEndPoint(1).Z else crv.GetEndPoint(1)
    tap = XYZ(lo.X, lo.Y, lo.Z + 6.0 * IN)
    try:
        new_id = PlumbingUtils.BreakCurve(doc, riser.Id, tap)
    except Exception as ex:
        net.failed.append(u"trap primer: riser not cut for the tee ({0})".format(ex))
        return
    doc.Regenerate()
    upper, lower = riser, doc.GetElement(new_id)
    if lower is not None:
        net.keep(lower, B.parse_tag(riser)[1] or ROLE + "cw_branch")
    # out of the riser toward the drain, along the room's axes
    d = goal.Subtract(tap)
    ax = rf.A if abs(d.DotProduct(rf.A)) >= abs(d.DotProduct(rf.P)) else rf.P
    ax = ax if d.DotProduct(ax) >= 0 else ax.Negate()
    b1 = tap.Add(ax.Multiply(4.0 * IN))
    floor_z = rf.level.Elevation if hasattr(rf, "level") and rf.level is not None else 0.0
    zl = min(goal.Z - 3.0 * IN, floor_z - 6.0 * IN)
    pts = [tap, b1, XYZ(b1.X, b1.Y, zl)]
    other = rf.P if ax.IsAlmostEqualTo(rf.A) or ax.IsAlmostEqualTo(rf.A.Negate()) else rf.A
    rest = goal.Subtract(pts[-1])
    pts.append(pts[-1].Add(ax.Multiply(rest.DotProduct(ax))))
    pts.append(pts[-1].Add(other.Multiply(goal.Subtract(pts[-1]).DotProduct(other))))
    pts.append(goal)
    clean = [pts[0]]
    for q in pts[1:]:
        if q.DistanceTo(clean[-1]) > 0.5 * IN:
            clean.append(q)
    k = 1                                          # drop the middle of straight runs
    while k < len(clean) - 1:
        u = clean[k].Subtract(clean[k - 1]).Normalize()
        v = clean[k + 1].Subtract(clean[k]).Normalize()
        if u.IsAlmostEqualTo(v):
            clean.pop(k)
        else:
            k += 1
    pipes = []
    for i in range(1, len(clean)):
        p = net.pipe("cw", clean[i - 1], clean[i], PRIMER, PRIMER_ROLE)
        pipes.append(p)
        if p is None:
            net.failed.append(u"trap primer: a piece was not drawn")
            return
    doc.Regenerate()
    try:
        doc.Create.NewTeeFitting(DWV._near(upper, tap), DWV._near(lower, tap), DWV._near(pipes[0], tap))
    except Exception as ex:
        net.failed.append(u"trap primer: tee on the lavatory riser not placed ({0})".format(ex))
    for i in range(1, len(pipes)):
        net.elbow_at(pipes[i - 1], pipes[i], clean[i], PRIMER_ROLE)
    if con is not None:
        try:
            DWV._near(pipes[-1], goal).ConnectTo(con)
        except Exception as ex:
            net.failed.append(u"trap primer: not joined to the floor drain ({0})".format(ex))
    else:
        notes.append(u"Floor drain {0} has no primer connection: the primer line ends at its body - join it "
                     u"by hand.".format(DWV._name(fd.Symbol)))


def _routing_part(doc, ptype, group, size):
    from Autodesk.Revit.DB import RoutingCondition, RoutingConditions, RoutingPreferenceErrorLevel
    conditions = RoutingConditions(getattr(RoutingPreferenceErrorLevel, "None"))
    conditions.AppendCondition(RoutingCondition(size * IN))
    return doc.GetElement(ptype.RoutingPreferenceManager.GetMEPPartId(group, conditions))


def _propex(elem):
    if elem is None:
        return False
    label = (getattr(elem, "FamilyName", "") + " " + DWV._name(elem)).upper()
    return "UPONOR" in label and "PROPEX" in label


def _water_type(doc, key, sizes, notes):
    from Autodesk.Revit.DB import RoutingPreferenceRule, RoutingPreferenceRuleGroupType as G
    from Autodesk.Revit.DB.Plumbing import PipeSegment, PipeType
    color = "BLUE" if key == "cw" else "RED"
    types = list(FilteredElementCollector(doc).OfClass(PipeType))
    variant_name = u"ODI - Uponor AquaPEX {0} - ProPEX".format(color.title())
    variants = [pt for pt in types if DWV._name(pt) == variant_name]
    candidates = [pt for pt in types if all(word in DWV._name(pt).upper()
                  for word in ("UPONOR", "AQUAPEX", color)) and DWV._name(pt) != variant_name]
    if len(candidates) != 1:
        raise ValueError(u"{0}: expected one Uponor AquaPEX {1} pipe type; found {2}. "
                         u"Load or identify the intended type.".format(key.upper(), color.lower(), len(candidates)))
    base = candidates[0]
    groups = ((G.Elbows, u"elbow"), (G.Junctions, u"tee"), (G.Transitions, u"transition"))
    missing = [g for g, _label in groups if any(not _propex(_routing_part(doc, base, g, d)) for d in sizes)]
    pt = base
    if missing:
        if variants:
            pt = variants[0]
        else:
            replacements = []
            for group in missing:
                options = [e for e in DWV._rules(doc, base, group) if _propex(e)]
                ids = dict((B.eid_val(e.Id), e.Id) for e in options)
                if len(ids) != 1:
                    raise ValueError(u"{0}: no unique Uponor ProPEX fitting in {1} routing preferences.".format(
                        key.upper(), DWV._name(base)))
                replacements.append((group, list(ids.values())[0]))
            pt = base.Duplicate(variant_name)
            for group, part_id in replacements:
                pt.RoutingPreferenceManager.AddRule(group, RoutingPreferenceRule(part_id, "ODI ProPEX"), 0)
            notes.append(u'Using "{0}", a copy of "{1}" with ProPEX fittings prioritized; the original is unchanged.'
                         .format(variant_name, DWV._name(base)))
    for size in sizes:
        standard = next((x for x in P.AQUAPEX if abs(x[0] - size) < 1e-6), None)
        if standard is None:
            raise ValueError(u'{0}: {1:g}" is not a documented AquaPEX {2} size.'.format(key.upper(), size, color.lower()))
        segment = _routing_part(doc, pt, G.Segments, size)
        label = DWV._name(segment).upper() if segment is not None else ""
        if not isinstance(segment, PipeSegment) or not all(x in label for x in ("UPONOR", "AQUAPEX", color)):
            raise ValueError(u'{0}: the {1:g}" routing segment is not Uponor AquaPEX {2}.'.format(
                key.upper(), size, color.lower()))
        actual = [s for s in segment.GetSizes() if abs(s.NominalDiameter / IN - size) < 0.001]
        if not actual or abs(actual[0].InnerDiameter / IN - standard[1]) > 0.01 or \
                abs(actual[0].OuterDiameter / IN - standard[2]) > 0.01:
            raise ValueError(u'{0}: the {1:g}" segment dimensions do not match the AquaPEX submittal.'.format(
                key.upper(), size))
        for group, label in groups:
            if not _propex(_routing_part(doc, pt, group, size)):
                raise ValueError(u'{0}: no Uponor ProPEX {1} is selected for {2:g}".'.format(key.upper(), label, size))
    return pt


def setup(doc, notes, plan, needs_primer=False):
    """Inside a transaction. Resolve validated hot and cold AquaPEX types and system IDs."""
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    from Autodesk.Revit.DB.Plumbing import PipingSystemType
    _ptype, systems = B._pipe_setup(doc)
    sizes = dict((key, set(r[3] for r in plan.runs if r[0] == key)) for key in S.KEYS)
    if needs_primer:
        sizes["cw"].add(PRIMER)
    ptypes = dict((key, _water_type(doc, key, sorted(values), notes)) for key, values in sizes.items() if values)
    for key, cls, nm in (("cw", MSC.DomesticColdWater, "Domestic Cold Water"),
                         ("hw", MSC.DomesticHotWater, "Domestic Hot Water")):
        if key not in ptypes:
            continue
        if key not in systems:
            try:
                systems[key] = PipingSystemType.Create(doc, cls, nm).Id
                notes.append(u"Piping system type {0} created.".format(nm))
            except Exception as ex:
                notes.append(u"Piping system type {0} missing and not created: {1}".format(nm, ex))
                return None
    return {"ptypes": ptypes, "cw": systems.get("cw"), "hw": systems.get("hw"), "sizes": sizes}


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


def build_row(doc, row, opt, ties=None, main_z_offset=0.0):
    """Draw one row's network. Inside a transaction. Returns {ids, plan, notes, failed}. ties: {'cw' / 'hw':
    tie-in dict}: the main's feed end is routed there (tiein)."""
    ties = ties or {}
    notes = []
    rf, _fx, kw, gnotes, ref = DWV.gather(doc, row, opt.get("ceiling_h", 96.0))
    fixtures, cons, fnotes, connector_errors = gather(doc, row, rf, kw["p_main"])
    notes += [n for n in gnotes if n.startswith(u"No wall behind")] + fnotes
    if connector_errors:
        raise ValueError(u"Water network not built: " + u"; ".join(connector_errors))
    feed = S.feed_side(opt.get("outlet"), opt.get("flow"), (rf.A.X, rf.A.Y), (rf.P.X, rf.P.Y))
    reach = {}
    for k, t in (ties or {}).items():                    # the main starts out at the tie-in, never past it
        if t:
            reach[k] = rf.apz(XYZ(*t["pt"]))[0]
    pl = S.plan(fixtures, kw["p_main"], opt.get("ceiling_h", 96.0), kw["a_lo"], kw["a_hi"], feed, reach,
                main_z_offset=main_z_offset)
    if pl.problems:
        raise ValueError(u"Water network not built: " + u"; ".join(pl.problems))
    clashes = S.clearance_errors(pl)
    if clashes:
        return {"ids": [], "plan": pl, "notes": notes, "failed": clashes, "clashes": clashes}
    drains = floor_drains(doc, row)
    if drains:
        raise ValueError(u"Water network not built: floor drain trap protection requires a suitable primer device "
                         u"or other approved trap-seal protection; a direct water connection is not a primer.")
    ss = setup(doc, notes, pl, bool(drains))
    if ss is None or not pl.runs:
        if not pl.runs:
            notes.append(u"No fixture has a water connector: no water network.")
        failed = [u"Water pipe or system type setup failed: " + u"; ".join(notes)] if ss is None else []
        return {"ids": [], "plan": pl, "notes": notes, "failed": failed}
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
    for fd in drains:
        primer(doc, net, rf, fd, [c["cw"] for k, c in cons.items() if k.startswith("lav") and "cw" in c], notes)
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
    clashes = []
    if not net.failed:
        from adarestroom import pipeclash as PC
        clashes = PC.check(doc, net.ids)
        net.failed += clashes
    return {"ids": net.ids, "plan": pl, "notes": notes, "failed": net.failed, "clashes": clashes}


def build_clear_row(doc, row, opt, ties):
    """Try bounded main elevations in rollbackable trials; commit only a pipe-clear result."""
    from Autodesk.Revit.DB import SubTransaction, TransactionStatus
    attempts = []
    for offset in MAIN_Z_OFFSETS:
        trial = SubTransaction(doc)
        if trial.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start a water routing trial.")
        try:
            result = build_row(doc, row, opt, ties, main_z_offset=offset)
            clashes = result.get("clashes") or []
            if clashes:
                attempts.append(u'{0:g}" adjustment: {1}'.format(offset, u"; ".join(clashes)))
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back a conflicting water routing trial.")
                continue
            errors = S.build_errors(result["plan"], result["failed"], result["ids"])
            if errors:
                raise ValueError(u"Water network rolled back: " + u"; ".join(errors))
            if trial.Commit() != TransactionStatus.Committed:
                raise RuntimeError(u"Could not commit the water routing trial.")
            if offset:
                result["notes"].append(u'Water mains lowered {0:g}" to avoid detected clearance conflicts; '
                                       u"review fittings and other obstacles.".format(-offset))
            return result
        except Exception as ex:
            if trial.GetStatus() == TransactionStatus.Started:
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back a water routing trial after: {0}".format(ex))
            raise
    raise ValueError(u"Water network not built: no tested main elevation cleared the reported conflicts. "
                     u"New element IDs in these trials are temporary. " + u" | ".join(attempts))


def build(doc, restroom_ids, opt):
    """Own transaction. Builds (or rebuilds) the water network of every row containing one of the restrooms.
    opt: ceiling_h, outlet ('lo' / 'hi': the feed end; the drains' outlet end by default)."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    from adarestroom import tiein as TI
    type_notes = []
    infos = DWV._infos(doc)
    rows = DWV.row_infos(doc, infos, [B.eid_val(g) for g in restroom_ids])
    if not rows:
        raise ValueError(u"Water network not built: no restroom row was found.")
    results, pairs = [], []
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
            r = build_clear_row(doc, row, opt, dict((k, v) for k, v in ties.items() if v))
            errors = S.build_errors(r["plan"], r["failed"], r["ids"])
            if errors:
                raise ValueError(u"Water network rolled back: " + u"; ".join(errors))
            fin = TI.finish(doc, R, ("cw", "hw"), pnotes)
            r["notes"] = pnotes + r["notes"]
            r.update(purged=n_del, kept=kept, clean=fin["clean"], clean_lines=fin["lines"], names=fin["names"])
            results.append(r)
            pairs.append((R, r))
        if t.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"Water network transaction did not commit.")
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        raise
    TI.name_after(doc, pairs, ("cw", "hw"))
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
