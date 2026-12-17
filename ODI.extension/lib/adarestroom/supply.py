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


def primer(doc, net, rf, fd, fixture_cws, notes):
    """Trap primer (IPC 1002.4): a tee on the cold-water riser of the nearest fixture, 1/2" down below the floor,
    across under the floor drain and into its primer connection, joined all the way."""
    from Autodesk.Revit.DB.Plumbing import PlumbingUtils
    con, body = _primer_end(fd)
    goal = con.Origin if con is not None else body
    if goal is None or not fixture_cws:
        notes.append(u"Floor drain: no cold-water fixture to take the trap primer from - add it by hand.")
        return
    riser = None
    for c in sorted(fixture_cws, key=lambda c: (c.Origin.X - goal.X) ** 2 + (c.Origin.Y - goal.Y) ** 2):
        riser = _vertical_riser(doc, c)
        if riser is not None:
            break
    if riser is None:
        net.fail_at(goal, u"trap primer: no nearby fixture cold-water riser was found")
        return
    crv = riser.Location.Curve
    lo = crv.GetEndPoint(0) if crv.GetEndPoint(0).Z < crv.GetEndPoint(1).Z else crv.GetEndPoint(1)
    tap = XYZ(lo.X, lo.Y, lo.Z + 6.0 * IN)
    try:
        new_id = PlumbingUtils.BreakCurve(doc, riser.Id, tap)
    except Exception as ex:
        net.fail_at(tap, u"trap primer: riser not cut for the tee ({0})".format(ex))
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
            net.fail_at(clean[i], u"trap primer: a piece was not drawn")
            return
    doc.Regenerate()
    try:
        doc.Create.NewTeeFitting(DWV._near(upper, tap), DWV._near(lower, tap), DWV._near(pipes[0], tap))
    except Exception as ex:
        net.fail_at(tap, u"trap primer: tee on the fixture riser not placed ({0})".format(ex))
    for i in range(1, len(pipes)):
        net.elbow_at(pipes[i - 1], pipes[i], clean[i], PRIMER_ROLE)
    if con is not None:
        try:
            DWV._near(pipes[-1], goal).ConnectTo(con)
        except Exception as ex:
            net.fail_at(goal, u"trap primer: not joined to the floor drain ({0})".format(ex))
    else:
        notes.append(u"Floor drain {0} has no primer connection: the primer line ends at its body - join it "
                     u"by hand.".format(DWV._name(fd.Symbol)))


def _routing_part(doc, ptype, group, size):
    from Autodesk.Revit.DB import RoutingCondition, RoutingConditions, RoutingPreferenceErrorLevel
    conditions = RoutingConditions(getattr(RoutingPreferenceErrorLevel, "None"))
    conditions.AppendCondition(RoutingCondition(size * IN))
    return doc.GetElement(ptype.RoutingPreferenceManager.GetMEPPartId(group, conditions))


def _water_score(doc, ptype):
    """Score a loaded PipeType for domestic water suitability and routing completeness."""
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    groups = (G.Segments, G.Elbows, G.Junctions, G.Transitions)
    present = sum(1 for g in groups if DWV._rules(doc, ptype, g))
    all4 = 1 if present == 4 else 0
    score = present * 5 + (40 if all4 else 0)
    up = DWV._name(ptype).upper()
    if any(k in up for k in ("COPPER", "PEX", "AQUAPEX")):
        score += 20
    if any(k in up for k in ("DOMESTIC", "WATER", "COLD", "HOT", "STANDARD")):
        score += 10
    if any(k in up for k in ("DWV", "SANITARY", "VENT", "CAST IRON", "STORM", "ROOF")):
        score -= 30
    return (all4, score, DWV._name(ptype))


def _water_type(doc, key, name, notes=None):
    from Autodesk.Revit.DB.Plumbing import PipeType
    all_types = list(FilteredElementCollector(doc).OfClass(PipeType))
    found = [pt for pt in all_types if name and DWV._name(pt) == name]
    if len(found) == 1:
        return found[0]
    if not all_types:
        raise ValueError(u"{0}: no PipeType is loaded in this project.".format(key.upper()))
    best = max(all_types, key=lambda pt: _water_score(doc, pt))
    if notes is not None:
        if name:
            notes.append(u'{0}: saved pipe type "{1}" is not loaded in this project; using "{2}".'
                         .format(key.upper(), name, DWV._name(best)))
        else:
            notes.append(u'{0}: auto-selected loaded project pipe type "{1}".'
                         .format(key.upper(), DWV._name(best)))
    return best


def _water_sizes(doc, key, ptype):
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    from Autodesk.Revit.DB.Plumbing import PipeSegment
    candidates = set()
    for segment in DWV._rules(doc, ptype, G.Segments):
        if isinstance(segment, PipeSegment):
            candidates.update(round(s.NominalDiameter / IN, 6) for s in segment.GetSizes())
    sizes = []
    for nom in sorted(candidates):
        segment = _routing_part(doc, ptype, G.Segments, nom)
        if not isinstance(segment, PipeSegment):
            continue
        matching = [s for s in segment.GetSizes() if abs(s.NominalDiameter / IN - nom) < 1e-5]
        if matching:
            s = matching[0]
            inside, outside = s.InnerDiameter / IN, s.OuterDiameter / IN
            if inside <= 0 or outside < inside:
                raise ValueError(u'{0}: invalid dimensions for {1:g}" in "{2}".'
                                 .format(key.upper(), nom, DWV._name(ptype)))
            sizes.append((nom, inside, outside))
    if not sizes:
        raise ValueError(u'{0}: "{1}" has no usable routed pipe sizes.'.format(key.upper(), DWV._name(ptype)))
    return sizes


def setup(doc, notes, plan, ptypes, needs_primer=False):
    """Inside a transaction. Verify selected routing parts and resolve the water system IDs."""
    from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
    from Autodesk.Revit.DB import MEPSystemClassification as MSC
    from Autodesk.Revit.DB.Plumbing import PipingSystemType
    _ptype, systems = B._pipe_setup(doc)
    sizes = dict((key, set(r[3] for r in plan.runs if r[0] == key)) for key in S.KEYS)
    if needs_primer:
        sizes["cw"].add(PRIMER)
    for key, values in sizes.items():
        if not values:
            continue
        elbs, tees = [], []
        for size in sorted(values):
            if not any(abs(n - size) < 1e-5 for n, _inside, _outside in plan.sizes[key]):
                raise ValueError(u'{0}: {1:g}" is unavailable in the selected pipe type.'.format(key.upper(), size))
            parts = {}
            for group, label in ((G.Elbows, u"elbow"), (G.Junctions, u"tee"), (G.Transitions, u"transition")):
                part = _routing_part(doc, ptypes[key], group, size)
                if part is None:
                    raise ValueError(u'{0}: no {1} routing part is configured for {2:g}" in "{3}".'
                                     .format(key.upper(), label, size, DWV._name(ptypes[key])))
                parts[group] = part
            elb_lbl = DWV._sym_label(parts[G.Elbows])
            tee_lbl = DWV._sym_label(parts[G.Junctions])
            if elb_lbl not in elbs:
                elbs.append(elb_lbl)
            if tee_lbl not in tees:
                tees.append(tee_lbl)
        notes.append(u'{0} "{1}" routing parts: elbow = {2}, tee = {3}'.format(
            key.upper(), DWV._name(ptypes[key]), u" / ".join(elbs), u" / ".join(tees)))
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
    keys = set(key for fixture in fixtures for key in fixture.con if fixture.branch.get(key))
    ptypes = dict((key, _water_type(doc, key, opt.get(key + "_pipe_type"), notes)) for key in keys)
    sizes = dict((key, _water_sizes(doc, key, ptype)) for key, ptype in ptypes.items())
    feed = S.feed_side(opt.get("outlet"), opt.get("flow"), (rf.A.X, rf.A.Y), (rf.P.X, rf.P.Y), opt.get("flow_lead") or ())
    reach = {}
    for k, t in (ties or {}).items():                    # the main starts out at the tie-in, never past it
        if t:
            reach[k] = rf.apz(XYZ(*t["pt"]))[0]
    pl = S.plan(fixtures, kw["p_main"], opt.get("ceiling_h", 96.0), kw["a_lo"], kw["a_hi"], feed, reach,
                main_z_offset=main_z_offset, sizes=sizes)
    if pl.problems:
        raise ValueError(u"Water network not built: " + u"; ".join(pl.problems))
    warning_issues = []
    for w in getattr(pl, "warnings", None) or ():
        notes.append(w["message"])
        p_xyz = rf.xyz(w["pt"])
        warning_issues.append({"pt": (float(p_xyz.X), float(p_xyz.Y), float(p_xyz.Z)), "message": w["message"]})
    clashes = S.clearance_errors(pl)
    if clashes:
        return {"ids": [], "plan": pl, "notes": notes, "failed": clashes, "clashes": clashes,
                "issues": [], "warning_issues": warning_issues}
    drains = floor_drains(doc, row)
    primer_mode = opt.get("trap_primer") or "trap_seal"
    ss = setup(doc, notes, pl, ptypes, bool(drains) and primer_mode == "primer_valve")
    if ss is None or not pl.runs:
        if not pl.runs:
            notes.append(u"No fixture has a water connector: no water network.")
        failed = [u"Water pipe or system type setup failed: " + u"; ".join(notes)] if ss is None else []
        return {"ids": [], "plan": pl, "notes": notes, "failed": failed, "clashes": [],
                "issues": [], "warning_issues": warning_issues}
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
            net.fail_at(a, u"{0} pipe at {1}: {2}".format(key.upper(), DWV._fmt(a), ex))
            pipes.append(None)
    doc.Regenerate()
    for kind, key, at, role, idx in pl.joints:
        got = [pipes[i] if i is not None else None for i in idx]
        tag = ROLE + key + "_" + role[4:]
        if None in got:
            net.fail_at(at, u"{0} {1} at {2}: a piece is missing".format(key.upper(), kind, DWV._fmt(at)))
        elif kind == "elbow":
            net.elbow(got[0], got[1], at, tag)
        elif kind == "transition":
            net.transition(got[0], got[1], at, tag)
        else:
            net.tee(got[0], got[1], got[2], at, tag)
    doc.Regenerate()
    if drains:
        if primer_mode == "primer_valve":
            fixture_cws = [c["cw"] for c in cons.values() if "cw" in c]
            for fd in drains:
                primer(doc, net, rf, fd, fixture_cws, notes)
            notes.append(u"Floor drain trap primer stub modeled from the nearest fixture CW riser; "
                         u"provide a listed ASSE 1018/1044 trap primer device.")
            doc.Regenerate()
        else:
            notes.append(u"Floor drain(s) set for code-compliant trap seal device "
                         u"(no CW trap primer pipe modeled).")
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
        for f, cc in cons.items():
            for _k, c in cc.items():
                if not c.IsConnected:
                    net.failed_issues.append({
                        "pt": (float(c.Origin.X), float(c.Origin.Y), float(c.Origin.Z)),
                        "message": u"{0}: not connected to the fixture".format(f),
                    })
    clashes = []
    clash_details = []
    if not net.failed and net.ids:
        from adarestroom import pipeclash as PC
        clash_details = PC.check_detailed(doc, net.ids)
        clashes = [c["message"] for c in clash_details]
        net.failed += clashes
    issues = list(net.failed_issues) + clash_details
    return {"ids": net.ids, "plan": pl, "notes": notes, "failed": net.failed,
            "clashes": clashes, "issues": issues, "warning_issues": warning_issues}


def build_clear_row(doc, row, opt, ties):
    """Try bounded main elevations in rollbackable trials; fall back to best partial/clashing run with markers."""
    from Autodesk.Revit.DB import SubTransaction, TransactionStatus
    ref = min(row, key=lambda i: B.eid_val(i.gid)) if row else None
    rid = ref.rid if ref is not None else None
    attempts = []
    best = None
    for idx, offset in enumerate(MAIN_Z_OFFSETS):
        trial = SubTransaction(doc)
        if trial.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start a water routing trial.")
        try:
            result = build_row(doc, row, opt, ties, main_z_offset=offset)
            clashes = result.get("clashes") or []
            errors = S.build_errors(result["plan"], result["failed"], result["ids"])
            if not clashes and not errors:
                if result.get("warning_issues"):
                    from adarestroom import pipeclash as PC
                    markers = PC.place_issue_markers(doc, result["warning_issues"], rid=rid)
                    result["markers"] = markers
                    result["notes"].append(
                        u"{0} 3D warning marker(s) placed for oversized velocity / sizing limit.".format(len(markers))
                    )
                else:
                    result.setdefault("markers", [])
                if trial.Commit() != TransactionStatus.Committed:
                    raise RuntimeError(u"Could not commit the water routing trial.")
                if offset:
                    result["notes"].append(u'Water mains lowered {0:g}" to avoid detected clearance conflicts; '
                                           u"review fittings and other obstacles.".format(-offset))
                return result
            if result.get("ids"):
                score = (len(clashes) + len(result.get("failed") or []), abs(offset), idx)
                if best is None or score < best[0]:
                    best = (score, offset)
            why = clashes or errors
            attempts.append(u'{0:g}" adjustment: {1}'.format(offset, u"; ".join(why)))
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back a conflicting water routing trial.")
        except Exception as ex:
            if trial.GetStatus() == TransactionStatus.Started:
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back a water routing trial after: {0}".format(ex))
            raise
    if best is None:
        raise ValueError(u"Water network not built: no tested main elevation cleared the reported conflicts. "
                         u"New element IDs in these trials are temporary. " + u" | ".join(attempts))

    _score, best_offset = best
    from adarestroom import pipeclash as PC
    trial = SubTransaction(doc)
    if trial.Start() != TransactionStatus.Started:
        raise RuntimeError(u"Could not start the fallback water routing trial.")
    try:
        result = build_row(doc, row, opt, ties, main_z_offset=best_offset)
        issues = list(result.get("issues") or []) + list(result.get("warning_issues") or [])
        markers = PC.place_issue_markers(doc, issues, rid=rid) if issues else []
        result["markers"] = markers
        if trial.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"Could not commit the fallback water routing trial.")
        if best_offset:
            result["notes"].append(
                u'Water mains lowered {0:g}" (best available elevation); review fittings and obstacles.'
                .format(-best_offset)
            )
        if markers:
            result["notes"].append(
                u"{0} 3D red issue sphere(s) mark remaining water routing conflicts.".format(len(markers))
            )
        else:
            result["notes"].append(
                u"Water network committed with unresolved routing issues; review reported failures."
            )
        return result
    except Exception as ex:
        if trial.GetStatus() == TransactionStatus.Started:
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back fallback water routing trial after: {0}".format(ex))
        raise


def build(doc, restroom_ids, opt):
    """Own transaction. Builds (or rebuilds) the water network of every row containing one of the restrooms.
    opt: ceiling_h, outlet ('lo' / 'hi': the feed end; the drains' outlet end by default)."""
    from Autodesk.Revit.DB import Transaction, TransactionStatus
    from adarestroom import pipeclash as PC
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
            if opt.get("clear_markers"):
                PC.clear_issue_markers(doc, R.rids)
            ties, n_del, kept = TI.purge(doc, R, ("cw", "hw"), pnotes)
            rids = list(R.rids)
            remove_network(doc, rids)
            remove_stubs(doc, rids)
            r = build_clear_row(doc, row, opt, dict((k, v) for k, v in ties.items() if v))
            if not r["ids"]:
                errors = S.build_errors(r["plan"], r["failed"], r["ids"])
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
    if r.get("markers"):
        lines.append(u"  {0} 3D issue marker(s) placed (ODI Item Key mep_issue).".format(len(r["markers"])))
    if r.get("purged"):
        lines.append(u"  {0} removed first, up to the tie-ins.".format(r["purged"]))
    if r.get("clean_lines"):
        lines.append(u"  Clean result:")
        lines += [u"  " + x for x in r["clean_lines"]]
    lines += [u"  - " + n for n in r["notes"]]
    lines += [u"  Not connected: " + x for x in r["failed"]]
    return lines
