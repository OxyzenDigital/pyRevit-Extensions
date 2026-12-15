# -*- coding: utf-8 -*-
"""Build the HVAC branch ductwork (exhaust & supply) of a row of restrooms in Revit.

Reads exhaust_fan and supply_grille instances from the row, extracts DomainHvac
connectors, plans clash-free orthogonal branch runs via hvacmath.plan(), runs
SubTransaction trials over mepbudget duct offsets, checks clearances with
mepclash.check(), and names the resulting MechanicalSystems cleanly.
"""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ConnectorProfileType,
    Domain,
    ElementId,
    ElementMulticategoryFilter,
    FamilyInstance,
    FilteredElementCollector,
    MEPSystemClassification,
    RoutingPreferenceRuleGroupType,
    SubTransaction,
    Transaction,
    TransactionStatus,
    XYZ,
)
from Autodesk.Revit.DB.Mechanical import Duct, DuctType, MechanicalSystem, MechanicalSystemType

from adarestroom import builder as B
from adarestroom import catalog as C
from adarestroom import dwv as DWV
from adarestroom import hvacmath as H
from adarestroom import mepbudget as MB
from adarestroom import mepclash as MC
from adarestroom import pipegraph as G

IN = B.IN
ROLE = "hvac_"
TERMINAL_ROLES = {"exhaust_fan": "exhaust", "supply_grille": "supply"}
SYS_CLS = {
    "exhaust": (MEPSystemClassification.ExhaustAir, "Exhaust Air", "EXH"),
    "supply": (MEPSystemClassification.SupplyAir, "Supply Air", "SUP"),
}


def _is_round_duct_type(dt):
    try:
        if getattr(dt, "Shape", None) == ConnectorProfileType.Round:
            return True
    except Exception:
        pass
    return "ROUND" in B.elem_name(dt).upper()


def _has_elbow_rule(doc, dt):
    """Return True if DuctType has at least one Elbow part configured in Routing Preferences."""
    try:
        rpm = getattr(dt, "RoutingPreferenceManager", None)
        if rpm is None:
            return False
        count = rpm.GetNumberOfRules(RoutingPreferenceRuleGroupType.Elbows)
        for i in range(count):
            rule = rpm.GetRule(RoutingPreferenceRuleGroupType.Elbows, i)
            part_id = getattr(rule, "MEPPartId", None)
            if part_id is not None and part_id != ElementId.InvalidElementId:
                return True
    except Exception:
        pass
    return False


def _sorted_duct_types(doc):
    types = list(FilteredElementCollector(doc).OfClass(DuctType))
    types.sort(key=lambda dt: (
        0 if (_is_round_duct_type(dt) and _has_elbow_rule(doc, dt)) else (1 if _is_round_duct_type(dt) else 2),
        B.elem_name(dt).lower(),
    ))
    return types


def duct_type_names(doc):
    """Return sorted list of DuctType names in doc (round duct types first)."""
    return [B.elem_name(dt) for dt in _sorted_duct_types(doc) if B.elem_name(dt)]


def pick_duct_type(doc, name=None):
    """Find matching DuctType by name or pick the first round DuctType (fallback: first DuctType)."""
    types = _sorted_duct_types(doc)
    if name:
        for dt in types:
            if B.elem_name(dt) == name:
                return dt
        return None
    return types[0] if types else None


def _hvac_connector(inst, want_kind):
    want_sys = "ExhaustAir" if want_kind == "exhaust" else "SupplyAir"
    fallback = None
    for c in DWV._connectors(inst):
        try:
            if c.Domain != Domain.DomainHvac:
                continue
            if str(c.DuctSystemType) == want_sys:
                return c
            if fallback is None:
                fallback = c
        except Exception:
            continue
    return fallback


def _terminal_airflow(inst, kind, inf):
    for target in (inst, getattr(inst, "Symbol", None)):
        if target is None:
            continue
        try:
            p = target.LookupParameter("Airflow")
            if p is not None and p.HasValue and p.AsDouble() > 0.0:
                return float(p.AsDouble())
        except Exception:
            pass
    urinal_count = 1 if "urinal" in (getattr(inf, "roles", None) or ()) else 0
    sized = H.size_ventilation(1, urinal_count, has_supply=(kind == "supply"))
    return float(sized["exhaust_cfm"] if kind == "exhaust" else sized["supply_cfm"] or int(round(70.0 * C.SUPPLY_RATIO)))


def _connector_dia_in(conn, cfm):
    sized = H.duct_diameter_for_cfm(cfm)
    try:
        if str(getattr(conn, "Shape", "")) == "Round" and conn.Radius > 0.0:
            conn_dia = round(conn.Radius * 24.0 * 2.0) / 2.0
            return max(sized, conn_dia)
    except Exception:
        pass
    return sized


def _row_depth(rf, row):
    depths = []
    for inf in row:
        try:
            fr = inf.room_frame()
            depths.append(rf.apz(fr.pt(0.0, inf.D))[1])
        except Exception:
            pass
    return max(depths) if depths else 84.0


def _gather_terminals(doc, row, rf):
    """Collect HVAC terminal dicts, Revit connectors, terminal IDs, and notes for one row."""
    terminals, conns, terminal_ids, notes = [], {}, set(), []
    counts = {}
    for inf in row:
        for mid in inf.member_ids:
            e = doc.GetElement(mid)
            if not isinstance(e, FamilyInstance):
                continue
            _rid, role = B.parse_tag(e)
            kind = TERMINAL_ROLES.get(role)
            if kind is None:
                if (role or "").startswith("exhaust"):
                    kind = "exhaust"
                elif (role or "").startswith("supply"):
                    kind = "supply"
                else:
                    continue
            conn = _hvac_connector(e, kind)
            if conn is None:
                notes.append(u"{0} has no DomainHvac connector: skipped.".format(B.elem_name(e.Symbol)))
                continue
            if conn.IsConnected:
                notes.append(u"{0} is already connected: skipped.".format(B.elem_name(e.Symbol)))
                continue
            counts[role] = counts.get(role, 0) + 1
            key = u"{0}_{1}".format(role, counts[role])
            cfm = _terminal_airflow(e, kind, inf)
            dia = _connector_dia_in(conn, cfm)
            terminals.append({
                "key": key,
                "kind": kind,
                "pt": rf.apz(conn.Origin),
                "cfm": cfm,
                "dia": dia,
                "role": role,
            })
            conns[key] = conn
            terminal_ids.add(B.eid_val(e.Id))
    return terminals, conns, terminal_ids, notes


def _setup_systems(doc, kinds, notes):
    """Resolve or create MechanicalSystemType IDs for each required HVAC kind."""
    sys_ids = {}
    existing = list(FilteredElementCollector(doc).OfClass(MechanicalSystemType))
    for st in existing:
        try:
            cls = st.SystemClassification
        except Exception:
            continue
        for kind, (want_cls, _nm, _abbr) in SYS_CLS.items():
            if cls == want_cls and kind not in sys_ids:
                sys_ids[kind] = st.Id
    for kind in sorted(kinds):
        if kind in sys_ids:
            continue
        cls, nm, _abbr = SYS_CLS[kind]
        try:
            sys_ids[kind] = MechanicalSystemType.Create(doc, cls, nm).Id
            notes.append(u"Mechanical system type {0} created.".format(nm))
        except Exception as ex:
            notes.append(u"Mechanical system type {0} missing and not created: {1}".format(nm, ex))
            return None
    return sys_ids


def remove_network(doc, rids):
    """Delete HVAC ducts and fittings tagged with one of rids. Returns deleted count."""
    rids = set(r for r in rids if r)
    if not rids:
        return 0
    cats = List[BuiltInCategory]([
        BuiltInCategory.OST_DuctCurves,
        BuiltInCategory.OST_FlexDuctCurves,
        BuiltInCategory.OST_DuctFitting,
        BuiltInCategory.OST_DuctInsulations,
    ])
    ids = [
        e.Id for e in FilteredElementCollector(doc)
        .WherePasses(ElementMulticategoryFilter(cats))
        .WhereElementIsNotElementType()
        if (B.parse_tag(e)[1] or "").startswith(ROLE) and B.parse_tag(e)[0] in rids
    ]
    if ids:
        ids += [o.Id for o in DWV._auto_fittings(doc, ids)]
        doc.Delete(List[ElementId](ids))
    return len(ids)


def _tiein_targets(rf, ties):
    targets = {}
    for kind, t in (ties or {}).items():
        if not t:
            continue
        pt = t["pt"] if isinstance(t, dict) and "pt" in t else t
        targets[kind] = rf.apz(XYZ(*pt))
    return targets


def _empty_result(notes):
    return {"ids": [], "plan": H.DuctPlan(), "notes": notes, "failed": [], "clashes": [], "issues": []}


def build_row(doc, row, opt, ties=None, main_z_offset=0.0):
    """Build HVAC branch ducts for one restroom row inside an open transaction."""
    opt = opt or {}
    if opt.get("action") == "skip":
        return _empty_result([u"HVAC ductwork skipped."])

    ceiling_h = opt.get("ceiling_h", 96.0)
    rf, _fx, kw, gnotes, ref = DWV.gather(doc, row, ceiling_h)
    terminals, conns, terminal_ids, tnotes = _gather_terminals(doc, row, rf)
    notes = [n for n in gnotes if n.startswith(u"No wall behind")] + tnotes

    if not terminals:
        notes.append(u"No open exhaust fan or supply grille connectors: no HVAC ductwork placed.")
        return _empty_result(notes)

    duct_type_name = opt.get("duct_type")
    duct_type = pick_duct_type(doc, duct_type_name)
    if duct_type is None:
        if duct_type_name:
            raise ValueError(u'HVAC ductwork not built: duct type "{0}" was not found.'.format(duct_type_name))
        raise ValueError(u"HVAC ductwork not built: no DuctType is loaded in the project.")

    kinds = set(t["kind"] for t in terminals)
    sys_ids = _setup_systems(doc, kinds, notes)
    if sys_ids is None:
        return {"ids": [], "plan": H.DuctPlan(), "notes": notes,
                "failed": [u"Mechanical system type setup failed."], "clashes": [], "issues": []}

    d_room = _row_depth(rf, row)
    exit_side = opt.get("exit_side", "front")
    targets = _tiein_targets(rf, ties)
    pl = H.plan(
        terminals, ceiling_h, kw["p_main"], kw["a_lo"], kw["a_hi"], d_room,
        main_z_offset=main_z_offset, exit_side=exit_side, tiein_targets=targets
    )
    if pl.problems:
        return {"ids": [], "plan": pl, "notes": notes,
                "failed": list(pl.problems), "clashes": list(pl.problems), "issues": []}

    plan_clashes = H.clearance_errors(pl)
    if plan_clashes:
        return {"ids": [], "plan": pl, "notes": notes,
                "failed": plan_clashes, "clashes": plan_clashes, "issues": []}

    rid = ref.rid
    ids, failed, failed_issues = [], [], []
    ducts = []
    for kind, p0, p1, dia, role in pl.runs:
        q0, q1 = rf.xyz(p0), rf.xyz(p1)
        if q0.DistanceTo(q1) < 0.02:
            ducts.append(None)
            continue
        try:
            d = Duct.Create(doc, sys_ids[kind], duct_type.Id, rf.level.Id, q0, q1)
            dp = d.get_Parameter(BuiltInParameter.RBS_CURVE_DIAMETER_PARAM)
            if dp is not None and not dp.IsReadOnly:
                dp.Set(dia * IN)
            B.tag(d, rid, role)
            ids.append(d.Id)
            ducts.append(d)
        except Exception as ex:
            msg = u"{0} duct at {1}: {2}".format(kind.upper(), DWV._fmt(p0), ex)
            failed.append(msg)
            failed_issues.append({"pt": (float(q0.X), float(q0.Y), float(q0.Z)), "message": msg})
            ducts.append(None)

    doc.Regenerate()

    for jkind, dkind, at, role, (i0, i1) in pl.joints:
        d0 = ducts[i0] if 0 <= i0 < len(ducts) else None
        d1 = ducts[i1] if 0 <= i1 < len(ducts) else None
        pt = rf.xyz(at)
        if d0 is None or d1 is None:
            msg = u"{0} {1} at {2}: a duct segment is missing.".format(dkind.upper(), jkind, DWV._fmt(at))
            failed.append(msg)
            failed_issues.append({"pt": (float(pt.X), float(pt.Y), float(pt.Z)), "message": msg})
            continue
        try:
            c0 = DWV._near(d0, pt)
            c1 = DWV._near(d1, pt)
            fit = doc.Create.NewElbowFitting(c0, c1)
            if fit is not None:
                B.tag(fit, rid, role)
                ids.append(fit.Id)
        except Exception as ex:
            dt_name = B.elem_name(duct_type) or u"Unknown"
            no_elb = u", no elbow family in Routing Preferences" if not _has_elbow_rule(doc, duct_type) else u""
            msg = u'{0} elbow at {1} (duct type "{2}"{3}): {4}'.format(
                dkind.upper(), DWV._fmt(at), dt_name, no_elb, ex
            )
            failed.append(msg)
            failed_issues.append({"pt": (float(pt.X), float(pt.Y), float(pt.Z)), "message": msg})

    # Join terminal connectors to the start of each branch
    ends = dict(((k, f), at) for k, at, f in pl.ends)
    for (kind, item_key), at in ends.items():
        term_conn = conns.get(item_key)
        if term_conn is None or term_conn.IsConnected:
            continue
        matched = None
        for i, (rk, p0, _p1, _dia, _role) in enumerate(pl.runs):
            if rk == kind and ducts[i] is not None and G._dist(p0, at) < 0.05:
                matched = ducts[i]
                break
        if matched is None:
            msg = u"{0}: starting duct segment missing for {1}.".format(kind.upper(), item_key)
            failed.append(msg)
            failed_issues.append({
                "pt": (float(term_conn.Origin.X), float(term_conn.Origin.Y), float(term_conn.Origin.Z)),
                "message": msg,
            })
            continue
        try:
            dc = DWV._near(matched, term_conn.Origin)
            if dc is not None and not dc.IsConnected:
                dc.ConnectTo(term_conn)
        except Exception as ex:
            msg = u"{0} ({1}): terminal not connected ({2}).".format(kind.upper(), item_key, ex)
            failed.append(msg)
            failed_issues.append({
                "pt": (float(term_conn.Origin.X), float(term_conn.Origin.Y), float(term_conn.Origin.Z)),
                "message": msg,
            })

    doc.Regenerate()

    for auto_fit in DWV._auto_fittings(doc, ids):
        B.tag(auto_fit, rid, ROLE + "fitting")
        ids.append(auto_fit.Id)

    if ids:
        B.write_records(doc, ids, ref.room_frame())

    clashes = []
    clash_details = []
    if not failed and ids:
        clash_details = MC.check_detailed(doc, ids)
        clashes = [c["message"] for c in clash_details]
        failed.extend(clashes)
    issues = list(failed_issues) + clash_details

    return {
        "ids": ids,
        "plan": pl,
        "notes": notes,
        "failed": failed,
        "clashes": clashes,
        "issues": issues,
        "terminal_ids": terminal_ids,
        "row": row,
    }


def build_clear_row(doc, row, opt, ties=None):
    """Try bounded duct elevations in rollbackable SubTransactions; fall back to best partial/clashing run."""
    opt = opt or {}
    if opt.get("action") == "skip":
        return _empty_result([u"HVAC ductwork skipped."])

    purged = 0
    if opt.get("action") == "rebuild":
        rids = set(i.rid for i in row if i.rid) | set(r for r in (opt.get("extra_rids") or ()) if r)
        purged = remove_network(doc, rids)

    ceiling_h = opt.get("ceiling_h", 96.0)
    offsets = MB.plan_bands(ceiling_h)["duct"]["offsets"]
    attempts = []
    best = None

    for idx, offset in enumerate(offsets):
        trial = SubTransaction(doc)
        if trial.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start an HVAC routing trial.")
        try:
            result = build_row(doc, row, opt, ties=ties, main_z_offset=offset)
            if not result["ids"] and not result["failed"]:
                if trial.Commit() != TransactionStatus.Committed:
                    raise RuntimeError(u"Could not commit empty HVAC routing trial.")
                if purged:
                    result["purged"] = purged
                result.setdefault("markers", [])
                return result

            clashes = result.get("clashes") or []
            failed = result.get("failed") or []
            if not clashes and not failed:
                if trial.Commit() != TransactionStatus.Committed:
                    raise RuntimeError(u"Could not commit the HVAC routing trial.")
                if offset:
                    result["notes"].append(
                        u'HVAC ducts adjusted {0:+g}" vertically in duct band to clear obstacles.'.format(offset)
                    )
                if purged:
                    result["purged"] = purged
                result.setdefault("markers", [])
                return result

            if result.get("ids"):
                score = (len(clashes) + len(failed), abs(offset), idx)
                if best is None or score < best[0]:
                    best = (score, offset)
            attempts.append(u'{0:g}" offset: {1}'.format(offset, u"; ".join(clashes or failed)))
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back a conflicting HVAC routing trial.")
        except Exception as ex:
            if trial.GetStatus() == TransactionStatus.Started:
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back an HVAC routing trial after: {0}".format(ex))
            raise

    if best is None:
        raise ValueError(
            u"HVAC ductwork not built: all tested duct band offsets ({0}) clashed. {1}".format(
                u", ".join(u'{0:g}"'.format(o) for o in offsets),
                u" | ".join(attempts),
            )
        )

    _score, best_offset = best
    ref = min(row, key=lambda i: B.eid_val(i.gid)) if row else None
    rid = ref.rid if ref is not None else None
    trial = SubTransaction(doc)
    if trial.Start() != TransactionStatus.Started:
        raise RuntimeError(u"Could not start fallback HVAC routing trial.")
    try:
        result = build_row(doc, row, opt, ties=ties, main_z_offset=best_offset)
        issues = result.get("issues") or []
        markers = MC.place_issue_markers(doc, issues, rid=rid) if issues else []
        result["markers"] = markers
        if trial.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"Could not commit fallback HVAC routing trial.")
        if best_offset:
            result["notes"].append(
                u'HVAC ducts adjusted {0:+g}" vertically in duct band (best available elevation).'
                .format(best_offset)
            )
        if markers:
            result["notes"].append(
                u"{0} 3D red issue sphere(s) mark remaining HVAC routing conflicts.".format(len(markers))
            )
        else:
            result["notes"].append(
                u"HVAC ductwork committed with unresolved routing issues; review reported failures."
            )
        if purged:
            result["purged"] = purged
        return result
    except Exception as ex:
        if trial.GetStatus() == TransactionStatus.Started:
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back fallback HVAC routing trial after: {0}".format(ex))
        raise


def _name_systems(doc, pairs):
    """Name newly created MechanicalSystems cleanly as EXH / SUP <level>-<room> <name>."""
    from adarestroom import tiein as TI

    t = Transaction(doc, "ODI HVAC system names")
    if t.Start() != TransactionStatus.Started:
        return
    try:
        all_mine = set()
        for _row, r in pairs:
            all_mine |= set(B.eid_val(i) for i in (r.get("ids") or ()))
            all_mine |= set(r.get("terminal_ids") or ())

        taken = set()
        for ms in FilteredElementCollector(doc).OfClass(MechanicalSystem):
            try:
                net_ids = set(B.eid_val(e.Id) for e in ms.DuctNetwork)
                if net_ids and net_ids.issubset(all_mine):
                    continue
                taken.add(ms.Name)
            except Exception:
                pass

        for row, r in pairs:
            ids = r.get("ids") or []
            if not ids:
                continue
            rooms = [TI.room_of(doc, inf) for inf in sorted(row, key=lambda i: B.eid_val(i.gid))]
            mine = set(B.eid_val(i) for i in ids) | set(r.get("terminal_ids") or ())
            named = []
            seen_sys = set()
            for kind in ("exhaust", "supply"):
                abbr = SYS_CLS[kind][2]
                base = G.system_name(abbr, rooms)
                for eid in ids:
                    elem = doc.GetElement(eid)
                    if not isinstance(elem, Duct):
                        continue
                    role = B.parse_tag(elem)[1] or ""
                    if not role.startswith(ROLE + kind):
                        continue
                    ms = getattr(elem, "MEPSystem", None)
                    if ms is None:
                        continue
                    ms_id = B.eid_val(ms.Id)
                    if ms_id in seen_sys:
                        continue
                    seen_sys.add(ms_id)
                    try:
                        foreign = [e for e in ms.DuctNetwork if B.eid_val(e.Id) not in mine]
                    except Exception:
                        foreign = []
                    if foreign:
                        named.append(ms.Name)
                        continue
                    if ms.Name != base:
                        new_name = G.unique(base, taken)
                        try:
                            ms.Name = new_name
                            taken.add(new_name)
                            named.append(new_name)
                        except Exception as ex:
                            r.setdefault("notes", []).append(u"System {0} not renamed: {1}".format(ms.Name, ex))
                    else:
                        taken.add(base)
                        named.append(base)
            r["names"] = named

        t.Commit()
    except Exception as ex:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        for _row, r in pairs:
            r.setdefault("notes", []).append(u"HVAC systems not named: {0}".format(ex))


def build(doc, restroom_ids, opt=None):
    """Build (or rebuild) HVAC branch ductwork for every row containing restroom_ids."""
    opt = opt or {}
    if opt.get("action") == "skip":
        return [_empty_result([u"HVAC ductwork skipped."])]

    infos = DWV._infos(doc)
    rows = DWV.row_infos(doc, infos, [B.eid_val(g) for g in restroom_ids])
    if not rows:
        raise ValueError(u"HVAC ductwork not built: no restroom row was found.")

    results, pairs = [], []
    t = Transaction(doc, "ODI HVAC ductwork")
    t.Start()
    try:
        for row in rows:
            if opt.get("clear_markers"):
                rids = set(i.rid for i in row if i.rid) | set(r for r in (opt.get("extra_rids") or ()) if r)
                MC.clear_issue_markers(doc, rids)
            r = build_clear_row(doc, row, opt)
            results.append(r)
            pairs.append((row, r))
        if t.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"HVAC ductwork transaction did not commit.")
    except Exception:
        if t.GetStatus() == TransactionStatus.Started:
            t.RollBack()
        raise

    if any(r.get("ids") for r in results):
        _name_systems(doc, pairs)
    return results


def report(r):
    """Return summary lines for Placed last."""
    pl = r.get("plan")
    lines = []
    if pl is not None:
        lines += [u"  " + x for x in pl.lines]
        lines += [u"  check: " + x for x in pl.problems]
    if r.get("ids"):
        exh_ft = H.total_length_ft(pl, "exhaust") if pl is not None else 0.0
        sup_ft = H.total_length_ft(pl, "supply") if pl is not None else 0.0
        lines.append(
            u"  {0} ducts / fittings placed (ODI Item Key {1}*); exhaust {2:.0f} ft, supply {3:.0f} ft."
            .format(len(r["ids"]), ROLE, exh_ft, sup_ft)
        )
    if r.get("markers"):
        lines.append(u"  {0} 3D issue marker(s) placed (ODI Item Key mep_issue).".format(len(r["markers"])))
    if r.get("purged"):
        lines.append(u"  {0} removed first.".format(r["purged"]))
    if r.get("names"):
        lines.append(u"  Systems: " + u", ".join(r["names"]))
    lines += [u"  - " + n for n in (r.get("notes") or ())]
    lines += [u"  Not connected: " + x for x in (r.get("failed") or ())]
    return lines
