# -*- coding: utf-8 -*-
"""Build electrical power circuits and EMT conduit networks for a row of restrooms.

Reads placed electrical devices in the restroom row (light*, switch, gfci, dryer,
exhaust_fan, emergency, strobe) via track/builder tags, groups them into NEC-aligned
120V circuits (and low-voltage FACP notes for strobes), creates or preserves Revit
PowerCircuits, and routes clash-checked EMT conduit in SubTransaction trials.
"""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInCategory,
    BuiltInParameter,
    ConnectorSet,
    Domain,
    ElementId,
    ElementMulticategoryFilter,
    FamilyInstance,
    FilteredElementCollector,
    SubTransaction,
    Transaction,
    TransactionStatus,
    UnitTypeId,
    UnitUtils,
)
from Autodesk.Revit.DB.Architecture import Room
from Autodesk.Revit.DB.Electrical import (
    Conduit,
    ConduitType,
    ElectricalSystem,
    ElectricalSystemType,
)

from adarestroom import builder as B
from adarestroom import dwv as DWV
from adarestroom import elecmath as EM
from adarestroom import mepbudget as MB
from adarestroom import mepclash as MC
from adarestroom import powercheck as PC
from adarestroom import track as TR

IN = B.IN
ROLE = "elec_"
_ELEC_ROLES = ("switch", "gfci", "dryer", "exhaust_fan", "emergency", "strobe")


def _as_int(eid_or_int):
    return eid_or_int if isinstance(eid_or_int, int) else B.eid_val(eid_or_int)


def _is_elec_role(role):
    if not role:
        return False
    return role.startswith("light") or role in _ELEC_ROLES


def panel_options(doc):
    """Return sorted [(label, elem_id_int)] of OST_ElectricalEquipment panelboards in doc."""
    out = []
    panels = (
        FilteredElementCollector(doc)
        .OfCategory(BuiltInCategory.OST_ElectricalEquipment)
        .OfClass(FamilyInstance)
    )
    for elem in panels:
        try:
            if getattr(elem, "MEPModel", None) is None:
                continue
            p_ds = elem.get_Parameter(BuiltInParameter.RBS_FAMILY_CONTENT_DISTRIBUTION_SYSTEM)
            if p_ds is None or p_ds.AsElementId() == ElementId.InvalidElementId:
                continue
            ds_name = p_ds.AsValueString() or u""
            p_name = elem.get_Parameter(BuiltInParameter.RBS_ELEC_PANEL_NAME)
            name = (p_name.AsString() if p_name is not None and p_name.HasValue else None)
            if not name:
                name = elem.Symbol.FamilyName if elem.Symbol is not None else B.elem_name(elem)
            label = u"{0} ({1})".format(name, ds_name) if ds_name else name
            out.append((label, B.eid_val(elem.Id)))
        except Exception:
            continue
    return sorted(out, key=lambda item: (item[0].lower(), item[1]))


def conduit_type_names(doc):
    """Return sorted list of ConduitType names, preferring EMT types first."""
    types = list(FilteredElementCollector(doc).OfClass(ConduitType))
    names = sorted(
        set(B.elem_name(ct) for ct in types if B.elem_name(ct)),
        key=lambda n: (0 if "emt" in n.lower() else 1, n.lower()),
    )
    return names


def pick_conduit_type(doc, name=None):
    """Return matching ConduitType by name, or the first EMT ConduitType available."""
    types = list(FilteredElementCollector(doc).OfClass(ConduitType))
    if name:
        for ct in types:
            if B.elem_name(ct) == name:
                return ct
        return None
    if not types:
        return None
    emt = [ct for ct in types if "emt" in B.elem_name(ct).lower()]
    pool = emt if emt else types
    return min(
        pool,
        key=lambda ct: (
            0 if "with fittings" in (getattr(ct, "FamilyName", u"") or u"").lower() else 1,
            B.elem_name(ct).lower(),
        ),
    )


def _auto_conduit_fittings(doc, ids):
    """Untagged conduit fittings joined exclusively to elements in ids."""
    mine = set(B.eid_val(i) for i in ids)
    fit_cat = int(BuiltInCategory.OST_ConduitFitting)
    out = {}
    for eid in ids:
        elem = doc.GetElement(eid)
        if elem is None:
            continue
        for c in DWV._connectors(elem):
            for ref in c.AllRefs:
                owner = ref.Owner
                if (isinstance(owner, FamilyInstance) and B.eid_val(owner.Id) not in mine and
                        B.parse_tag(owner)[0] is None and owner.Category is not None and
                        B.eid_val(owner.Category.Id) == fit_cat):
                    out[B.eid_val(owner.Id)] = owner
    return [
        o for o in out.values()
        if all(r.Owner.Id == o.Id or B.eid_val(r.Owner.Id) in mine
               for c in DWV._connectors(o) for r in c.AllRefs if r.Owner is not None)
    ]


def _existing_conduit_ids(doc, rids):
    """Return ElementIds of conduits and conduit fittings tagged with ROLE and one of rids."""
    rids = set(r for r in rids if r)
    if not rids:
        return []
    cats = List[BuiltInCategory]([BuiltInCategory.OST_Conduit, BuiltInCategory.OST_ConduitFitting])
    return [
        e.Id for e in FilteredElementCollector(doc).WherePasses(ElementMulticategoryFilter(cats))
        .WhereElementIsNotElementType()
        if (B.parse_tag(e)[1] or "").startswith(ROLE) and B.parse_tag(e)[0] in rids
    ]


def remove_conduit(doc, rids):
    """Delete previous ROLE-tagged conduits and fittings for rids. Returns deleted count."""
    ids = _existing_conduit_ids(doc, rids)
    if ids:
        ids += [o.Id for o in _auto_conduit_fittings(doc, ids)]
        doc.Delete(List[ElementId](ids))
    return len(ids)


def _has_power_connector(elem):
    try:
        for c in DWV._connectors(elem):
            if c.Domain == Domain.DomainElectrical:
                return True
    except Exception:
        pass
    return False


def _power_systems(elem):
    """Return PowerCircuit ElectricalSystems attached to elem."""
    mep = getattr(elem, "MEPModel", None)
    if mep is None:
        return []
    try:
        systems = mep.GetElectricalSystems() if hasattr(mep, "GetElectricalSystems") else mep.ElectricalSystems
        return [s for s in (systems or []) if s.SystemType == ElectricalSystemType.PowerCircuit]
    except Exception:
        return []


def _circuit_compatible(sys_elem, ckt):
    """Return True if an existing PowerCircuit matches the group's nominal voltage/poles and has headroom."""
    try:
        volts = UnitUtils.ConvertFromInternalUnits(sys_elem.Voltage, UnitTypeId.Volts)
        if abs(volts - ckt["voltage"]) > 5.0:
            return False
    except Exception:
        pass
    try:
        if sys_elem.PolesNumber != ckt["poles"]:
            return False
    except Exception:
        pass
    return True


def _circuit_non_overloaded(sys_elem):
    try:
        rating = float(sys_elem.Rating or 0.0)
        current = float(sys_elem.ApparentCurrent or 0.0)
        return sys_elem.BaseEquipment is not None and (rating <= 0.0 or current <= rating + 1e-6)
    except Exception:
        return False


def _add_to_circuit(doc, sys_elem, elems):
    """Add elements to an existing ElectricalSystem across Revit API versions."""
    try:
        eset = doc.Application.Create.NewElementSet()
        for e in elems:
            eset.Insert(e)
        sys_elem.AddToCircuit(eset)
        return True
    except Exception:
        try:
            sys_elem.AddToCircuit(List[ElementId]([e.Id for e in elems]))
            return True
        except Exception:
            return False


def _clear_old_circuits(doc, row_elems):
    """Remove or detach row elements from existing PowerCircuits before rebuilding circuits."""
    row_ids = set(B.eid_val(e.Id) for e in row_elems)
    handled = set()
    for elem in row_elems:
        for sys_elem in _power_systems(elem):
            sid = B.eid_val(sys_elem.Id)
            if sid in handled:
                continue
            handled.add(sid)
            try:
                member_ids = set(B.eid_val(m.Id) for m in sys_elem.Elements)
            except Exception:
                member_ids = set()
            if member_ids <= row_ids or len(member_ids) <= 1:
                try:
                    doc.Delete(sys_elem.Id)
                except Exception:
                    pass
            else:
                for target in [e for e in row_elems if B.eid_val(e.Id) in member_ids]:
                    try:
                        cset = ConnectorSet()
                        for c in DWV._connectors(target):
                            if c.Domain == Domain.DomainElectrical:
                                cset.Insert(c)
                        sys_elem.Remove(cset)
                    except Exception:
                        pass


def _resolve_panel(doc, opt, notes):
    panel_id = opt.get("panel_id")
    if panel_id:
        panel = doc.GetElement(panel_id if isinstance(panel_id, ElementId) else ElementId(int(panel_id)))
        if panel is not None:
            return panel
        notes.append(u"Selected panelboard was not found; checking project panels.")
    available = panel_options(doc)
    if available:
        return doc.GetElement(ElementId(available[0][1]))
    notes.append(
        u"No electrical panelboard with a distribution system was found in the project; "
        u"circuits were created unassigned (assign to a panel in Revit)."
    )
    return None


def _build_circuits(doc, grouped, row_elems, opt, action, notes):
    """Create or preserve Revit PowerCircuits for each MVP group. Returns (summaries, failed)."""
    panel = _resolve_panel(doc, opt, notes)
    summaries = []
    failed = []

    if action == "rebuild":
        _clear_old_circuits(doc, row_elems)
        doc.Regenerate()

    for ckt in grouped["circuits"]:
        devs = ckt["devices"]
        powered = [d["elem"] for d in devs if d.get("elem") is not None and _has_power_connector(d["elem"])]
        no_conn = [d["key"] for d in devs if d.get("elem") is not None and not _has_power_connector(d["elem"])]
        if no_conn:
            notes.append(
                u"{0}: skipped device(s) without an electrical power connector ({1})."
                .format(ckt["label"], u", ".join(no_conn))
            )
        if not powered:
            continue

        sys_elem = None
        kept = False
        if action == "keep_tiein":
            for e in powered:
                for candidate in _power_systems(e):
                    if _circuit_non_overloaded(candidate) and _circuit_compatible(candidate, ckt):
                        sys_elem = candidate
                        break
                if sys_elem is not None:
                    break
            if sys_elem is not None:
                kept = True
                uncircuited = [e for e in powered if not _power_systems(e)]
                if uncircuited:
                    if not _add_to_circuit(doc, sys_elem, uncircuited):
                        notes.append(
                            u"{0}: could not add {1} uncircuited device(s) to existing circuit."
                            .format(ckt["label"], len(uncircuited))
                        )

        if sys_elem is None:
            try:
                sys_elem = ElectricalSystem.Create(
                    doc, List[ElementId]([e.Id for e in powered]), ElectricalSystemType.PowerCircuit
                )
            except Exception as ex:
                failed.append(u"{0}: circuit not created ({1})".format(ckt["label"], ex))
                continue
            if sys_elem is None:
                failed.append(u"{0}: ElectricalSystem.Create returned None.".format(ckt["label"]))
                continue

            p_name = sys_elem.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_NAME)
            if p_name is not None and not p_name.IsReadOnly:
                try:
                    p_name.Set(ckt["label"])
                except Exception:
                    pass
            p_rat = sys_elem.get_Parameter(BuiltInParameter.RBS_ELEC_CIRCUIT_RATING_PARAM)
            if p_rat is not None and not p_rat.IsReadOnly:
                try:
                    p_rat.Set(UnitUtils.ConvertToInternalUnits(float(ckt["rating_a"]), UnitTypeId.Amperes))
                except Exception:
                    pass
            if panel is not None:
                try:
                    sys_elem.SelectPanel(panel)
                except Exception as ex:
                    notes.append(u"{0}: panel assignment failed ({1}).".format(ckt["label"], ex))

        panel_name = u""
        ckt_num = u""
        try:
            if sys_elem.BaseEquipment is not None:
                panel_name = sys_elem.PanelName or u""
                ckt_num = sys_elem.CircuitNumber or u""
        except Exception:
            pass
        summaries.append({
            "key": ckt["key"],
            "label": ckt["label"],
            "elem_id": sys_elem.Id,
            "panel": panel_name,
            "number": ckt_num,
            "rating_a": ckt["rating_a"],
            "va": ckt["va"],
            "device_count": len(powered),
            "kept": kept,
        })
    return summaries, failed


def _gather_devices(doc, row, rf):
    """Read electrical devices in a restroom row into pure-Python-ready dicts + Revit elements."""
    devices = []
    for inf in row:
        for mid in inf.member_ids:
            elem = doc.GetElement(mid)
            if not isinstance(elem, FamilyInstance):
                continue
            _rid, role = B.parse_tag(elem)
            if not _is_elec_role(role):
                continue
            pt_xyz = B.element_point(elem)
            if pt_xyz is None:
                continue
            kind = "light" if role.startswith("light") else role
            devices.append({
                "key": role,
                "kind": kind,
                "pt": rf.apz(pt_xyz),
                "elem_id": B.eid_val(elem.Id),
                "elem": elem,
                "va": None,
            })
    return devices


def _check_conduit_clash_details(doc, conduit_ids, riser_owner_map):
    """Run mepclash.check_detailed, exempting a conduit riser's intentional contact with its own device box."""
    detailed = MC.check_detailed(doc, conduit_ids)
    if not riser_owner_map:
        return detailed
    return [
        d for d in detailed
        if not (d["elem_id"] in riser_owner_map and d["other_id"] == riser_owner_map[d["elem_id"]])
    ]


def _check_conduit_clashes(doc, conduit_ids, riser_owner_map):
    """Run mepclash checks, exempting a conduit riser's intentional contact with its own device box."""
    return [d["message"] for d in _check_conduit_clash_details(doc, conduit_ids, riser_owner_map)]


def _draw_conduit_trial(doc, rf, rid, ctype, devices, ceiling_h, p_main, a_lo, a_hi, d_room, offset, exit_side):
    """Plan, create, join, and clash-check EMT conduit inside a SubTransaction trial."""
    pl = EM.plan_conduit(
        devices, ceiling_h, p_main, a_lo, a_hi, d_room,
        main_z_offset=offset, exit_side=exit_side,
    )
    if pl.problems:
        return {"plan": pl, "ids": [], "failed": list(pl.problems), "clashes": [], "issues": []}

    math_clashes = EM.clearance_errors(pl)
    if math_clashes:
        return {"plan": pl, "ids": [], "failed": math_clashes, "clashes": math_clashes, "issues": []}

    if not pl.runs:
        return {"plan": pl, "ids": [], "failed": [], "clashes": [], "issues": []}

    conduits = []
    ids = []
    failed = []
    failed_issues = []
    riser_owner_map = {}

    for idx, (_ckt_key, p0, p1, dia_in, _role) in enumerate(pl.runs):
        pa, pb = rf.xyz(p0), rf.xyz(p1)
        if pa.DistanceTo(pb) < 0.02:
            conduits.append(None)
            msg = u"Conduit run {0} is too short for Revit.".format(idx + 1)
            failed.append(msg)
            failed_issues.append({"pt": (float(pa.X), float(pa.Y), float(pa.Z)), "message": msg})
            continue
        try:
            con = Conduit.Create(doc, ctype.Id, pa, pb, rf.level.Id)
            dp = con.get_Parameter(BuiltInParameter.RBS_CONDUIT_DIAMETER_PARAM)
            if dp is not None and not dp.IsReadOnly:
                dp.Set(dia_in * IN)
            B.tag(con, rid, "elec_conduit")
            conduits.append(con)
            ids.append(con.Id)
            if idx in pl.riser_devices:
                riser_owner_map[B.eid_val(con.Id)] = pl.riser_devices[idx]
        except Exception as ex:
            conduits.append(None)
            msg = u"Conduit run {0} failed: {1}".format(idx + 1, ex)
            failed.append(msg)
            failed_issues.append({"pt": (float(pa.X), float(pa.Y), float(pa.Z)), "message": msg})

    doc.Regenerate()

    for kind, ckt_key, at, _role, (i0, i1) in pl.joints:
        c0, c1 = conduits[i0], conduits[i1]
        at_xyz = rf.xyz(at)
        if c0 is None or c1 is None:
            msg = u"{0} {1}: missing conduit segment at elbow.".format(ckt_key, kind)
            failed.append(msg)
            failed_issues.append({"pt": (float(at_xyz.X), float(at_xyz.Y), float(at_xyz.Z)), "message": msg})
            continue
        try:
            fit = doc.Create.NewElbowFitting(DWV._near(c0, at_xyz), DWV._near(c1, at_xyz))
            if fit is not None:
                B.tag(fit, rid, "elec_conduit")
                ids.append(fit.Id)
                owner_id = riser_owner_map.get(B.eid_val(c0.Id))
                if owner_id is None:
                    owner_id = riser_owner_map.get(B.eid_val(c1.Id))
                if owner_id is not None:
                    riser_owner_map[B.eid_val(fit.Id)] = owner_id
        except Exception as ex:
            msg = u"{0} elbow failed: {1}".format(ckt_key, ex)
            failed.append(msg)
            failed_issues.append({"pt": (float(at_xyz.X), float(at_xyz.Y), float(at_xyz.Z)), "message": msg})

    doc.Regenerate()
    clashes = []
    clash_details = []
    if ids and not failed:
        clash_details = _check_conduit_clash_details(doc, ids, riser_owner_map)
        clashes = [d["message"] for d in clash_details]
        failed.extend(clashes)
    issues = list(failed_issues) + clash_details

    return {"plan": pl, "ids": ids, "failed": failed, "clashes": clashes, "issues": issues}


def _build_clear_conduit(doc, rf, rid, ctype, devices, ceiling_h, p_main, a_lo, a_hi, d_room, exit_side):
    """Run SubTransaction trials across conduit band offsets; fall back to best partial/clashing run."""
    offsets = MB.plan_bands(ceiling_h)["conduit"]["offsets"]
    attempts = []
    best = None

    for idx, offset in enumerate(offsets):
        trial = SubTransaction(doc)
        if trial.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start an electrical conduit routing trial.")
        try:
            res = _draw_conduit_trial(
                doc, rf, rid, ctype, devices, ceiling_h, p_main, a_lo, a_hi, d_room, offset, exit_side
            )
            clashes = res.get("clashes") or []
            failed = res.get("failed") or []
            if not clashes and not failed:
                if trial.Commit() != TransactionStatus.Committed:
                    raise RuntimeError(u"Could not commit the conduit routing trial.")
                notes = []
                if offset:
                    notes.append(
                        u'EMT conduit routed at {0:+.2g}" elevation offset to clear detected obstacles.'
                        .format(offset)
                    )
                res["notes"] = notes
                res.setdefault("markers", [])
                return res

            if res.get("ids"):
                score = (len(clashes) + len(failed), abs(offset), idx)
                if best is None or score < best[0]:
                    best = (score, offset)
            why = u"; ".join(clashes or failed)
            attempts.append(u'{0:g}" offset: {1}'.format(offset, why))
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back a conflicting conduit trial.")
        except Exception as ex:
            if trial.GetStatus() == TransactionStatus.Started:
                if trial.RollBack() != TransactionStatus.RolledBack:
                    raise RuntimeError(u"Could not roll back conduit trial after: {0}".format(ex))
            raise

    if best is None:
        raise ValueError(
            u"Electrical conduit not built: no tested conduit elevation cleared the reported conflicts. "
            + u" | ".join(attempts)
        )

    _score, best_offset = best
    trial = SubTransaction(doc)
    if trial.Start() != TransactionStatus.Started:
        raise RuntimeError(u"Could not start fallback electrical conduit routing trial.")
    try:
        res = _draw_conduit_trial(
            doc, rf, rid, ctype, devices, ceiling_h, p_main, a_lo, a_hi, d_room, best_offset, exit_side
        )
        issues = res.get("issues") or []
        markers = MC.place_issue_markers(doc, issues, rid=rid) if issues else []
        res["markers"] = markers
        if trial.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"Could not commit fallback conduit routing trial.")
        notes = []
        if best_offset:
            notes.append(
                u'EMT conduit routed at {0:+.2g}" elevation offset (best available elevation).'
                .format(best_offset)
            )
        if markers:
            notes.append(
                u"{0} 3D red issue sphere(s) mark remaining conduit routing conflicts.".format(len(markers))
            )
        else:
            notes.append(
                u"EMT conduit committed with unresolved routing issues; review reported failures."
            )
        res["notes"] = notes
        return res
    except Exception as ex:
        if trial.GetStatus() == TransactionStatus.Started:
            if trial.RollBack() != TransactionStatus.RolledBack:
                raise RuntimeError(u"Could not roll back fallback conduit trial after: {0}".format(ex))
        raise


def _row_rooms(doc, row):
    """Return Revit Room elements corresponding to restrooms in row."""
    all_rooms = [
        r for r in FilteredElementCollector(doc).OfCategory(BuiltInCategory.OST_Rooms)
        if isinstance(r, Room) and r.Location is not None and r.Area > 0
    ]
    matched = []
    seen = set()
    for inf in row:
        fr = inf.room_frame()
        probe = fr.pt(inf.W / 2.0, inf.D / 2.0, 12.0)
        for room in all_rooms:
            rid_match = B.parse_tag(room)[0] == inf.rid
            if not rid_match:
                try:
                    rid_match = room.IsPointInRoom(probe)
                except Exception:
                    rid_match = False
            if rid_match and (inf.phase is None or TR.phase_of(room) == inf.phase):
                val = B.eid_val(room.Id)
                if val not in seen:
                    seen.add(val)
                    matched.append(room)
                break
    return matched


def _run_row(doc, row, opt):
    """Execute circuit and conduit build for one restroom row inside an open transaction."""
    action = opt.get("action", "rebuild")
    ceiling_h = float(opt.get("ceiling_h") or 96.0)
    want_circuits = opt.get("want_circuits", True)
    want_conduit = opt.get("want_conduit", True)
    exit_side = opt.get("exit_side", "front")

    rf, _fx, kw, gnotes, ref = DWV.gather(doc, row, ceiling_h)
    rids = set(inf.rid for inf in row if inf.rid)
    d_room = max([rf.apz(inf.room_frame().pt(0.0, inf.D))[1] for inf in row] or [72.0])

    devices = _gather_devices(doc, row, rf)
    grouped = EM.group_circuits(devices)
    notes = [n for n in gnotes if n.startswith(u"No wall behind")] + list(grouped["low_voltage_notes"])
    failed = []
    circuits = []
    ids = []
    markers = []
    purged = 0
    plan = None

    if opt.get("clear_markers"):
        MC.clear_issue_markers(doc, rids | set(r for r in (opt.get("extra_rids") or ()) if r))

    if not devices:
        notes.append(u"No tagged electrical devices found in the restroom row.")
    else:
        if want_circuits:
            row_elems = [d["elem"] for d in devices if d.get("elem") is not None]
            circuits, c_failed = _build_circuits(doc, grouped, row_elems, opt, action, notes)
            failed.extend(c_failed)

        if want_conduit:
            existing = _existing_conduit_ids(doc, rids)
            if action == "keep_tiein" and existing:
                notes.append(u"Existing EMT conduit kept ({0} element(s)).".format(len(existing)))
                ids = existing
            else:
                if action == "rebuild":
                    purged = remove_conduit(doc, rids)
                ctype_name = opt.get("conduit_type")
                ctype = pick_conduit_type(doc, ctype_name)
                if ctype is None:
                    if ctype_name:
                        raise ValueError(u'Conduit type "{0}" was not found in the project.'.format(ctype_name))
                    raise ValueError(u"Electrical conduit not built: no ConduitType is loaded in the project.")
                con_res = _build_clear_conduit(
                    doc, rf, ref.rid, ctype, devices, ceiling_h,
                    kw["p_main"], kw["a_lo"], kw["a_hi"], d_room, exit_side,
                )
                plan = con_res["plan"]
                ids = con_res["ids"]
                markers = con_res.get("markers") or []
                failed.extend(con_res.get("failed") or [])
                notes.extend(con_res.get("notes") or [])
                notes.extend(plan.notes)

    doc.Regenerate()
    power_checks = []
    for room in _row_rooms(doc, row):
        try:
            power_checks.extend(PC.room_checks(doc, room))
        except Exception as ex:
            notes.append(u"Power check skipped for room {0}: {1}".format(B.eid_val(room.Id), ex))

    return {
        "ids": ids,
        "circuits": circuits,
        "plan": plan,
        "notes": notes,
        "failed": failed,
        "markers": markers,
        "purged": purged,
        "power_checks": power_checks,
    }


def build(doc, restroom_ids, opt=None):
    """Build or update electrical circuits and EMT conduit for restroom rows containing restroom_ids."""
    opt = opt or {}
    infos = DWV._infos(doc)
    seed_ids = [_as_int(g) for g in restroom_ids]
    rows = DWV.row_infos(doc, infos, seed_ids)
    if not rows:
        raise ValueError(u"Electrical network not built: no restroom row was found.")

    results = []
    own_tx = not doc.IsModifiable
    if own_tx:
        tx = Transaction(doc, "ODI electrical network")
        tx.Start()
    else:
        tx = SubTransaction(doc)
        if tx.Start() != TransactionStatus.Started:
            raise RuntimeError(u"Could not start electrical sub-transaction.")
    try:
        for row in rows:
            results.append(_run_row(doc, row, opt))
        if tx.Commit() != TransactionStatus.Committed:
            raise RuntimeError(u"Electrical transaction did not commit.")
    except Exception:
        if tx.GetStatus() == TransactionStatus.Started:
            tx.RollBack()
        raise
    return results


def report(r):
    """Return formatted summary lines for one row's electrical build result."""
    lines = []
    for c in r.get("circuits") or []:
        panel_txt = u"{0} / {1}".format(c["panel"], c["number"] or u"?") if c["panel"] else u"unassigned"
        state_txt = u"kept" if c.get("kept") else u"created"
        lines.append(
            u"  Circuit {0}: {1} ({2:.0f} VA, {3:.0f} A, {4} device(s), panel: {5})"
            .format(state_txt, c["label"], c["va"], c["rating_a"], c["device_count"], panel_txt)
        )
    pl = r.get("plan")
    if pl is not None:
        lines.extend([u"  " + x for x in pl.lines])
        lines.extend([u"  check: " + x for x in pl.problems])
        lines.append(
            u"  {0} conduit / fitting element(s) placed (ODI Item Key elec_conduit); EMT {1:.0f} ft."
            .format(len(r.get("ids") or []), EM.total_length_ft(pl))
        )
    elif r.get("ids"):
        lines.append(u"  {0} existing conduit / fitting element(s) kept.".format(len(r["ids"])))
    if r.get("markers"):
        lines.append(u"  {0} 3D issue marker(s) placed (ODI Item Key mep_issue).".format(len(r["markers"])))
    if r.get("purged"):
        lines.append(u"  {0} previous conduit / fitting element(s) removed first.".format(r["purged"]))
    pchecks = r.get("power_checks") or []
    if pchecks:
        fails = [c for c in pchecks if not c.ok and c.severity == "fail"]
        warns = [c for c in pchecks if not c.ok and c.severity != "fail"]
        lines.append(
            u"  Power checks: {0} ok, {1} warning(s), {2} fail(s)."
            .format(len([c for c in pchecks if c.ok]), len(warns), len(fails))
        )
    lines.extend([u"  - " + n for n in (r.get("notes") or [])])
    lines.extend([u"  Failed: " + f for f in (r.get("failed") or [])])
    return lines
