# -*- coding: utf-8 -*-
"""Pure-Python HVAC branch duct sizing, routing, and clearance checks for ADA restrooms.

Uses row coordinates in inches (same convention as dwvmath / supplymath):
    a   along the row (the wet wall)
    p   across the room (+ into the room; p_main is behind the wet wall finish)
    z   above finished floor (ceiling_h + offset)
"""

from adarestroom import catalog as C
from adarestroom import mepbudget as MB
from adarestroom import pipegraph as G
from adarestroom import plumbing as P

MIN_SEGMENT_IN = 2.0
MIN_ELBOW_RISE_FACTOR = 1.5
EXIT_PAST_IN = 12.0
HORIZ_CLEAR_IN = 4.0


def duct_diameter_for_cfm(cfm):
    """Return round branch duct diameter (in) keeping velocity <= 700 FPM."""
    q = float(cfm)
    if q <= 75.0:
        return 6.0
    if q <= 140.0:
        return 7.0
    if q <= 210.0:
        return 8.0
    if q <= 320.0:
        return 10.0
    return 12.0


def size_ventilation(wc_count, urinal_count, has_supply=True):
    """Return exhaust/supply airflows (CFM) and round branch diameters (in)."""
    exhaust_cfm, continuous_cfm = P.exhaust_cfm(wc_count, urinal_count)
    supply_cfm = int(round(exhaust_cfm * C.SUPPLY_RATIO)) if has_supply else 0
    exhaust_dia = duct_diameter_for_cfm(exhaust_cfm)
    supply_dia = duct_diameter_for_cfm(supply_cfm) if has_supply and supply_cfm > 0 else None
    return {
        "exhaust_cfm": exhaust_cfm,
        "continuous_cfm": continuous_cfm,
        "supply_cfm": supply_cfm,
        "exhaust_dia": exhaust_dia,
        "supply_dia": supply_dia,
    }


class DuctPlan(object):
    """Planned HVAC branch ductwork in row coordinates (inches)."""

    def __init__(self):
        self.runs = []      # (kind, p0, p1, dia, role)
        self.joints = []    # (kind, duct_kind, at, role, (i0, i1))
        self.ends = []      # (kind, pt, item_key)
        self.lines = []
        self.problems = []

    def run(self, kind, p0, p1, dia, role):
        self.runs.append((kind, tuple(float(v) for v in p0), tuple(float(v) for v in p1), float(dia), role))
        return len(self.runs) - 1

    def joint(self, kind, duct_kind, at, role, pieces):
        self.joints.append((kind, duct_kind, tuple(at), role, tuple(pieces)))


def total_length_ft(pl, kind=None):
    """Total planned duct length (feet) for all runs or one duct kind."""
    total_in = 0.0
    for k, p0, p1, _dia, _role in pl.runs:
        if kind is None or k == kind:
            total_in += G._dist(p0, p1)
    return total_in / 12.0


def _collapse_polyline(pts):
    """Remove duplicate points and collinear intermediate vertices."""
    clean = [tuple(pts[0])]
    for p in pts[1:]:
        q = tuple(p)
        if G._dist(clean[-1], q) > 1e-5:
            clean.append(q)
    i = 1
    while i < len(clean) - 1:
        u = G._unit(G._sub(clean[i], clean[i - 1]))
        v = G._unit(G._sub(clean[i + 1], clean[i]))
        if G._dot(u, v) > 0.9999:
            clean.pop(i)
        else:
            i += 1
    return clean


def _segments_valid(pts):
    """Return True if every segment in pts has length >= MIN_SEGMENT_IN."""
    if len(pts) < 2:
        return False
    for p0, p1 in zip(pts, pts[1:]):
        if G._dist(p0, p1) < MIN_SEGMENT_IN - 1e-6:
            return False
    return True


def _self_clear(full_pts, dia):
    """Return True when non-adjacent segments of one duct keep >= dia + MB.GAP_IN spacing."""
    segs = list(zip(full_pts, full_pts[1:]))
    required = dia + MB.GAP_IN
    for i in range(len(segs)):
        for j in range(i + 2, len(segs)):
            if G.segment_distance(segs[i][0], segs[i][1], segs[j][0], segs[j][1]) < required - 1e-6:
                return False
    return True


def _path_clear(pts, dia, placed_runs, min_extra=HORIZ_CLEAR_IN, skip_vert=None, vert_pt=None):
    """Return True when every segment of pts keeps required spacing from placed_runs and itself."""
    full_pts = _collapse_polyline(([vert_pt] + pts) if vert_pt is not None else pts)
    if not _self_clear(full_pts, dia):
        return False
    for p0, p1 in zip(pts, pts[1:]):
        for o_kind, q0, q1, o_dia in placed_runs:
            if skip_vert is not None and (o_kind, q0, q1, o_dia) == skip_vert:
                continue
            required = (dia + o_dia) / 2.0 + min_extra
            if G.segment_distance(p0, p1, q0, q1) < required - 1e-6:
                return False
    return True


def _exit_candidates(a, p, z_h, p_exit, dia, a_lo, a_hi, placed_runs):
    """Generate candidate orthogonal horizontal exit paths from (a, p, z_h) to p_exit."""
    dp = p_exit - p
    dp_sign = 1.0 if dp >= 0.0 else -1.0
    if abs(dp) < MIN_SEGMENT_IN:
        p_exit = p + dp_sign * MIN_SEGMENT_IN

    a_lanes = [a]
    for _okind, q0, q1, o_dia in placed_runs:
        req = (dia + o_dia) / 2.0 + HORIZ_CLEAR_IN
        for qa in (q0[0], q1[0]):
            for cand in (qa + req, qa - req):
                if abs(cand - a) >= MIN_SEGMENT_IN - 1e-6:
                    a_lanes.append(cand)
    self_step = dia + HORIZ_CLEAR_IN
    a_lanes.extend([a + self_step, a - self_step, a + MIN_SEGMENT_IN, a - MIN_SEGMENT_IN])

    # Deduplicate while preserving order
    unique_lanes = []
    for cand in a_lanes:
        if not any(abs(cand - u) < 1e-4 for u in unique_lanes):
            unique_lanes.append(cand)

    p_turns = [p]
    span = abs(p_exit - p)
    for step in (MIN_SEGMENT_IN, 4.0, 8.0, 12.0, 18.0, self_step):
        if span >= step + MIN_SEGMENT_IN - 1e-6:
            p_turns.append(p + dp_sign * step)
            p_turns.append(p_exit - dp_sign * step)

    paths = []
    for lane in unique_lanes:
        if abs(lane - a) < 1e-5:
            pts = _collapse_polyline([(a, p, z_h), (a, p_exit, z_h)])
            if _segments_valid(pts):
                paths.append((lane, 0, pts))
            continue
        if abs(lane - a) < MIN_SEGMENT_IN - 1e-6:
            continue
        for pt_turn in p_turns:
            if abs(pt_turn - p) < 1e-5:
                pts = _collapse_polyline([(a, p, z_h), (lane, p, z_h), (lane, p_exit, z_h)])
            else:
                pts = _collapse_polyline([
                    (a, p, z_h), (a, pt_turn, z_h), (lane, pt_turn, z_h), (lane, p_exit, z_h)
                ])
            if _segments_valid(pts):
                overshoot = max(0.0, a_lo - lane, lane - a_hi)
                paths.append((lane, overshoot, pts))

    def _score(item):
        lane, overshoot, pts = item
        length = sum(G._dist(x, y) for x, y in zip(pts, pts[1:]))
        is_staggered = 0 if abs(lane - a) < 1e-5 else 1
        return (overshoot > 1e-4, overshoot, is_staggered, abs(lane - a), len(pts), length)

    paths.sort(key=_score)
    return [pts for _lane, _ov, pts in paths]


def _tiein_candidates(a, p, z_h, ta, tp, tz, dia, placed_runs):
    """Generate candidate orthogonal L/Z horizontal paths (plus optional vertical leg) to (ta, tp, tz)."""
    da, dp = ta - a, tp - p
    raw_paths = []

    if abs(da) < 0.25 and abs(dp) < 0.25:
        raw_paths.append([(a, p, z_h)])
    elif abs(da) < 0.25 and abs(dp) >= MIN_SEGMENT_IN - 1e-6:
        raw_paths.append([(a, p, z_h), (a, tp, z_h)])
    elif abs(dp) < 0.25 and abs(da) >= MIN_SEGMENT_IN - 1e-6:
        raw_paths.append([(a, p, z_h), (ta, p, z_h)])
    else:
        if abs(da) >= MIN_SEGMENT_IN - 1e-6 and abs(dp) >= MIN_SEGMENT_IN - 1e-6:
            raw_paths.append([(a, p, z_h), (a, tp, z_h), (ta, tp, z_h)])
            raw_paths.append([(a, p, z_h), (ta, p, z_h), (ta, tp, z_h)])

        a_mids = [0.5 * (a + ta)]
        p_mids = [0.5 * (p + tp)]
        self_step = dia + HORIZ_CLEAR_IN
        for offset in (4.0, 8.0, 12.0, self_step, -4.0, -8.0, -12.0, -self_step):
            a_mids.extend([a + offset, ta + offset])
            p_mids.extend([p + offset, tp + offset])
        for _okind, q0, q1, o_dia in placed_runs:
            req = (dia + o_dia) / 2.0 + HORIZ_CLEAR_IN
            for qa in (q0[0], q1[0]):
                a_mids.extend([qa + req, qa - req])
            for qp in (q0[1], q1[1]):
                p_mids.extend([qp + req, qp - req])

        for am in a_mids:
            if abs(am - a) >= MIN_SEGMENT_IN - 1e-6 and abs(ta - am) >= MIN_SEGMENT_IN - 1e-6:
                raw_paths.append([(a, p, z_h), (am, p, z_h), (am, tp, z_h), (ta, tp, z_h)])
        for pm in p_mids:
            if abs(pm - p) >= MIN_SEGMENT_IN - 1e-6 and abs(tp - pm) >= MIN_SEGMENT_IN - 1e-6:
                raw_paths.append([(a, p, z_h), (a, pm, z_h), (ta, pm, z_h), (ta, tp, z_h)])

    has_vert_end = abs(tz - z_h) >= MIN_SEGMENT_IN - 1e-6
    valid = []
    for raw in raw_paths:
        pts = list(raw)
        if has_vert_end:
            pts.append((pts[-1][0], pts[-1][1], tz))
        pts = _collapse_polyline(pts)
        if _segments_valid(pts):
            valid.append(pts)

    valid.sort(key=lambda pts: (len(pts), sum(G._dist(x, y) for x, y in zip(pts, pts[1:]))))
    return valid


def _pick_clear_path(candidates, dia, placed_runs, skip_vert=None, vert_pt=None):
    """Pick first candidate satisfying HORIZ_CLEAR_IN, falling back to MB.GAP_IN."""
    for pts in candidates:
        if _path_clear(pts, dia, placed_runs, min_extra=HORIZ_CLEAR_IN, skip_vert=skip_vert, vert_pt=vert_pt):
            return pts, True
    for pts in candidates:
        if _path_clear(pts, dia, placed_runs, min_extra=MB.GAP_IN, skip_vert=skip_vert, vert_pt=vert_pt):
            return pts, False
    for pts in candidates:
        full_pts = _collapse_polyline(([vert_pt] + pts) if vert_pt is not None else pts)
        if _self_clear(full_pts, dia):
            return pts, False
    return (candidates[0] if candidates else None), False


def plan(terminals, ceiling_h, p_main, a_lo, a_hi, d_room,
         main_z_offset=0.0, exit_side="front", tiein_targets=None):
    """Plan vertical risers and horizontal corridor/tie-in branch runs in BAND_DUCT.

    terminals: list of dicts {"key": str, "kind": "exhaust"|"supply", "pt": (a, p, z), "cfm": num, "dia": num}.
    """
    pl = DuctPlan()
    if not terminals:
        return pl

    bands = MB.plan_bands(ceiling_h)
    duct_band = bands["duct"]
    z_duct = duct_band["center"] + float(main_z_offset)
    tiein_targets = tiein_targets or {}
    p_exit = float(d_room) + EXIT_PAST_IN if exit_side == "front" else float(p_main) - EXIT_PAST_IN

    norm = []
    for t in terminals:
        kind = t["kind"]
        pt = tuple(float(x) for x in t["pt"])
        cfm = float(t.get("cfm") or 0.0)
        dia = float(t.get("dia") or duct_diameter_for_cfm(cfm or 70.0))
        norm.append({
            "key": t["key"],
            "kind": kind,
            "pt": pt,
            "cfm": cfm,
            "dia": dia,
        })

    def _sort_key(item):
        tgt = tiein_targets.get(item["kind"])
        if tgt is not None:
            return (0, G._dist(item["pt"][:2], (float(tgt[0]), float(tgt[1]))), item["pt"][0], item["key"])
        return (1, abs(p_exit - item["pt"][1]), item["pt"][0], item["key"])

    ordered = sorted(norm, key=_sort_key)

    placed_runs = []    # (kind, p0, p1, dia)
    tiein_used = {}     # kind -> count already routed to tiein_targets[kind]

    for item in ordered:
        key = item["key"]
        kind = item["kind"]
        pt = item["pt"]
        a, p, z = pt
        cfm = item["cfm"]
        dia = item["dia"]

        min_rise = MIN_ELBOW_RISE_FACTOR * dia + MIN_SEGMENT_IN
        z_target = max(z_duct, z + min_rise)
        dz = z_target - z
        has_vert = abs(dz) >= MIN_SEGMENT_IN - 1e-6
        if has_vert:
            z_h = z_target
        elif abs(dz) < 0.25:
            z_h = z
        elif duct_band["lo"] - 1e-6 <= z <= duct_band["hi"] + 1e-6:
            z_h = z
        else:
            z_h = z_target
            pl.problems.append(
                u'{0}: vertical offset {1:.2f}" to duct band is below 2.0" minimum.'.format(key, abs(dz))
            )

        vert_rec = None
        if has_vert:
            vert_rec = (kind, pt, (a, p, z_h), dia)
            placed_runs.append(vert_rec)

        tgt = tiein_targets.get(kind)
        if tgt is not None:
            ta = float(tgt[0])
            tp = float(tgt[1])
            tz = float(tgt[2]) if len(tgt) > 2 else z_h
            idx_used = tiein_used.get(kind, 0)
            tiein_used[kind] = idx_used + 1
            if idx_used > 0:
                ta = ta + idx_used * (dia + HORIZ_CLEAR_IN)
            cands = _tiein_candidates(a, p, z_h, ta, tp, tz, dia, placed_runs)
        else:
            cands = _exit_candidates(a, p, z_h, p_exit, dia, float(a_lo), float(a_hi), placed_runs)

        horiz_pts, clear_4 = _pick_clear_path(
            cands, dia, placed_runs, skip_vert=vert_rec, vert_pt=pt if has_vert else None
        )
        if horiz_pts is None:
            pl.problems.append(u"{0}: could not generate an orthogonal duct path with >= 2.0\" segments.".format(key))
            continue
        if not clear_4:
            pl.problems.append(
                u'{0}: horizontal clearance < {1:g}" around duct run; review spacing.'.format(
                    key, dia + HORIZ_CLEAR_IN
                )
            )

        full_pts = ([pt] + horiz_pts) if has_vert else list(horiz_pts)
        full_pts = _collapse_polyline(full_pts)

        role = "hvac_{0}".format(kind)
        prev_idx = None
        for p0, p1 in zip(full_pts, full_pts[1:]):
            idx = pl.run(kind, p0, p1, dia, role)
            rec = (kind, p0, p1, dia)
            if rec != vert_rec:
                placed_runs.append(rec)
            if prev_idx is not None:
                pl.joint("elbow", kind, p0, role, (prev_idx, idx))
            prev_idx = idx

        pl.ends.append((kind, pt, key))
        end_pt = full_pts[-1]
        pl.lines.append(
            u'{0} ({1}): {2:g}" round duct, {3:g} cfm -> ({4:.1f}, {5:.1f}, {6:.1f})'.format(
                kind.upper(), key, dia, cfm, end_pt[0], end_pt[1], end_pt[2]
            )
        )

    return pl


def clearance_errors(pl):
    """Verify non-joined runs in pl.runs do not clash (segment_distance < (d1 + d2)/2.0 + MB.GAP_IN)."""
    joined = set()
    errors = []
    for jkind, dkind, at, _role, pieces in pl.joints:
        if jkind != "elbow" or len(pieces) != 2 or any(
            not isinstance(i, int) or i < 0 or i >= len(pl.runs) or pl.runs[i][0] != dkind or
            min(G._dist(at, p) for p in pl.runs[i][1:3]) > 0.05
            for i in pieces
        ):
            errors.append(u"{0} {1}: elbow does not join its planned duct ends.".format(dkind.upper(), jkind))
            continue
        joined.add(tuple(sorted((pieces[0], pieces[1]))))

    for i, (kind, p0, p1, dia, _role) in enumerate(pl.runs):
        if G._dist(p0, p1) < 0.24:
            errors.append(u"{0} run {1}: duct segment is too short for Revit.".format(kind.upper(), i + 1))
        for j in range(i + 1, len(pl.runs)):
            other_kind, q0, q1, other_dia, _other_role = pl.runs[j]
            if (i, j) in joined:
                if G._collinear_overlap((p0, p1), (q0, q1)) > 1e-6:
                    errors.append(u"{0} run {1} overlaps joined {2} run {3}.".format(
                        kind.upper(), i + 1, other_kind.upper(), j + 1
                    ))
                continue
            required = (dia + other_dia) / 2.0 + MB.GAP_IN
            distance = G.segment_distance(p0, p1, q0, q1)
            if distance < required - 1e-6:
                errors.append(
                    u'{0} run {1} and {2} run {3}: {4:.3f}" centre spacing; {5:.3f}" required.'.format(
                        kind.upper(), i + 1, other_kind.upper(), j + 1, distance, required
                    )
                )
    return errors
