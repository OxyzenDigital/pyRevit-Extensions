# -*- coding: utf-8 -*-
"""Pure-Python electrical circuit grouping and 3D EMT conduit routing for ADA restrooms.

All coordinates are in row inches:
    a   along the row (the wet wall)
    p   across the room (+ into the rooms; p_main < 0 in the wet-wall chase)
    z   above the finished floor (level elevation = 0.0)

Zero Autodesk.Revit imports so CPython 3 tests run cleanly offline.
"""

from adarestroom import mepbudget as MB
from adarestroom import pipegraph as G

CONDUIT_SIZES = {"lighting_fan": 0.5, "gfci": 0.75, "dryer": 0.75}
DEFAULT_VA = {
    "light": 40.0,
    "switch": 0.0,
    "exhaust_fan": 120.0,
    "emergency": 25.0,
    "gfci": 180.0,
    "dryer": 1800.0,
}

STROBE_NOTE = (
    u"Fire alarm visual strobe: connect to building FACP / NAC circuit "
    u"(low-voltage, not 120V power)."
)

_CIRCUIT_SPECS = (
    (
        "lighting_fan",
        u"Lighting & Exhaust Fan",
        20.0,
        120.0,
        CONDUIT_SIZES["lighting_fan"],
        ("light", "switch", "exhaust_fan", "emergency"),
    ),
    (
        "gfci",
        u"GFCI Receptacle",
        20.0,
        120.0,
        CONDUIT_SIZES["gfci"],
        ("gfci",),
    ),
    (
        "dryer",
        u"Hand Dryer (Dedicated)",
        20.0,
        120.0,
        CONDUIT_SIZES["dryer"],
        ("dryer",),
    ),
)

_KNOWN_KINDS = ("switch", "exhaust_fan", "emergency", "gfci", "dryer", "strobe")
_CEILING_KINDS = ("light", "exhaust_fan")
_HEADER_STEP = 4.0
_LANE_STEP = 1.25
_MIN_SEG_IN = 0.25
_JOG_STEP_IN = 4.0


def _infer_kind(device):
    """Infer normalized electrical device kind from device dict."""
    raw = (device.get("kind") or device.get("key") or u"").strip().lower()
    if raw.startswith("light"):
        return "light"
    if raw in _KNOWN_KINDS:
        return raw
    if raw.startswith("exhaust"):
        return "exhaust_fan"
    for kind in _KNOWN_KINDS:
        if raw.startswith(kind):
            return kind
    return raw


def group_circuits(devices):
    """Group electrical devices into NEC-aligned MVP 120V branch circuits and low-voltage notes.

    devices: list of dicts {"key": ..., "kind": ..., "pt": (a, p, z), "elem_id": ..., "va": ...}
    Returns {"circuits": [...], "low_voltage_notes": [...]}.
    """
    buckets = dict((spec[0], []) for spec in _CIRCUIT_SPECS)
    has_strobe = False

    for dev in (devices or []):
        kind = _infer_kind(dev)
        if kind == "strobe":
            has_strobe = True
            continue
        va_raw = dev.get("va")
        va = DEFAULT_VA.get(kind, 0.0) if va_raw is None else float(va_raw)
        pt = dev.get("pt")
        norm = {
            "key": dev.get("key") or kind,
            "kind": kind,
            "pt": tuple(float(v) for v in pt) if pt is not None else (0.0, 0.0, 0.0),
            "elem_id": dev.get("elem_id"),
            "va": va,
        }
        for ckt_key, _label, _rating, _volts, _dia, kinds in _CIRCUIT_SPECS:
            if kind in kinds:
                buckets[ckt_key].append(norm)
                break

    circuits = []
    for ckt_key, label, rating_a, voltage, conduit_in, _kinds in _CIRCUIT_SPECS:
        devs = buckets[ckt_key]
        if not devs:
            continue
        circuits.append({
            "key": ckt_key,
            "label": label,
            "rating_a": rating_a,
            "voltage": voltage,
            "poles": 1,
            "conduit_in": conduit_in,
            "devices": devs,
            "elem_ids": [d["elem_id"] for d in devs if d.get("elem_id") is not None],
            "va": sum(d["va"] for d in devs),
        })

    low_voltage_notes = [STROBE_NOTE] if has_strobe else []
    return {"circuits": circuits, "low_voltage_notes": low_voltage_notes}


class ConduitPlan(object):
    """Planned 3D EMT conduit network for a row of restrooms."""

    def __init__(self):
        self.runs = []      # (ckt_key, p0, p1, dia_in, role)
        self.joints = []    # (kind, ckt_key, at, role, (i0, i1))
        self.circuits = []
        self.lines = []
        self.notes = []
        self.problems = []
        self.riser_devices = {}  # run_idx -> elem_id

    def run(self, ckt_key, p0, p1, dia_in, role):
        """Append a straight conduit run and return its run index."""
        self.runs.append((
            ckt_key,
            tuple(float(v) for v in p0),
            tuple(float(v) for v in p1),
            float(dia_in),
            role,
        ))
        return len(self.runs) - 1

    def joint(self, kind, ckt_key, at, role, pieces):
        """Append a 2-run conduit elbow joint."""
        self.joints.append((
            kind,
            ckt_key,
            tuple(float(v) for v in at),
            role,
            (int(pieces[0]), int(pieces[1])),
        ))


def _dist(p0, p1):
    return G._dist(p0, p1)


def _xy_close(a0, p0, a1, p1, tol=1.0):
    return abs(a0 - a1) < tol and abs(p0 - p1) < tol


def _pick_header_base(a_lo, a_hi, device_as, circuit_counts):
    """Choose a base `a` coordinate so staggered circuit headers and lanes clear device risers."""
    lo_bound = float(a_lo) + 4.0
    hi_bound = max(lo_bound, float(a_hi) - 12.0)
    span_0 = max(0, circuit_counts[0] - 1) * _LANE_STEP if circuit_counts else 0.0
    mid = 0.5 * (float(a_lo) + float(a_hi)) - _HEADER_STEP

    candidates = [mid]
    step = 2.0
    k = 1
    while mid - k * step >= float(a_lo) - 24.0 or mid + k * step <= float(a_hi) + 24.0:
        if mid - k * step >= lo_bound - 12.0:
            candidates.append(mid - k * step)
        if mid + k * step <= hi_bound + 12.0:
            candidates.append(mid + k * step)
        k += 1

    def lane_points(base):
        pts = [base - j * _LANE_STEP for j in range(max(1, circuit_counts[0]))]
        cur = base
        for idx in range(1, len(circuit_counts)):
            prev_n = circuit_counts[idx - 1]
            extra = max(0, prev_n - 1) * _LANE_STEP if idx > 1 else 0.0
            cur = cur + max(_HEADER_STEP, extra + 2.5)
            for j in range(max(1, circuit_counts[idx])):
                pts.append(cur + j * _LANE_STEP)
        return pts

    best_base = mid
    best_score = None
    for base in candidates:
        lanes = lane_points(base)
        min_gap = min([abs(la - da) for la in lanes for da in device_as] or [999.0])
        in_room = 0 if (base - span_0 >= float(a_lo) + 1.0 and lanes[-1] <= float(a_hi) - 1.0) else 1
        clear_ok = 0 if min_gap >= 3.0 else 1
        score = (clear_ok, in_room, -min_gap, abs(base - mid))
        if best_score is None or score < best_score:
            best_score = score
            best_base = base
    return best_base


def _assign_circuit_headers(a_base, circuits):
    """Assign staggered header positions per circuit, guaranteeing >= 4.0\" header stagger."""
    headers = []
    cur = a_base
    for idx, ckt in enumerate(circuits):
        if idx > 0:
            prev_n = len(circuits[idx - 1]["devices"])
            prev_right_span = max(0, prev_n - 1) * _LANE_STEP if idx > 1 else 0.0
            cur = cur + max(_HEADER_STEP, prev_right_span + 2.5)
        headers.append(cur)
    return headers


def _assign_lanes(ckt_idx, a_hdr, devs, z_ckt):
    """Assign non-overlapping `a` sub-lanes for each device in a circuit."""
    n = len(devs)
    if n == 1:
        return [a_hdr]
    if ckt_idx == 0:
        return [a_hdr - (n - 1 - k) * _LANE_STEP for k in range(n)]
    return [a_hdr + k * _LANE_STEP for k in range(n)]


def _clear_p_bus(a_d, p_d, a_lane_min, a_lane_max, p_exit, risers_at_z, used_p_buses, z_ckt, pl):
    """Choose a `p` coordinate for the `a`-run that avoids other risers and parallel `a`-runs."""
    a_lo_span = min(a_d, a_lane_min)
    a_hi_span = max(a_d, a_lane_max)
    sign_to_exit = 1.0 if p_exit > p_d else -1.0

    def is_clear(p_cand):
        for ra, rp, rz in risers_at_z:
            if abs(rz - z_ckt) < 0.9 and abs(rp - p_cand) < 1.25:
                if a_lo_span - 1.25 <= ra <= a_hi_span + 1.25 and not _xy_close(ra, rp, a_d, p_d, 0.1):
                    return False
        for ua0, ua1, up, uz in used_p_buses:
            if abs(uz - z_ckt) < 0.9 and abs(up - p_cand) < 1.25:
                if not (a_hi_span + 1.25 < ua0 or ua1 + 1.25 < a_lo_span):
                    return False
        # Also ensure the p-jog from p_d to p_cand at a_d does not cross any riser or used a-run
        if abs(p_cand - p_d) >= 0.05:
            p_lo, p_hi = min(p_d, p_cand), max(p_d, p_cand)
            for ra, rp, rz in risers_at_z:
                if abs(rz - z_ckt) < 0.9 and abs(ra - a_d) < 1.25 and p_lo - 1.25 <= rp <= p_hi + 1.25:
                    if not _xy_close(ra, rp, a_d, p_d, 0.1):
                        return False
            for ua0, ua1, up, uz in used_p_buses:
                if abs(uz - z_ckt) < 0.9 and ua0 - 1.25 <= a_d <= ua1 + 1.25 and p_lo - 1.25 <= up <= p_hi + 1.25:
                    return False
        return True

    if is_clear(p_d):
        return p_d

    offsets = []
    for mult in range(1, 12):
        d = _JOG_STEP_IN * mult
        offsets.append(p_d + sign_to_exit * d)
        offsets.append(p_d - sign_to_exit * d)
    for cand in offsets:
        if abs(cand - p_exit) < 3.0:
            continue
        if is_clear(cand):
            return cand

    pl.notes.append(
        u"Conduit branch at a={0:.1f}\" could not find an offset p-lane; keeping p={1:.1f}\"."
        .format(a_d, p_d)
    )
    return p_d


def _runs_conflict(runs_a, runs_b):
    """Return True if any run in runs_a comes within required conduit clearance of any run in runs_b."""
    for _ck1, a, b, d1, _r1 in runs_a:
        for _ck2, c, d, d2, _r2 in runs_b:
            req = (d1 + d2) / 2.0 + MB.GAP_IN
            if G.segment_distance(a, b, c, d) < req - 1e-6:
                return True
    return False


def _route_circuit(pl, ckt_idx, ckt, a_hdr, z_ckt, ceiling_h, p_exit, all_risers, used_p_buses):
    """Build runs and elbow joints for one circuit at elevation z_ckt; return created run slice."""
    ckt_key = ckt["key"]
    dia = ckt["conduit_in"]
    devs = ckt["devices"]
    lanes_pool = _assign_lanes(ckt_idx, a_hdr, devs, z_ckt)
    center_lane = 0.5 * (lanes_pool[0] + lanes_pool[-1])

    # Partition devices by side of the header block; closest-to-header devices claim p_d first,
    # then each side is ordered by p_bus distance to p_exit so p-stubs never cross a-runs.
    left_devs = sorted([d for d in devs if d["pt"][0] < center_lane], key=lambda d: abs(d["pt"][0] - center_lane))
    right_devs = sorted([d for d in devs if d["pt"][0] >= center_lane], key=lambda d: abs(d["pt"][0] - center_lane))

    left_lanes = lanes_pool[:len(left_devs)]
    right_lanes = lanes_pool[len(left_devs):]

    def resolve_side(side_devs, side_lanes):
        if not side_devs:
            return []
        lane_lo, lane_hi = min(side_lanes), max(side_lanes)
        with_p = []
        for d in side_devs:
            a_d, p_d, _z_d = d["pt"]
            if abs(a_d - lane_lo) >= 0.05 or len(side_lanes) > 1:
                p_bus = _clear_p_bus(a_d, p_d, lane_lo, lane_hi, p_exit, all_risers, used_p_buses, z_ckt, pl)
            else:
                p_bus = p_d
            used_p_buses.append((min(a_d, lane_lo), max(a_d, lane_hi), p_bus, z_ckt))
            with_p.append((d, p_bus))
        with_p.sort(key=lambda item: (-abs(p_exit - item[1]), abs(item[0]["pt"][0] - center_lane)))
        return with_p

    left_resolved = resolve_side(left_devs, left_lanes)
    right_resolved = resolve_side(right_devs, right_lanes)
    ordered = (
        [(d, p_bus, a_lane) for (d, p_bus), a_lane in zip(left_resolved, reversed(left_lanes))]
        + [(d, p_bus, a_lane) for (d, p_bus), a_lane in zip(right_resolved, right_lanes)]
    )

    start_run_idx = len(pl.runs)
    for dev, p_bus, a_lane in ordered:
        a_d, p_d, z_d = dev["pt"]
        is_ceiling = (dev["kind"] in _CEILING_KINDS) or (z_d >= float(ceiling_h) - 1e-3)
        z_start = float(ceiling_h) + 2.0 if is_ceiling else z_d
        if z_ckt - z_start < _MIN_SEG_IN:
            pl.problems.append(
                u"{0} ({1}): device top {2:.1f}\" is too close to conduit height {3:.1f}\"."
                .format(ckt_key, dev["key"], z_start, z_ckt)
            )
            continue

        # Ensure horizontal branch length is never an invalid micro-segment
        if abs(a_lane - a_d) < 0.25:
            a_lane = a_d

        p0_r = (a_d, p_d, z_start)
        p1_r = (a_d, p_d, z_ckt)
        i_riser = pl.run(ckt_key, p0_r, p1_r, dia, "elec_riser")
        if dev.get("elem_id") is not None:
            pl.riser_devices[i_riser] = dev["elem_id"]

        prev_idx = i_riser
        cur_p = p_d

        if abs(a_lane - a_d) >= 0.05:
            if abs(p_bus - p_d) >= 0.05:
                p_jog_end = (a_d, p_bus, z_ckt)
                i_jog = pl.run(ckt_key, p1_r, p_jog_end, dia, "elec_branch")
                pl.joint("elbow", ckt_key, p1_r, "elec_branch", (prev_idx, i_jog))
                prev_idx = i_jog
                cur_p = p_bus

            p_a_start = (a_d, cur_p, z_ckt)
            p_a_end = (a_lane, cur_p, z_ckt)
            i_horiz = pl.run(ckt_key, p_a_start, p_a_end, dia, "elec_branch")
            pl.joint("elbow", ckt_key, p_a_start, "elec_branch", (prev_idx, i_horiz))
            prev_idx = i_horiz

        if abs(p_exit - cur_p) >= _MIN_SEG_IN:
            p_home_start = (a_lane, cur_p, z_ckt)
            p_home_end = (a_lane, p_exit, z_ckt)
            i_home = pl.run(ckt_key, p_home_start, p_home_end, dia, "elec_homerun")
            pl.joint("elbow", ckt_key, p_home_start, "elec_homerun", (prev_idx, i_home))

    return pl.runs[start_run_idx:]


def plan_conduit(devices, ceiling_h, p_main, a_lo, a_hi, d_room, main_z_offset=0.0, exit_side="front"):
    """Plan 3D EMT conduit risers, horizontal branches, and home-run stubs for grouped circuits."""
    pl = ConduitPlan()
    grouped = group_circuits(devices)
    pl.circuits = grouped["circuits"]
    pl.notes.extend(grouped["low_voltage_notes"])

    if not pl.circuits:
        return pl

    band = MB.plan_bands(ceiling_h)["conduit"]
    z_conduit = band["center"] + float(main_z_offset)
    p_exit = (float(d_room) + 12.0) if exit_side == "front" else (float(p_main) - 12.0)

    device_as = [d["pt"][0] for c in pl.circuits for d in c["devices"]]
    counts = [len(c["devices"]) for c in pl.circuits]
    a_base = _pick_header_base(a_lo, a_hi, device_as, counts)
    headers = _assign_circuit_headers(a_base, pl.circuits)

    # First try placing every circuit at z_conduit; if a cross-circuit crossing occurs,
    # separate that circuit cleanly inside BAND_CONDUIT (+/-1.05").
    z_offsets = (0.0, 1.05, -1.05)
    used_p_buses = []
    placed_runs = []

    all_risers = []
    for c in pl.circuits:
        for d in c["devices"]:
            all_risers.append((d["pt"][0], d["pt"][1], z_conduit))

    for ckt_idx, ckt in enumerate(pl.circuits):
        a_hdr = headers[ckt_idx]
        committed = False
        for dz in z_offsets:
            z_try = z_conduit + dz
            trial_pl = ConduitPlan()
            trial_buses = list(used_p_buses)
            risers_try = [(ra, rp, z_try) for ra, rp, _rz in all_risers]
            _route_circuit(trial_pl, ckt_idx, ckt, a_hdr, z_try, ceiling_h, p_exit, risers_try, trial_buses)
            if trial_pl.problems:
                if dz == z_offsets[-1]:
                    pl.problems.extend(trial_pl.problems)
                continue
            if not _runs_conflict(trial_pl.runs, placed_runs):
                offset = len(pl.runs)
                pl.runs.extend(trial_pl.runs)
                for kind, ck, at, role, (i0, i1) in trial_pl.joints:
                    pl.joints.append((kind, ck, at, role, (i0 + offset, i1 + offset)))
                for r_idx, eid in trial_pl.riser_devices.items():
                    pl.riser_devices[r_idx + offset] = eid
                pl.notes.extend(trial_pl.notes)
                placed_runs.extend(trial_pl.runs)
                used_p_buses = trial_buses
                committed = True
                break
        if not committed:
            # Emit nominal route so clearance_errors() reports the exact spatial clash
            offset = len(pl.runs)
            _route_circuit(pl, ckt_idx, ckt, a_hdr, z_conduit, ceiling_h, p_exit, all_risers, used_p_buses)
            placed_runs = list(pl.runs)

        dev_names = u", ".join(d["key"] for d in ckt["devices"])
        pl.lines.append(
            u'{0}: {1:g}" EMT ({2:.0f} VA / {3:.0f}A @ {4:.0f}V) header a={5:.1f}" -> p={6:.1f}" [{7}]'
            .format(ckt["label"], ckt["conduit_in"], ckt["va"], ckt["rating_a"],
                    ckt["voltage"], a_hdr, p_exit, dev_names)
        )

    return pl


def total_length_ft(pl, ckt_key=None):
    """Total planned conduit length (feet), optionally filtered to one circuit key."""
    total_in = 0.0
    for ck, p0, p1, _dia, _role in pl.runs:
        if ckt_key is None or ck == ckt_key:
            total_in += _dist(p0, p1)
    return total_in / 12.0


def clearance_errors(pl):
    """Verify non-joined conduit runs maintain >= (d1 + d2)/2 + MB.GAP_IN center-to-center spacing."""
    joined = set()
    errors = []
    for kind, ckt_key, at, _role, pieces in pl.joints:
        if kind != "elbow" or len(pieces) != 2 or any(
                not isinstance(i, int) or i < 0 or i >= len(pl.runs) or pl.runs[i][0] != ckt_key or
                min(_dist(at, p) for p in pl.runs[i][1:3]) > 0.05 for i in pieces):
            errors.append(u"{0} {1}: fitting does not join its planned conduit ends.".format(ckt_key, kind))
            continue
        joined.add((min(pieces[0], pieces[1]), max(pieces[0], pieces[1])))

    for i, (ckt_a, p0, p1, d1, _r1) in enumerate(pl.runs):
        if _dist(p0, p1) < 0.24:
            errors.append(u"{0} run {1}: conduit segment is too short for Revit.".format(ckt_a, i + 1))
        for j in range(i + 1, len(pl.runs)):
            ckt_b, q0, q1, d2, _r2 = pl.runs[j]
            if (i, j) in joined:
                if G._collinear_overlap((p0, p1), (q0, q1)) > 1e-6:
                    errors.append(
                        u"{0} run {1} overlaps joined {2} run {3}."
                        .format(ckt_a, i + 1, ckt_b, j + 1)
                    )
                continue
            required = (d1 + d2) / 2.0 + MB.GAP_IN
            distance = G.segment_distance(p0, p1, q0, q1)
            if distance < required - 1e-6:
                errors.append(
                    u'{0} run {1} and {2} run {3}: {4:.3f}" centre spacing; {5:.3f}" required.'
                    .format(ckt_a, i + 1, ckt_b, j + 1, distance, required)
                )
    return errors
