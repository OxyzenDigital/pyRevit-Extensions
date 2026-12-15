# -*- coding: utf-8 -*-
"""Pure-Python 3D double-45-degree pipe routing and obstacle-avoidance solver.

Computes clash-free 3D pipe routes around cylindrical/capsule pipe obstacles
and axis-aligned box obstacles within optional spatial bounds, respecting
fitting takeoff lengths, minimum segment lengths, insulation, and DWV gravity
slope constraints.

Pure Python only — zero Autodesk.Revit imports; compatible with both
IronPython 2.7 (pyRevit runtime) and CPython 3.
"""

import math

from odishared.mepbudget import _dist, _dot, _sub, _unit, segment_closest

_EPS = 1e-6
_SQRT2 = math.sqrt(2.0)


class Zone(object):
    """Axis-aligned 3D bounding box in local (a, p, z) coordinates (inches)."""

    def __init__(self, a_min=None, a_max=None, p_min=None, p_max=None,
                 z_min=None, z_max=None):
        """Initialize zone bounds; None leaves a side unbounded."""
        self.a_min = float(a_min) if a_min is not None else None
        self.a_max = float(a_max) if a_max is not None else None
        self.p_min = float(p_min) if p_min is not None else None
        self.p_max = float(p_max) if p_max is not None else None
        self.z_min = float(z_min) if z_min is not None else None
        self.z_max = float(z_max) if z_max is not None else None

    def contains_point(self, pt, pad=0.0):
        """Return True if 3D point pt lies inside the zone with margin pad."""
        p = float(pad)
        bounds = (
            (float(pt[0]), self.a_min, self.a_max),
            (float(pt[1]), self.p_min, self.p_max),
            (float(pt[2]), self.z_min, self.z_max),
        )
        for val, lo, hi in bounds:
            if lo is not None and val < lo + p - _EPS:
                return False
            if hi is not None and val > hi - p + _EPS:
                return False
        return True

    def contains_polyline(self, pts, pad=0.0):
        """Return True if all waypoints and segments stay within the zone."""
        if not pts:
            return False
        # Zone is a convex AABB; checking all vertices guarantees all segments
        # stay inside the padded bounds.
        for pt in pts:
            if not self.contains_point(pt, pad=pad):
                return False
        return True


def below_slab_zone(a_min=None, a_max=None, p_min=None, p_max=None,
                    cover_in=6.0, max_depth_in=60.0):
    """Return a Zone bounding below-slab DWV piping between cover_in and max_depth_in."""
    return Zone(
        a_min,
        a_max,
        p_min,
        p_max,
        z_min=-abs(max_depth_in),
        z_max=-abs(cover_in),
    )


def plenum_zone(ceiling_h, band_lo_off=0.0, band_hi_off=36.0,
                a_min=None, a_max=None, p_min=None, p_max=None):
    """Return a Zone bounding ceiling-plenum routing above ceiling_h."""
    return Zone(
        a_min,
        a_max,
        p_min,
        p_max,
        z_min=ceiling_h + band_lo_off,
        z_max=ceiling_h + band_hi_off,
    )


class Obstacle(object):
    """Capsule obstacle around a 3D line segment in inches."""

    def __init__(self, p0, p1, radius, kind="pipe", elem_id=None):
        """Initialize capsule obstacle from endpoints (in), radius (in), kind."""
        self.p0 = (float(p0[0]), float(p0[1]), float(p0[2]))
        self.p1 = (float(p1[0]), float(p1[1]), float(p1[2]))
        self.radius = float(radius)
        self.kind = kind
        self.elem_id = elem_id


class BoxObstacle(object):
    """Axis-aligned 3D bounding-box obstacle from lo to hi in inches."""

    def __init__(self, lo, hi, kind="obstacle", elem_id=None):
        """Initialize 3D AABB obstacle normalized so lo <= hi per axis."""
        self.lo = (
            min(float(lo[0]), float(hi[0])),
            min(float(lo[1]), float(hi[1])),
            min(float(lo[2]), float(hi[2])),
        )
        self.hi = (
            max(float(lo[0]), float(hi[0])),
            max(float(lo[1]), float(hi[1])),
            max(float(lo[2]), float(hi[2])),
        )
        self.kind = kind
        self.elem_id = elem_id


class RouteResult(object):
    """Structured result returned by route_segment."""

    def __init__(self, points, dodged=False, clear=True, clash_pt=None,
                 axis=None, offset_in=0.0, slope_ok=True, notes=None):
        self.points = list(points)
        self.dodged = bool(dodged)
        self.clear = bool(clear)
        self.clash_pt = clash_pt
        self.axis = axis
        self.offset_in = float(offset_in)
        self.slope_ok = bool(slope_ok)
        self.notes = list(notes) if notes is not None else []


def fitting_takeoff_45(dia_in, service="water"):
    """Return 45-degree elbow center-to-socket takeoff allowance (inches)."""
    d = float(dia_in)
    if (service or "water").lower() == "dwv":
        return 0.75 * d + 0.6
    return 0.65 * d + 0.35


def fitting_hub_pad(dia_in, service="water"):
    """Return radial hub outer-diameter allowance beyond pipe OD (inches)."""
    d = float(dia_in)
    if (service or "water").lower() == "dwv":
        return 0.25 * d + 0.25
    return 0.15 * d + 0.15


def min_segment_45(dia_in, service="water"):
    """Return minimum center-to-center segment length for 45-deg elbows (in)."""
    d = float(dia_in)
    return 2.0 * fitting_takeoff_45(d, service) + max(1.0, 0.5 * d)


def _segment_box_distance(p0, p1, box):
    """Return (distance_in, hit_pt) from segment (p0, p1) to BoxObstacle."""
    lo = box.lo
    hi = box.hi
    d = _sub(p1, p0)

    # 1. Exact slab-clipping intersection check
    t_min = 0.0
    t_max = 1.0
    intersects = True
    for k in (0, 1, 2):
        if abs(d[k]) < 1e-12:
            if p0[k] < lo[k] - 1e-12 or p0[k] > hi[k] + 1e-12:
                intersects = False
                break
        else:
            inv_d = 1.0 / d[k]
            t1 = (lo[k] - p0[k]) * inv_d
            t2 = (hi[k] - p0[k]) * inv_d
            if t1 > t2:
                t1, t2 = t2, t1
            if t1 > t_min:
                t_min = t1
            if t2 < t_max:
                t_max = t2
            if t_min > t_max + 1e-12:
                intersects = False
                break

    if intersects:
        t_hit = 0.5 * (max(0.0, t_min) + min(1.0, t_max))
        hit_pt = (
            p0[0] + t_hit * d[0],
            p0[1] + t_hit * d[1],
            p0[2] + t_hit * d[2],
        )
        return 0.0, hit_pt

    # 2. Piecewise-quadratic analytical minimum distance on [0, 1]
    crit = [0.0, 1.0]
    for k in (0, 1, 2):
        if abs(d[k]) > 1e-12:
            for bound in (lo[k], hi[k]):
                t_c = (bound - p0[k]) / d[k]
                if 0.0 < t_c < 1.0:
                    crit.append(t_c)
    crit.sort()

    dedup = [crit[0]]
    for t_c in crit[1:]:
        if t_c - dedup[-1] > 1e-9:
            dedup.append(t_c)

    def _pt_at(t):
        return (p0[0] + t * d[0], p0[1] + t * d[1], p0[2] + t * d[2])

    def _dist2_box(pt):
        s2 = 0.0
        for idx in (0, 1, 2):
            if pt[idx] < lo[idx]:
                diff = lo[idx] - pt[idx]
                s2 += diff * diff
            elif pt[idx] > hi[idx]:
                diff = pt[idx] - hi[idx]
                s2 += diff * diff
        return s2

    candidates = list(dedup)
    for i in range(len(dedup) - 1):
        ta, tb = dedup[i], dedup[i + 1]
        p_mid = _pt_at(0.5 * (ta + tb))
        num = 0.0
        den = 0.0
        for k in (0, 1, 2):
            if p_mid[k] < lo[k]:
                b_val = lo[k]
            elif p_mid[k] > hi[k]:
                b_val = hi[k]
            else:
                continue
            num += d[k] * (p0[k] - b_val)
            den += d[k] * d[k]
        if den > 1e-18:
            t_star = max(ta, min(tb, -num / den))
            candidates.append(t_star)

    best_d2 = None
    best_pt = p0
    for t_val in candidates:
        pt = _pt_at(t_val)
        d2 = _dist2_box(pt)
        if best_d2 is None or d2 < best_d2:
            best_d2 = d2
            best_pt = pt

    return math.sqrt(best_d2 if best_d2 is not None else 0.0), best_pt


def _obstacle_radius(obs):
    """Return radial thickness of an obstacle (0.0 for BoxObstacle)."""
    if isinstance(obs, BoxObstacle) or not hasattr(obs, "radius"):
        return 0.0
    return float(obs.radius)


def _obstacle_clearance(p0, p1, obs):
    """Return (distance_in, hit_pt) between segment (p0, p1) and obs."""
    if isinstance(obs, BoxObstacle) or (
        hasattr(obs, "lo") and hasattr(obs, "hi")
    ):
        return _segment_box_distance(p0, p1, obs)
    dist, pt_seg, _pt_obs = segment_closest(p0, p1, obs.p0, obs.p1)
    return dist, pt_seg


def _cross(a, b):
    """Return 3D cross product a x b."""
    return (
        a[1] * b[2] - a[2] * b[1],
        a[2] * b[0] - a[0] * b[2],
        a[0] * b[1] - a[1] * b[0],
    )


def _axis_label(v):
    """Return human-readable axis label for a unit dodge direction vector."""
    if abs(v[2]) >= 0.9:
        return "+z" if v[2] > 0.0 else "-z"
    if abs(v[0]) >= 0.9:
        return "+a" if v[0] > 0.0 else "-a"
    if abs(v[1]) >= 0.9:
        return "+p" if v[1] > 0.0 else "-p"
    return "+perp" if (v[0] + v[1]) >= 0.0 else "-perp"


def _box_corners(box):
    """Return all 8 corner points of a BoxObstacle."""
    lo, hi = box.lo, box.hi
    return (
        (lo[0], lo[1], lo[2]),
        (lo[0], lo[1], hi[2]),
        (lo[0], hi[1], lo[2]),
        (lo[0], hi[1], hi[2]),
        (hi[0], lo[1], lo[2]),
        (hi[0], lo[1], hi[2]),
        (hi[0], hi[1], lo[2]),
        (hi[0], hi[1], hi[2]),
    )


def _obstacle_span_along(p0, u_run, obs, s_hit, req_radius):
    """Return (s_lo, s_hi) run-axis footprint of obs including clearance."""
    pad = req_radius + _obstacle_radius(obs)
    if isinstance(obs, BoxObstacle) or (
        hasattr(obs, "lo") and hasattr(obs, "hi")
    ):
        proj = [_dot(_sub(c, p0), u_run) for c in _box_corners(obs)]
        return min(proj) - req_radius, max(proj) + req_radius
    return s_hit - pad, s_hit + pad


def _needed_delta_along(p0, p1, obs, v_dodge, req_radius, min_delta):
    """Estimate minimum lateral offset delta along v_dodge to clear obs."""
    if isinstance(obs, BoxObstacle) or (
        hasattr(obs, "lo") and hasattr(obs, "hi")
    ):
        proj_v = [_dot(_sub(c, p0), v_dodge) for c in _box_corners(obs)]
        need = max(proj_v) + req_radius
        return max(min_delta, need)

    _dist, pt_seg, pt_obs = segment_closest(p0, p1, obs.p0, obs.p1)
    signed_v = _dot(_sub(pt_obs, pt_seg), v_dodge)
    need = req_radius + float(obs.radius) + signed_v
    return max(min_delta, need)


def _dodge_directions(u_run, d_vec, service_norm):
    """Return ordered list of unit orthogonal dodge vectors."""
    l_xy = math.sqrt(d_vec[0] * d_vec[0] + d_vec[1] * d_vec[1])
    if service_norm == "dwv":
        if l_xy <= 1e-6:
            return []
        u_xy = (d_vec[0] / l_xy, d_vec[1] / l_xy, 0.0)
        perp = (-u_xy[1], u_xy[0], 0.0)
        return [perp, (-perp[0], -perp[1], 0.0)]

    dirs = []
    # Vertical (+Z / -Z) first for mostly horizontal water runs
    if abs(u_run[2]) < 0.7071:
        if abs(u_run[2]) < 1e-6:
            v_up = (0.0, 0.0, 1.0)
        else:
            v_up = _unit(_sub((0.0, 0.0, 1.0),
                              tuple(x * u_run[2] for x in u_run)))
        if _dot(v_up, v_up) > 0.5:
            dirs.append(v_up)
            dirs.append((-v_up[0], -v_up[1], -v_up[2]))

    if l_xy > 1e-6:
        u_xy = (d_vec[0] / l_xy, d_vec[1] / l_xy, 0.0)
        perp = (-u_xy[1], u_xy[0], 0.0)
        dirs.append(perp)
        dirs.append((-perp[0], -perp[1], 0.0))
        if abs(u_run[2]) >= 0.7071:
            ortho2 = _unit(_cross(u_run, perp))
            if _dot(ortho2, ortho2) > 0.5:
                dirs.append(ortho2)
                dirs.append((-ortho2[0], -ortho2[1], -ortho2[2]))
    else:
        dirs.extend([
            (1.0, 0.0, 0.0),
            (-1.0, 0.0, 0.0),
            (0.0, 1.0, 0.0),
            (0.0, -1.0, 0.0),
        ])
    return dirs


def _build_dodge_points(p0, p1, u_run, v_dodge, s1, s2, s3, s4, delta,
                        service_norm, slope_ipf):
    """Construct the 6-point double-45 polyline and check DWV slope."""
    if service_norm != "dwv":
        b1 = tuple(p0[k] + s1 * u_run[k] for k in (0, 1, 2))
        b2 = tuple(p0[k] + s2 * u_run[k] + delta * v_dodge[k]
                   for k in (0, 1, 2))
        b3 = tuple(p0[k] + s3 * u_run[k] + delta * v_dodge[k]
                   for k in (0, 1, 2))
        b4 = tuple(p0[k] + s4 * u_run[k] for k in (0, 1, 2))
        return [p0, b1, b2, b3, b4, p1], True

    # DWV: compute XY waypoints along u_xy and v_dodge (z=0), then assign
    # Z monotonically from cumulative horizontal distance.
    xy_pts = [
        (p0[0], p0[1]),
        (p0[0] + s1 * u_run[0], p0[1] + s1 * u_run[1]),
        (p0[0] + s2 * u_run[0] + delta * v_dodge[0],
         p0[1] + s2 * u_run[1] + delta * v_dodge[1]),
        (p0[0] + s3 * u_run[0] + delta * v_dodge[0],
         p0[1] + s3 * u_run[1] + delta * v_dodge[1]),
        (p0[0] + s4 * u_run[0], p0[1] + s4 * u_run[1]),
        (p1[0], p1[1]),
    ]
    cum_h = [0.0]
    for i in range(5):
        dx = xy_pts[i + 1][0] - xy_pts[i][0]
        dy = xy_pts[i + 1][1] - xy_pts[i][1]
        cum_h.append(cum_h[-1] + math.sqrt(dx * dx + dy * dy))

    pts = []
    if slope_ipf > 0.0:
        rate = slope_ipf / 12.0
        for i in range(6):
            pts.append((xy_pts[i][0], xy_pts[i][1], p0[2] - rate * cum_h[i]))
        for i in range(5):
            if pts[i + 1][2] >= pts[i][2] - 1e-9:
                return pts, False
    else:
        total_h = cum_h[-1] if cum_h[-1] > 1e-9 else 1.0
        dz = p1[2] - p0[2]
        for i in range(6):
            pts.append((
                xy_pts[i][0],
                xy_pts[i][1],
                p0[2] + dz * (cum_h[i] / total_h),
            ))
        for i in range(5):
            if pts[i + 1][2] > pts[i][2] + 1e-9:
                return pts, False
    return pts, True


def _validate_polyline(pts, obstacles, zone, zone_pad, req_radius, min_leg):
    """Return True if polyline clears min_leg, zone, and all obstacles."""
    for i in range(len(pts) - 1):
        if _dist(pts[i], pts[i + 1]) < min_leg - _EPS:
            return False

    if zone is not None and not zone.contains_polyline(pts, pad=zone_pad):
        return False

    for i in range(len(pts) - 1):
        a, b = pts[i], pts[i + 1]
        for obs in obstacles:
            dist, _pt = _obstacle_clearance(a, b, obs)
            if dist < req_radius + _obstacle_radius(obs) - _EPS:
                return False
    return True


def _compute_window(obs_lo, obs_hi, delta, l_run, min_leg):
    """Return (s1, s2, s3, s4) along run or None if delta cannot fit."""
    min_s2 = min_leg + delta
    max_s3 = l_run - min_leg - delta
    if max_s3 - min_s2 < min_leg - _EPS:
        return None

    s2 = obs_lo
    s3 = obs_hi
    if s3 - s2 < min_leg:
        mid = 0.5 * (s2 + s3)
        s2 = mid - 0.5 * min_leg
        s3 = mid + 0.5 * min_leg

    if s2 < min_s2:
        shift = min_s2 - s2
        s2 += shift
        s3 += shift
    if s3 > max_s3:
        shift = s3 - max_s3
        s2 = max(min_s2, s2 - shift)
        s3 = max_s3

    if s3 - s2 < min_leg - _EPS:
        if s2 > min_s2:
            s2 = max(min_s2, s3 - min_leg)
        if s3 - s2 < min_leg - _EPS:
            s3 = min(max_s3, s2 + min_leg)

    if s3 - s2 < min_leg - _EPS:
        return None

    s1 = s2 - delta
    s4 = s3 + delta
    if s1 < min_leg - _EPS or (l_run - s4) < min_leg - _EPS:
        return None
    return s1, s2, s3, s4


def route_segment(p0, p1, dia_in, obstacles, zone=None, service="water",
                  slope_ipf=0.0, insul_in=0.0, extra_clear_in=0.25):
    """Route a straight or double-45-deg dodged pipe from p0 to p1 (inches).

    Returns a RouteResult with waypoints, dodge flag, clearance status,
    dodge axis/offset, DWV slope validation, and notes.
    """
    p0 = (float(p0[0]), float(p0[1]), float(p0[2]))
    p1 = (float(p1[0]), float(p1[1]), float(p1[2]))
    dia = float(dia_in)
    insul = float(insul_in)
    extra = float(extra_clear_in)
    slope = float(slope_ipf)
    svc = (service or "water").lower()
    obs_list = list(obstacles or ())

    req_radius = (dia / 2.0 + insul + fitting_hub_pad(dia, svc) + extra)
    zone_pad = dia / 2.0 + insul

    # Step 1: Straight projection against all obstacles
    d_vec = _sub(p1, p0)
    l_3d = _dist(p0, p1)
    l_xy = math.sqrt(d_vec[0] * d_vec[0] + d_vec[1] * d_vec[1])
    u_run = (_unit((d_vec[0], d_vec[1], 0.0)) if svc == "dwv"
             else _unit(d_vec))
    l_run = l_xy if svc == "dwv" else l_3d

    blocking = []
    for obs in obs_list:
        dist, hit_pt = _obstacle_clearance(p0, p1, obs)
        if dist < req_radius + _obstacle_radius(obs) - _EPS:
            s_hit = _dot(_sub(hit_pt, p0), u_run) if l_run > 1e-6 else 0.0
            s_hit = max(0.0, min(l_run, s_hit))
            blocking.append((s_hit, obs, dist, hit_pt))

    if not blocking:
        return RouteResult(
            points=[p0, p1],
            dodged=False,
            clear=True,
            clash_pt=None,
            axis=None,
            offset_in=0.0,
            slope_ok=True,
            notes=[],
        )

    blocking.sort(key=lambda item: item[0])
    first_s_hit, first_obs, _first_dist, first_hit_pt = blocking[0]

    # Step 2: Double-45-degree dodge attempt
    min_leg = min_segment_45(dia, svc)
    min_delta = min_leg / _SQRT2
    dirs = _dodge_directions(u_run, d_vec, svc)

    # Build candidate bypass windows along the run (first obstacle, and merged
    # span when multiple obstacles block the straight line).
    first_lo, first_hi = _obstacle_span_along(
        p0, u_run, first_obs, first_s_hit, req_radius
    )
    windows = [(first_lo, first_hi)]
    if len(blocking) > 1:
        all_lo = first_lo
        all_hi = first_hi
        for s_h, obs, _d, _hp in blocking[1:]:
            lo_i, hi_i = _obstacle_span_along(
                p0, u_run, obs, s_h, req_radius
            )
            if lo_i < all_lo:
                all_lo = lo_i
            if hi_i > all_hi:
                all_hi = hi_i
        if abs(all_lo - first_lo) > 1e-3 or abs(all_hi - first_hi) > 1e-3:
            windows.append((all_lo, all_hi))

    best_candidate = None
    best_length = None

    if l_run >= 3.0 * min_leg + 2.0 * min_delta - _EPS and dirs:
        for v_dodge in dirs:
            delta_base = _needed_delta_along(
                p0, p1, first_obs, v_dodge, req_radius, min_delta
            )
            for step in range(13):
                delta = delta_base + float(step)
                for win_lo, win_hi in windows:
                    win = _compute_window(win_lo, win_hi, delta, l_run,
                                          min_leg)
                    if win is None:
                        continue
                    s1, s2, s3, s4 = win
                    pts, slope_ok = _build_dodge_points(
                        p0, p1, u_run, v_dodge, s1, s2, s3, s4, delta,
                        svc, slope
                    )
                    if not slope_ok:
                        continue
                    if not _validate_polyline(
                        pts, obs_list, zone, zone_pad, req_radius, min_leg
                    ):
                        continue
                    total_len = sum(
                        _dist(pts[i], pts[i + 1]) for i in range(len(pts) - 1)
                    )
                    if best_length is None or total_len < best_length:
                        best_length = total_len
                        best_candidate = (pts, _axis_label(v_dodge), delta)

    if best_candidate is not None:
        best_pts, best_axis, best_delta = best_candidate
        return RouteResult(
            points=best_pts,
            dodged=True,
            clear=True,
            clash_pt=None,
            axis=best_axis,
            offset_in=best_delta,
            slope_ok=True,
            notes=[],
        )

    # Step 3: Fallback when no 45-degree dodge fits
    straight_slope_ok = not (
        svc == "dwv" and slope > 0.0 and p1[2] > p0[2] + _EPS
    )
    return RouteResult(
        points=[p0, p1],
        dodged=False,
        clear=False,
        clash_pt=first_hit_pt,
        axis=None,
        offset_in=0.0,
        slope_ok=straight_slope_ok,
        notes=[u"No 45-degree dodge fits within allowed zone."],
    )
