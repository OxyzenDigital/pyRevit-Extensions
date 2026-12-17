# -*- coding: utf-8 -*-
"""Pure-Python 3D spatial elevation budget and segment geometry helpers.

Provides the 6-band elevation and chase clearance budget above finished floor
(z = 0.0) and ceiling height (ceiling_h, inches), plus pure-Python 3D finite
segment geometry helpers shared across ODI piping and MEP tools.
"""

from __future__ import division

import math

GAP_IN = 0.25
WATER_INSULATION = 1.5
BELOW_SLAB_MAX_Z = 0.0
TOL = 0.02                 # feet: points closer than this are the same point (1/4")

# Elevation bands relative to ceiling_h (inches)
BAND_FIXTURE = (0.0, 6.0)
BAND_CONDUIT = (6.5, 9.5)
BAND_DUCT = (10.0, 17.5)
BAND_WATER_CW = (18.0, 22.0)
BAND_WATER_HW = (22.5, 26.5)
BAND_VENT = (27.75, 32.5)

CONDUIT_CENTER = 8.0
CONDUIT_OFFSETS = (0.0, 0.75, -0.75)

DUCT_CENTER = 13.5
DUCT_OFFSETS = (0.0, 1.0, -1.0)

CW_CENTER = 20.0
HW_CENTER = 24.5
WATER_OFFSETS = (0.0, -1.5, -2.5)
CW_OFFSETS = WATER_OFFSETS
HW_OFFSETS = WATER_OFFSETS

VENT_HEADER_ABOVE = 29.5
VENT_OFFSETS = (0.0, 2.0, 4.0)

CW_OUT = 6.0
HW_OUT = 10.0


def plan_bands(ceiling_h, plenum_h=36.0):
    """Return 3D elevation and chase bands (inches AFF) for each MEP discipline."""
    c = float(ceiling_h)
    top = c + float(plenum_h)
    return {
        "fixture": {
            "lo": c + BAND_FIXTURE[0],
            "hi": c + BAND_FIXTURE[1],
            "center": c + 3.0,
            "offsets": (0.0,),
        },
        "conduit": {
            "lo": c + BAND_CONDUIT[0],
            "hi": c + BAND_CONDUIT[1],
            "center": c + CONDUIT_CENTER,
            "offsets": CONDUIT_OFFSETS,
        },
        "duct": {
            "lo": c + BAND_DUCT[0],
            "hi": c + BAND_DUCT[1],
            "center": c + DUCT_CENTER,
            "offsets": DUCT_OFFSETS,
        },
        "cw": {
            "lo": c + BAND_WATER_CW[0],
            "hi": c + BAND_WATER_CW[1],
            "center": c + CW_CENTER,
            "offsets": CW_OFFSETS,
            "out": CW_OUT,
        },
        "hw": {
            "lo": c + BAND_WATER_HW[0],
            "hi": c + BAND_WATER_HW[1],
            "center": c + HW_CENTER,
            "offsets": HW_OFFSETS,
            "out": HW_OUT,
        },
        "vent": {
            "lo": c + BAND_VENT[0],
            "hi": c + BAND_VENT[1],
            "center": c + VENT_HEADER_ABOVE,
            "offsets": VENT_OFFSETS,
        },
        "plenum_top": {
            "lo": top,
            "hi": top,
            "center": top,
            "offsets": (0.0,),
        },
    }


def bands_overlap(z1_lo, z1_hi, z2_lo, z2_hi, gap=GAP_IN):
    """Return True if two vertical intervals [z1_lo, z1_hi] and [z2_lo, z2_hi] violate the required gap."""
    a_lo, a_hi = min(float(z1_lo), float(z1_hi)), max(float(z1_lo), float(z1_hi))
    b_lo, b_hi = min(float(z2_lo), float(z2_hi)), max(float(z2_lo), float(z2_hi))
    g = float(gap)
    return a_hi + g - 1e-6 > b_lo and b_hi + g - 1e-6 > a_lo


def chase_spacing_ok(center1_a, r1, center2_a, r2, insul1=0.0, insul2=0.0, gap=GAP_IN):
    """Return True when two parallel elements along the chase maintain at least gap inches between outer surfaces."""
    required = float(r1) + float(insul1) + float(r2) + float(insul2) + float(gap)
    return abs(float(center1_a) - float(center2_a)) >= required - 1e-6


# ---------------------------------------------------------------------------
# Pure-Python 3D segment geometry
# ---------------------------------------------------------------------------
def _dist(p, q):
    """Return Euclidean distance between two 3D points."""
    return math.sqrt(sum((x - y) ** 2 for x, y in zip(p, q)))


def _sub(p, q):
    """Return vector difference p - q."""
    return tuple(x - y for x, y in zip(p, q))


def _dot(p, q):
    """Return dot product of two 3D vectors."""
    return sum(x * y for x, y in zip(p, q))


def _unit(v):
    """Return unit vector along v, or zero tuple if near-zero length."""
    n = math.sqrt(_dot(v, v))
    return tuple(x / n for x in v) if n > 1e-12 else (0.0, 0.0, 0.0)


def _collinear_overlap(p, q, tol=TOL):
    """Length (feet) two straight segments overlap when they lie on one line; 0 otherwise."""
    a, b = p
    c, d = q
    u = _unit(_sub(b, a))
    v = _unit(_sub(d, c))
    if abs(abs(_dot(u, v)) - 1.0) > 1e-4:
        return 0.0
    w = _sub(c, a)
    off = _sub(w, tuple(x * _dot(w, u) for x in u))
    if math.sqrt(_dot(off, off)) > tol:
        return 0.0
    t0, t1 = 0.0, _dot(_sub(b, a), u)
    s0, s1 = sorted((_dot(_sub(c, a), u), _dot(_sub(d, a), u)))
    return max(0.0, min(t1, s1) - max(t0, s0))


def segment_closest(a, b, c, d):
    """Return shortest distance and closest points of two finite 3D segments."""
    u, v, w = _sub(b, a), _sub(d, c), _sub(a, c)
    aa, bb, cc = _dot(u, u), _dot(u, v), _dot(v, v)
    dd, ee = _dot(u, w), _dot(v, w)

    def point_segment(p, x, direction, length2):
        if length2 < 1e-20:
            return x
        t = max(0.0, min(1.0, _dot(_sub(p, x), direction) / length2))
        return tuple(xi + t * vi for xi, vi in zip(x, direction))

    candidates = [(a, point_segment(a, c, v, cc)), (b, point_segment(b, c, v, cc)),
                  (point_segment(c, a, u, aa), c), (point_segment(d, a, u, aa), d)]
    denom = aa * cc - bb * bb
    if denom > 1e-20 * max(1.0, aa * cc):
        t, s = (bb * ee - cc * dd) / denom, (aa * ee - bb * dd) / denom
        if 0.0 <= t <= 1.0 and 0.0 <= s <= 1.0:
            p = tuple(x + t * y for x, y in zip(a, u))
            q = tuple(x + s * y for x, y in zip(c, v))
            candidates.append((p, q))
    p, q = min(candidates, key=lambda pair: _dist(pair[0], pair[1]))
    return _dist(p, q), p, q


def segment_distance(a, b, c, d):
    """Return shortest 3D distance between finite segments ab and cd."""
    return segment_closest(a, b, c, d)[0]


def joint_clearance_ok(mine, other, mine_points, other_points, required):
    """Allow proximity at a connection, but check each pipe outside its joint zone."""
    _distance, p, q = segment_closest(mine[0], mine[1], other[0], other[1])
    margin = 2.0 * required
    if (_collinear_overlap(mine, other) > 1e-6 or
            not any(_dist(p, point) <= margin for point in mine_points) or
            not any(_dist(q, point) <= margin for point in other_points)):
        return False

    def trim(ends, points):
        a, b = ends
        length = _dist(a, b)
        trim_a = margin if any(_dist(a, pt) < 1e-4 for pt in points) else 0.0
        trim_b = margin if any(_dist(b, pt) < 1e-4 for pt in points) else 0.0
        if not (trim_a or trim_b):
            return ends
        if trim_a + trim_b >= length:
            return None
        u = tuple((y - x) / length for x, y in zip(a, b))
        return (tuple(x + trim_a * v for x, v in zip(a, u)),
                tuple(x - trim_b * v for x, v in zip(b, u)))

    m, o = trim(mine, mine_points), trim(other, other_points)
    return ((m is None or segment_distance(m[0], m[1], other[0], other[1]) >= required - 1e-6) and
            (o is None or segment_distance(mine[0], mine[1], o[0], o[1]) >= required - 1e-6))


def dedupe_issues(issues, tol_ft=0.25):
    """Group issue dicts with a valid 3D 'pt' within tol_ft and dedupe messages per group."""
    tol = float(tol_ft)
    groups = []
    for item in (issues or ()):
        if not isinstance(item, dict):
            continue
        pt = item.get("pt")
        if pt is None:
            continue
        try:
            if len(pt) != 3:
                continue
            p = (float(pt[0]), float(pt[1]), float(pt[2]))
        except (TypeError, ValueError):
            continue
        raw_msg = item.get("message")
        if not raw_msg:
            raw_msg = item.get("text")
        msg = u"{0}".format(raw_msg).strip() if raw_msg is not None else u""
        if not msg:
            continue
        matched = None
        for g in groups:
            if _dist(p, g["pt"]) <= tol:
                matched = g
                break
        if matched is not None:
            if msg not in matched["messages"]:
                matched["messages"].append(msg)
        else:
            groups.append({"pt": p, "messages": [msg]})
    return groups
