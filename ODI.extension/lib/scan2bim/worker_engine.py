# -*- coding: utf-8 -*-
"""
Scan-to-BIM Geometric Worker Engine.
Pure-Python stdlib 3D geometric processing pipeline:
- Stage A: Voxelization & 3x3 Jacobi PCA Normal Estimation
- Stage B: 1D Z-Histogram -> Levels, Floor Slabs, and Ceiling Slabs
- Stage C: 2D Projection, RANSAC Line Extraction, Paired-Face Wall Solver & Corner Snapping
- Stage D: AI Vision Advisor Integration Hook
Can be executed as a CLI subprocess (--input and --output) or invoked directly in-process.
"""

import math
import os
import sys
import json
import random
import argparse
import tempfile
import time
from collections import defaultdict

# Optional acceleration packages (fallback to pure Python stdlib when absent)
try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    HAS_NUMPY = False

try:
    import open3d as o3d
    HAS_OPEN3D = True
except ImportError:
    HAS_OPEN3D = False

# Cross-module Scan-to-BIM dependencies (IronPython 2.7 / CPython 3.x compatible)
try:
    from . import slicer_2d
except Exception:
    try:
        import slicer_2d
    except Exception:
        slicer_2d = None

try:
    from . import line_averager
except Exception:
    try:
        import line_averager
    except Exception:
        line_averager = None

try:
    from . import preview_bridge
except Exception:
    try:
        import preview_bridge
    except Exception:
        preview_bridge = None


# =============================================================================
# MATH & LINEAR ALGEBRA UTILITIES (Pure Python Stdlib)
# =============================================================================

def jacobi_eigensolver_3x3(A, max_rotations=12):
    """
    Computes eigenvalues and eigenvectors of a 3x3 real symmetric matrix A.
    Returns (sorted_eigenvalues, sorted_eigenvectors),
    where sorted_eigenvalues[0] is the smallest eigenvalue,
    and sorted_eigenvectors[0] is the corresponding unit eigenvector (surface normal).
    """
    V = [[1.0 if i == j else 0.0 for j in range(3)] for i in range(3)]
    M = [[float(A[i][j]) for j in range(3)] for i in range(3)]

    for _ in range(max_rotations):
        # Find maximum off-diagonal magnitude
        p, q = 0, 1
        mv = abs(M[0][1])
        if abs(M[0][2]) > mv:
            p, q, mv = 0, 2, abs(M[0][2])
        if abs(M[1][2]) > mv:
            p, q, mv = 1, 2, abs(M[1][2])

        if mv < 1e-6:
            break

        app = M[p][p]
        aqq = M[q][q]
        apq = M[p][q]
        phi = 0.5 * math.atan2(2.0 * apq, app - aqq)
        c = math.cos(phi)
        s = math.sin(phi)

        # Update off-diagonals for rows/cols other than p, q
        for k in range(3):
            if k != p and k != q:
                mkp = M[k][p]
                mkq = M[k][q]
                M[k][p] = c * mkp + s * mkq
                M[p][k] = M[k][p]
                M[k][q] = -s * mkp + c * mkq
                M[q][k] = M[k][q]

        M[p][p] = c * c * app + 2.0 * s * c * apq + s * s * aqq
        M[q][q] = s * s * app - 2.0 * s * c * apq + c * c * aqq
        M[p][q] = 0.0
        M[q][p] = 0.0

        for k in range(3):
            vkp = V[k][p]
            vkq = V[k][q]
            V[k][p] = c * vkp + s * vkq
            V[k][q] = -s * vkp + c * vkq

    vals = [M[i][i] for i in range(3)]
    order = sorted(range(3), key=lambda i: vals[i])
    sorted_vals = [vals[i] for i in order]
    # Each column order[c] is an eigenvector; return as list of 3 vectors
    sorted_vecs = [
        [V[0][order[c]], V[1][order[c]], V[2][order[c]]] for c in range(3)
    ]
    return sorted_vals, sorted_vecs


def _fast_pca_normal_3x3(m00, m11, m22, m01, m02, m12):
    """
    Fast scalar-only 3x3 symmetric Jacobi eigensolver returning the unit
    eigenvector corresponding to the smallest eigenvalue (nx, ny, nz).
    Avoids per-voxel list allocations.
    """
    v00, v01, v02 = 1.0, 0.0, 0.0
    v10, v11, v12 = 0.0, 1.0, 0.0
    v20, v21, v22 = 0.0, 0.0, 1.0
    atan2 = math.atan2
    cos = math.cos
    sin = math.sin

    for _ in range(12):
        a01 = abs(m01)
        a02 = abs(m02)
        a12 = abs(m12)

        if a01 >= a02 and a01 >= a12:
            if a01 < 1e-6:
                break
            phi = 0.5 * atan2(2.0 * m01, m00 - m11)
            c = cos(phi)
            s = sin(phi)
            m02_t, m12_t = m02, m12
            m02 = c * m02_t + s * m12_t
            m12 = -s * m02_t + c * m12_t
            cc = c * c
            ss = s * s
            sc2 = 2.0 * s * c * m01
            m00_t, m11_t = m00, m11
            m00 = cc * m00_t + sc2 + ss * m11_t
            m11 = ss * m00_t - sc2 + cc * m11_t
            m01 = 0.0
            t0, t1 = v00, v01; v00 = c * t0 + s * t1; v01 = -s * t0 + c * t1
            t0, t1 = v10, v11; v10 = c * t0 + s * t1; v11 = -s * t0 + c * t1
            t0, t1 = v20, v21; v20 = c * t0 + s * t1; v21 = -s * t0 + c * t1
        elif a02 >= a12:
            if a02 < 1e-6:
                break
            phi = 0.5 * atan2(2.0 * m02, m00 - m22)
            c = cos(phi)
            s = sin(phi)
            m01_t, m12_t = m01, m12
            m01 = c * m01_t + s * m12_t
            m12 = -s * m01_t + c * m12_t
            cc = c * c
            ss = s * s
            sc2 = 2.0 * s * c * m02
            m00_t, m22_t = m00, m22
            m00 = cc * m00_t + sc2 + ss * m22_t
            m22 = ss * m00_t - sc2 + cc * m22_t
            m02 = 0.0
            t0, t2 = v00, v02; v00 = c * t0 + s * t2; v02 = -s * t0 + c * t2
            t0, t2 = v10, v12; v10 = c * t0 + s * t2; v12 = -s * t0 + c * t2
            t0, t2 = v20, v22; v20 = c * t0 + s * t2; v22 = -s * t0 + c * t2
        else:
            if a12 < 1e-6:
                break
            phi = 0.5 * atan2(2.0 * m12, m11 - m22)
            c = cos(phi)
            s = sin(phi)
            m01_t, m02_t = m01, m02
            m01 = c * m01_t + s * m02_t
            m02 = -s * m01_t + c * m02_t
            cc = c * c
            ss = s * s
            sc2 = 2.0 * s * c * m12
            m11_t, m22_t = m11, m22
            m11 = cc * m11_t + sc2 + ss * m22_t
            m22 = ss * m11_t - sc2 + cc * m22_t
            m12 = 0.0
            t1, t2 = v01, v02; v01 = c * t1 + s * t2; v02 = -s * t1 + c * t2
            t1, t2 = v11, v12; v11 = c * t1 + s * t2; v12 = -s * t1 + c * t2
            t1, t2 = v21, v22; v21 = c * t1 + s * t2; v22 = -s * t1 + c * t2

    if m00 <= m11 and m00 <= m22:
        return v00, v10, v20
    elif m11 <= m22:
        return v01, v11, v21
    else:
        return v02, v12, v22


def pca_line_2d(pts):
    """
    Computes 2D mean, principal line direction (unit vector), and line normal.
    pts: list of (x, y) or [x, y, ...] tuples/lists.
    Returns ((mx, my), (dx, dy), (nx, ny)).
    """
    n = len(pts)
    if n == 0:
        return ((0.0, 0.0), (1.0, 0.0), (0.0, 1.0))
    mx = sum(p[0] for p in pts) / n
    my = sum(p[1] for p in pts) / n
    cxx = sum((p[0] - mx) ** 2 for p in pts) / n
    cyy = sum((p[1] - my) ** 2 for p in pts) / n
    cxy = sum((p[0] - mx) * (p[1] - my) for p in pts) / n

    if abs(cxy) < 1e-7:
        if cxx >= cyy:
            dx, dy = 1.0, 0.0
        else:
            dx, dy = 0.0, 1.0
    else:
        lam = 0.5 * ((cxx + cyy) + math.sqrt((cxx - cyy) ** 2 + 4.0 * cxy * cxy))
        dx = lam - cyy
        dy = cxy
        hyp = math.hypot(dx, dy)
        if hyp > 1e-9:
            dx, dy = dx / hyp, dy / hyp
        else:
            dx, dy = 1.0, 0.0

    nx, ny = -dy, dx
    return ((mx, my), (dx, dy), (nx, ny))


def intersect_lines_2d(p1, d1, p2, d2):
    """
    Finds 2D intersection of infinite lines: p1 + t1*d1 and p2 + t2*d2.
    Returns (x, y) or None if parallel.
    """
    det = d1[0] * d2[1] - d1[1] * d2[0]
    if abs(det) < 1e-4:
        return None
    dx = p2[0] - p1[0]
    dy = p2[1] - p1[1]
    t1 = (dx * d2[1] - dy * d2[0]) / det
    return (p1[0] + t1 * d1[0], p1[1] + t1 * d1[1])


def convex_hull_2d(pts, min_edge=1.0):
    """
    Computes simplified 2D convex hull (Monotone Chain) in counter-clockwise order.
    Ensures all consecutive edges >= min_edge.
    """
    unique = sorted(list(set((round(p[0], 4), round(p[1], 4)) for p in pts)))
    if len(unique) < 3:
        return unique

    def cross(o, a, b):
        return (a[0] - o[0]) * (b[1] - o[1]) - (a[1] - o[1]) * (b[0] - o[0])

    lower = []
    for p in unique:
        while len(lower) >= 2 and cross(lower[-2], lower[-1], p) <= 1e-6:
            lower.pop()
        lower.append(p)

    upper = []
    for p in reversed(unique):
        while len(upper) >= 2 and cross(upper[-2], upper[-1], p) <= 1e-6:
            upper.pop()
        upper.append(p)

    hull = lower[:-1] + upper[:-1]

    # Simplify small edges
    simplified = [hull[0]]
    for p in hull[1:]:
        if math.hypot(p[0] - simplified[-1][0], p[1] - simplified[-1][1]) >= min_edge:
            simplified.append(p)
    if len(simplified) > 2 and math.hypot(simplified[0][0] - simplified[-1][0], simplified[0][1] - simplified[-1][1]) < min_edge:
        simplified.pop()

    # Ensure counter-clockwise winding (positive signed area)
    area2 = 0.0
    n = len(simplified)
    for i in range(n):
        p1 = simplified[i]
        p2 = simplified[(i + 1) % n]
        area2 += p1[0] * p2[1] - p2[0] * p1[1]
    if area2 < 0:
        simplified.reverse()

    return simplified


def _point_in_poly_2d(px, py, poly):
    """
    Standard ray-casting point-in-polygon test.
    poly: [[x, y], ...]
    Returns True if (px, py) is strictly inside poly.
    """
    if not poly or len(poly) < 3:
        return False
    n = len(poly)
    if math.hypot(poly[0][0] - poly[-1][0], poly[0][1] - poly[-1][1]) < 1e-4:
        poly = poly[:-1]
        n = len(poly)
        if n < 3:
            return False
    inside = False
    p1x, p1y = poly[0][0], poly[0][1]
    for i in range(1, n + 1):
        p2 = poly[i % n]
        p2x, p2y = p2[0], p2[1]
        if min(p1y, p2y) < py <= max(p1y, p2y):
            if px <= max(p1x, p2x):
                if p1y != p2y:
                    xinters = (py - p1y) * (p2x - p1x) / (p2y - p1y) + p1x
                if p1x == p2x or px <= xinters:
                    inside = not inside
        p1x, p1y = p2x, p2y
    return inside


def find_closed_loops_2d(wall_lines, snap_tol=1.5):
    """
    Finds simple closed polygonal loops from 2D wall lines.
    wall_lines: list of dicts with "start", "end", and "dir".
    snap_tol: endpoint & corner snapping distance tolerance.
    Returns list of loop dicts sorted descending by area_sq_ft (capped at 24).
    """
    if not wall_lines or len(wall_lines) < 3:
        return []

    lines = []
    for wl in wall_lines:
        sx, sy = float(wl["start"][0]), float(wl["start"][1])
        ex, ey = float(wl["end"][0]), float(wl["end"][1])
        d = wl.get("dir")
        if not d or (d[0] == 0.0 and d[1] == 0.0):
            length = math.hypot(ex - sx, ey - sy)
            if length < 1e-4:
                continue
            d = [(ex - sx) / length, (ey - sy) / length]
        else:
            d = [float(d[0]), float(d[1])]
            norm = math.hypot(d[0], d[1])
            if norm > 1e-6:
                d = [d[0] / norm, d[1] / norm]
            else:
                d = [1.0, 0.0]
        lines.append({"start": [sx, sy], "end": [ex, ey], "dir": d})

    if len(lines) < 3:
        return []

    # Corner extension / intersection for lines within snap_tol
    n_lines = len(lines)
    for i in range(n_lines):
        for j in range(i + 1, n_lines):
            w1 = lines[i]
            w2 = lines[j]
            dot = w1["dir"][0] * w2["dir"][0] + w1["dir"][1] * w2["dir"][1]
            if abs(dot) > 0.85:
                continue
            ix_pt = intersect_lines_2d(w1["start"], w1["dir"], w2["start"], w2["dir"])
            if not ix_pt:
                continue
            d1_s = math.hypot(w1["start"][0] - ix_pt[0], w1["start"][1] - ix_pt[1])
            d1_e = math.hypot(w1["end"][0] - ix_pt[0], w1["end"][1] - ix_pt[1])
            d2_s = math.hypot(w2["start"][0] - ix_pt[0], w2["start"][1] - ix_pt[1])
            d2_e = math.hypot(w2["end"][0] - ix_pt[0], w2["end"][1] - ix_pt[1])

            if min(d1_s, d1_e) <= snap_tol and min(d2_s, d2_e) <= snap_tol:
                if d1_s < d1_e:
                    w1["start"] = [ix_pt[0], ix_pt[1]]
                else:
                    w1["end"] = [ix_pt[0], ix_pt[1]]
                if d2_s < d2_e:
                    w2["start"] = [ix_pt[0], ix_pt[1]]
                else:
                    w2["end"] = [ix_pt[0], ix_pt[1]]

    # Snap endpoints into unique graph nodes
    nodes = []
    def _get_node(pt):
        for idx, nd in enumerate(nodes):
            if math.hypot(pt[0] - nd[0], pt[1] - nd[1]) <= snap_tol:
                return idx
        nodes.append([pt[0], pt[1]])
        return len(nodes) - 1

    adj = defaultdict(set)
    for w in lines:
        u = _get_node(w["start"])
        v = _get_node(w["end"])
        if u != v:
            adj[u].add(v)
            adj[v].add(u)

    if len(nodes) < 3:
        return []

    # Find simple cycles of length 3 <= k <= 12 using bounded DFS
    num_nodes = len(nodes)
    seen_cycle_keys = set()
    raw_cycles = []

    for start_node in range(num_nodes):
        stack = [(start_node, None, [start_node])]
        while stack:
            curr, parent, path = stack.pop()
            for nbr in adj[curr]:
                if nbr == parent:
                    continue
                if nbr == start_node:
                    if len(path) >= 3:
                        ckey = tuple(sorted(path))
                        if ckey not in seen_cycle_keys:
                            seen_cycle_keys.add(ckey)
                            raw_cycles.append(list(path))
                elif nbr > start_node and nbr not in path:
                    if len(path) < 12:
                        stack.append((nbr, curr, path + [nbr]))

    loops = []
    for cycle in raw_cycles:
        poly = [[nodes[idx][0], nodes[idx][1]] for idx in cycle]
        k = len(poly)
        signed_area2 = 0.0
        for i in range(k):
            p1 = poly[i]
            p2 = poly[(i + 1) % k]
            signed_area2 += p1[0] * p2[1] - p2[0] * p1[1]

        area = 0.5 * abs(signed_area2)
        if area < 4.0:
            continue

        if signed_area2 < 0.0:
            poly.reverse()
            signed_area2 = -signed_area2

        cx_sum = 0.0
        cy_sum = 0.0
        for i in range(k):
            p1 = poly[i]
            p2 = poly[(i + 1) % k]
            factor = p1[0] * p2[1] - p2[0] * p1[1]
            cx_sum += (p1[0] + p2[0]) * factor
            cy_sum += (p1[1] + p2[1]) * factor

        if abs(signed_area2) > 1e-6:
            cx = cx_sum / (3.0 * signed_area2)
            cy = cy_sum / (3.0 * signed_area2)
        else:
            cx = sum(p[0] for p in poly) / float(k)
            cy = sum(p[1] for p in poly) / float(k)

        min_x = min(p[0] for p in poly)
        max_x = max(p[0] for p in poly)
        min_y = min(p[1] for p in poly)
        max_y = max(p[1] for p in poly)

        loops.append({
            "area_sq_ft": round(area, 2),
            "center": [round(cx, 3), round(cy, 3)],
            "bounds": [round(min_x, 3), round(max_x, 3), round(min_y, 3), round(max_y, 3)],
            "vertices": [[round(p[0], 3), round(p[1], 3)] for p in poly]
        })

    loops.sort(key=lambda item: item["area_sq_ft"], reverse=True)
    loops = loops[:24]
    for idx, lp in enumerate(loops, 1):
        lp["loop_id"] = "LOOP_{}".format(idx)
        lp["name"] = "Loop {} ({:.0f} sq ft)".format(idx, lp["area_sq_ft"])

    return loops


def analyze_horizontal_slices(points, vertical_voxels, all_voxels, params, story_floor_z, story_ceil_z):
    """
    Performs v6 2 ft Plan-Cut horizontal slicing, 2D continuous wall extraction,
    closed-loop room discovery, and compact equipment cluster detection.
    Returns (plan_slices, closed_loops).
    """
    params = params or {}
    slice_h = max(0.5, float(params.get("slice_height_ft", 2.0) or 2.0))
    voxel_resolution = float(params.get("voxel_resolution", 0.20) or 0.20)
    max_wall_thickness = float(params.get("max_wall_thickness", 2.0) or 2.0)
    dist_tol = max(0.14, voxel_resolution * 0.85)

    ref_voxels = all_voxels if all_voxels else points
    if not ref_voxels:
        return [], []

    z_min = min(v[2] for v in ref_voxels)
    z_max = max(v[2] for v in ref_voxels)
    if z_max - z_min < 0.5:
        z_max = z_min + 2.0

    total_span = z_max - z_min
    if total_span / slice_h > 24.0:
        step = total_span / 24.0
        num_slices = 24
    else:
        step = slice_h
        num_slices = max(1, int(math.ceil(total_span / step)))

    slice_all_map = defaultdict(list)
    for v in ref_voxels:
        s_idx = int(math.floor((v[2] - z_min) / step))
        if s_idx < 0:
            s_idx = 0
        elif s_idx >= num_slices:
            s_idx = num_slices - 1
        slice_all_map[s_idx].append(v)

    slice_vert_map = defaultdict(list)
    vert_voxel_set = set()
    for v in (vertical_voxels or []):
        vert_voxel_set.add((round(v[0], 3), round(v[1], 3), round(v[2], 3)))
        s_idx = int(math.floor((v[2] - z_min) / step))
        if s_idx < 0:
            s_idx = 0
        elif s_idx >= num_slices:
            s_idx = num_slices - 1
        slice_vert_map[s_idx].append(v)

    plan_slices = []

    for idx in range(num_slices):
        z0 = z_min + idx * step
        z1 = z_min + (idx + 1) * step
        if idx == num_slices - 1:
            z1 = max(z1, z_max)

        slice_all_pts = slice_all_map[idx]
        slice_vert_pts = slice_vert_map[idx]

        # 1. 2D slice points sample (<= 900) for Plan-Cut Canvas
        if len(slice_all_pts) <= 900:
            sampled_all = slice_all_pts
        else:
            step_s = float(len(slice_all_pts)) / 900.0
            sampled_all = [slice_all_pts[int(i * step_s)] for i in range(900)]

        sample_2d = []
        for v in sampled_all:
            is_planar = 1 if (round(v[0], 3), round(v[1], 3), round(v[2], 3)) in vert_voxel_set else 0
            sample_2d.append([round(v[0], 3), round(v[1], 3), is_planar])

        # 2. Extract 2D wall lines via fast RANSAC (<= 40 trials on <= 600 points)
        raw_segs = []
        if len(slice_vert_pts) >= 6:
            if len(slice_vert_pts) > 600:
                step_p = float(len(slice_vert_pts)) / 600.0
                pool = [slice_vert_pts[int(i * step_p)] for i in range(600)]
            else:
                pool = list(slice_vert_pts)

            pass_idx = 0
            misses = 0
            while len(pool) >= 6 and misses < 3 and pass_idx < 10:
                pass_idx += 1
                if len(pool) > 160:
                    eval_pool = pool[::max(1, len(pool) // 120)]
                else:
                    eval_pool = pool

                if len(eval_pool) < 2:
                    break

                best_cnt = 0
                best_p1 = None
                best_nx = 0.0
                best_ny = 0.0

                valid_trials = 0
                for _ in range(80):
                    if valid_trials >= 35:
                        break
                    p1, p2 = random.sample(eval_pool, 2)
                    d = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
                    if d < 0.60:
                        continue
                    dx = (p2[0] - p1[0]) / d
                    dy = (p2[1] - p1[1]) / d
                    nx, ny = -dy, dx

                    if len(p1) > 4 and len(p2) > 4:
                        if abs(p1[3] * nx + p1[4] * ny) < 0.45 or abs(p2[3] * nx + p2[4] * ny) < 0.45:
                            continue

                    valid_trials += 1
                    cnt = 0
                    for p in eval_pool:
                        dist = abs((p[0] - p1[0]) * nx + (p[1] - p1[1]) * ny)
                        if dist <= dist_tol:
                            cnt += 1

                    if cnt > best_cnt:
                        best_cnt = cnt
                        best_p1 = p1
                        best_nx = nx
                        best_ny = ny

                if best_p1 is None or best_cnt < 4:
                    misses += 1
                    continue

                best_inliers = []
                for p in pool:
                    dist = abs((p[0] - best_p1[0]) * best_nx + (p[1] - best_p1[1]) * best_ny)
                    if dist <= dist_tol:
                        if len(p) > 4:
                            dot = abs(p[3] * best_nx + p[4] * best_ny)
                            if dot >= 0.45:
                                best_inliers.append(p)
                        else:
                            best_inliers.append(p)

                if len(best_inliers) < 6:
                    misses += 1
                    bad_set = set(id(p) for p in best_inliers)
                    pool = [p for p in pool if id(p) not in bad_set]
                    continue

                misses = 0
                (mx, my), (dx, dy), (nx, ny) = pca_line_2d(best_inliers)
                ang = math.atan2(dy, dx)
                if abs(math.sin(ang)) < math.sin(math.radians(3.5)):
                    dx, dy = 1.0, 0.0
                    nx, ny = 0.0, 1.0
                elif abs(math.cos(ang)) < math.sin(math.radians(3.5)):
                    dx, dy = 0.0, 1.0
                    nx, ny = -1.0, 0.0

                t_list = [(p[0] - mx) * dx + (p[1] - my) * dy for p in best_inliers]
                t_list.sort()

                # Split gaps > 1.8 ft
                runs = []
                curr_run = [t_list[0]]
                for t_val in t_list[1:]:
                    if t_val - curr_run[-1] > 1.8:
                        runs.append(curr_run)
                        curr_run = [t_val]
                    else:
                        curr_run.append(t_val)
                runs.append(curr_run)

                for r in runs:
                    t_min = r[0]
                    t_max = r[-1]
                    seg_len = t_max - t_min
                    if seg_len >= 1.0 and len(r) >= 4:
                        raw_segs.append({
                            "start": [mx + t_min * dx, my + t_min * dy],
                            "end": [mx + t_max * dx, my + t_max * dy],
                            "dir": [dx, dy],
                            "normal": [nx, ny],
                            "length": seg_len
                        })

                inlier_ids = set(id(p) for p in best_inliers)
                pool = [p for p in pool if id(p) not in inlier_ids]

        # Merge collinear segments (|dot| >= 0.96, perp offset <= 0.40 ft, gap <= 2.5 ft)
        merged_segs = list(raw_segs)
        did_merge = True
        while did_merge:
            did_merge = False
            n_s = len(merged_segs)
            for i in range(n_s):
                for j in range(i + 1, n_s):
                    s1 = merged_segs[i]
                    s2 = merged_segs[j]
                    d1 = s1["dir"]
                    d2 = s2["dir"]
                    dot = d1[0] * d2[0] + d1[1] * d2[1]
                    if abs(dot) < 0.96:
                        continue
                    dx, dy = d1[0], d1[1]
                    nx, ny = -dy, dx

                    w1_perp = s1["start"][0] * nx + s1["start"][1] * ny
                    w2_perp = s2["start"][0] * nx + s2["start"][1] * ny
                    if abs(w1_perp - w2_perp) > 0.40:
                        continue

                    u1_a = s1["start"][0] * dx + s1["start"][1] * dy
                    u1_b = s1["end"][0] * dx + s1["end"][1] * dy
                    min_u1, max_u1 = min(u1_a, u1_b), max(u1_a, u1_b)

                    u2_a = s2["start"][0] * dx + s2["start"][1] * dy
                    u2_b = s2["end"][0] * dx + s2["end"][1] * dy
                    min_u2, max_u2 = min(u2_a, u2_b), max(u2_a, u2_b)

                    if max_u1 < min_u2:
                        gap = min_u2 - max_u1
                    elif max_u2 < min_u1:
                        gap = min_u1 - max_u2
                    else:
                        gap = 0.0

                    if gap > 2.5:
                        continue

                    min_u = min(min_u1, min_u2)
                    max_u = max(max_u1, max_u2)
                    l1 = max(0.1, max_u1 - min_u1)
                    l2 = max(0.1, max_u2 - min_u2)
                    w_comb = (w1_perp * l1 + w2_perp * l2) / (l1 + l2)

                    s1["start"] = [min_u * dx + w_comb * nx, min_u * dy + w_comb * ny]
                    s1["end"] = [max_u * dx + w_comb * nx, max_u * dy + w_comb * ny]
                    s1["length"] = max_u - min_u

                    merged_segs.pop(j)
                    did_merge = True
                    break
                if did_merge:
                    break

        # Pair parallel faces (0.22 <= t <= max_wall_thickness) into centerline lines
        wall_lines = []
        used_s = set()
        n_ms = len(merged_segs)
        for i in range(n_ms):
            if i in used_s:
                continue
            sA = merged_segs[i]
            best_j = None
            best_t = 0.0
            for j in range(i + 1, n_ms):
                if j in used_s:
                    continue
                sB = merged_segs[j]
                dot = sA["dir"][0] * sB["dir"][0] + sA["dir"][1] * sB["dir"][1]
                if abs(dot) < 0.96:
                    continue
                nx, ny = -sA["dir"][1], sA["dir"][0]
                t = abs((sB["start"][0] - sA["start"][0]) * nx + (sB["start"][1] - sA["start"][1]) * ny)
                if not (0.22 <= t <= max_wall_thickness):
                    continue

                dx, dy = sA["dir"][0], sA["dir"][1]
                uA1 = sA["start"][0] * dx + sA["start"][1] * dy
                uA2 = sA["end"][0] * dx + sA["end"][1] * dy
                uB1 = sB["start"][0] * dx + sB["start"][1] * dy
                uB2 = sB["end"][0] * dx + sB["end"][1] * dy
                minA, maxA = min(uA1, uA2), max(uA1, uA2)
                minB, maxB = min(uB1, uB2), max(uB1, uB2)
                overlap = min(maxA, maxB) - max(minA, minB)
                if overlap < 0.20 * min(sA["length"], sB["length"]):
                    continue

                best_j = j
                best_t = t
                break

            if best_j is not None:
                used_s.add(i)
                used_s.add(best_j)
                sB = merged_segs[best_j]
                dx, dy = sA["dir"][0], sA["dir"][1]
                nx, ny = -dy, dx
                uA1 = sA["start"][0] * dx + sA["start"][1] * dy
                uA2 = sA["end"][0] * dx + sA["end"][1] * dy
                uB1 = sB["start"][0] * dx + sB["start"][1] * dy
                uB2 = sB["end"][0] * dx + sB["end"][1] * dy
                min_u = min(uA1, uA2, uB1, uB2)
                max_u = max(uA1, uA2, uB1, uB2)

                wA = sA["start"][0] * nx + sA["start"][1] * ny
                wB = sB["start"][0] * nx + sB["start"][1] * ny
                mid_w = 0.5 * (wA + wB)

                sx = min_u * dx + mid_w * nx
                sy = min_u * dy + mid_w * ny
                ex = max_u * dx + mid_w * nx
                ey = max_u * dy + mid_w * ny

                wall_lines.append({
                    "start": [round(sx, 3), round(sy, 3)],
                    "end": [round(ex, 3), round(ey, 3)],
                    "dir": [round(dx, 4), round(dy, 4)],
                    "thickness_ft": round(best_t, 3),
                    "length_ft": round(max_u - min_u, 3),
                    "is_paired": True
                })
            else:
                used_s.add(i)
                wall_lines.append({
                    "start": [round(sA["start"][0], 3), round(sA["start"][1], 3)],
                    "end": [round(sA["end"][0], 3), round(sA["end"][1], 3)],
                    "dir": [round(sA["dir"][0], 4), round(sA["dir"][1], 4)],
                    "thickness_ft": 0.50,
                    "length_ft": round(sA["length"], 3),
                    "is_paired": False
                })

        # 3. Closed loops for this slice
        snap_tol = max(1.5, 1.5 * max_wall_thickness)
        loops = find_closed_loops_2d(wall_lines, snap_tol=snap_tol)
        for lp in loops:
            lp["z_min"] = round(z0, 2)
            lp["z_max"] = round(z1, 2)
            lp["equipment_count"] = 0

        # 4. Equipment clutter detector
        equip_list = []
        if slice_all_pts:
            pts_to_check = slice_all_pts
            if len(pts_to_check) > 500:
                st = max(1, len(pts_to_check) // 400)
                pts_to_check = pts_to_check[::st]

            non_wall_pts = []
            for p in pts_to_check:
                px, py = p[0], p[1]
                is_near = False
                for wl in wall_lines:
                    sx, sy = wl["start"]
                    ex, ey = wl["end"]
                    t_w = wl.get("thickness_ft", 0.50)
                    abx = ex - sx
                    aby = ey - sy
                    len_sq = abx * abx + aby * aby
                    if len_sq < 1e-4:
                        continue
                    u = ((px - sx) * abx + (py - sy) * aby) / len_sq
                    u_cl = max(0.0, min(1.0, u))
                    d_sq = (px - (sx + u_cl * abx)) ** 2 + (py - (sy + u_cl * aby)) ** 2
                    thresh = (t_w * 0.5 + 0.40)
                    if d_sq <= thresh * thresh:
                        is_near = True
                        break
                if not is_near:
                    non_wall_pts.append(p)

            if len(non_wall_pts) >= 5:
                grid_size = 2.0
                cell_map = defaultdict(list)
                for p in non_wall_pts:
                    gx = int(math.floor(p[0] / grid_size))
                    gy = int(math.floor(p[1] / grid_size))
                    cell_map[(gx, gy)].append(p)

                cell_keys = set(cell_map.keys())
                visited_cells = set()
                clusters = []
                for c in cell_keys:
                    if c not in visited_cells:
                        cluster_pts = []
                        queue = [c]
                        visited_cells.add(c)
                        while queue:
                            curr = queue.pop(0)
                            cluster_pts.extend(cell_map[curr])
                            cx_c, cy_c = curr
                            for dx in (-1, 0, 1):
                                for dy in (-1, 0, 1):
                                    nbr = (cx_c + dx, cy_c + dy)
                                    if nbr in cell_keys and nbr not in visited_cells:
                                        visited_cells.add(nbr)
                                        queue.append(nbr)
                        if len(cluster_pts) >= 5:
                            clusters.append(cluster_pts)

                for cl_pts in clusters:
                    bx0 = min(p[0] for p in cl_pts)
                    bx1 = max(p[0] for p in cl_pts)
                    by0 = min(p[1] for p in cl_pts)
                    by1 = max(p[1] for p in cl_pts)
                    extent = max(bx1 - bx0, by1 - by0)
                    if extent <= 12.0:
                        cx = (bx0 + bx1) * 0.5
                        cy = (by0 + by1) * 0.5
                        matched_loop_id = "Exterior"
                        for lp in loops:
                            if _point_in_poly_2d(cx, cy, lp["vertices"]):
                                matched_loop_id = lp["loop_id"]
                                lp["equipment_count"] = lp.get("equipment_count", 0) + 1
                                break
                        equip_list.append({
                            "name": "Equip S{}-{}".format(idx + 1, len(equip_list) + 1),
                            "center": [round(cx, 3), round(cy, 3)],
                            "bounds": [round(bx0, 3), round(bx1, 3), round(by0, 3), round(by1, 3), round(z0, 2), round(z1, 2)],
                            "loop_id": matched_loop_id
                        })
                        if len(equip_list) >= 16:
                            break

        plan_slices.append({
            "slice_id": "SLICE_{}".format(idx + 1),
            "name": "Slice {}: {:+.1f}' to {:+.1f}'".format(idx + 1, round(z0, 1), round(z1, 1)),
            "z_min_ft": round(z0, 2),
            "z_max_ft": round(z1, 2),
            "point_count": len(slice_all_pts),
            "wall_line_count": len(wall_lines),
            "loop_count": len(loops),
            "equipment_count": len(equip_list),
            "points_2d": sample_2d,
            "wall_lines": wall_lines,
            "loops": loops,
            "equipment": equip_list
        })

    # Aggregate unique closed loops
    all_loops = []
    for sl in plan_slices:
        for lp in sl["loops"]:
            all_loops.append(dict(lp))

    closed_loops = []
    for lp in sorted(all_loops, key=lambda it: it["area_sq_ft"], reverse=True):
        is_dup = False
        c_lp = lp["center"]
        a_lp = lp["area_sq_ft"]
        for u in closed_loops:
            c_u = u["center"]
            a_u = u["area_sq_ft"]
            dist = math.hypot(c_lp[0] - c_u[0], c_lp[1] - c_u[1])
            if dist <= 2.0 and abs(a_lp - a_u) / max(0.1, a_u) <= 0.35:
                is_dup = True
                break
        if not is_dup:
            closed_loops.append(lp)

    closed_loops.sort(key=lambda it: it["area_sq_ft"], reverse=True)
    closed_loops = closed_loops[:24]
    for i, ul in enumerate(closed_loops, 1):
        ul["loop_id"] = "LOOP_{}".format(i)
        ul["name"] = "Loop {} ({:.0f} sq ft)".format(i, ul["area_sq_ft"])

    return plan_slices, closed_loops


# =============================================================================
# AUTO-DISCOVER BOUNDED CLUSTER REGIONS (v4)
# =============================================================================

def discover_cluster_regions(detected_walls, points, noise_voxels=None, max_regions=16):
    """
    Auto-discovers up to 16 bounded 3D cluster regions:
    1. Connected wall networks (Architectural Wall Network, Ceiling / Soffit Zone, Rooftop / Equipment Cluster)
    2. Dense unmatched noise voxel islands (Isolated Clutter Island)
    """
    raw_regions = []
    n_cw = len(detected_walls)

    stride = max(1, len(points) // 4000) if len(points) > 4000 else 1
    pts_eval = points[::stride]

    # 1. Group connected walls (endpoints within 2.0 ft and overlapping in Z)
    if n_cw > 0:
        adj = defaultdict(list)
        for i in range(n_cw):
            w1 = detected_walls[i]
            p1_s = w1["start_point"]
            p1_e = w1["end_point"]
            w1_z_min = float(w1.get("base_elevation_ft", p1_s[2]))
            w1_z_max = float(w1.get("top_elevation_ft", w1_z_min + w1.get("height_ft", 10.0)))
            for j in range(i + 1, n_cw):
                w2 = detected_walls[j]
                p2_s = w2["start_point"]
                p2_e = w2["end_point"]
                w2_z_min = float(w2.get("base_elevation_ft", p2_s[2]))
                w2_z_max = float(w2.get("top_elevation_ft", w2_z_min + w2.get("height_ft", 10.0)))

                z_ov = min(w1_z_max, w2_z_max) - max(w1_z_min, w2_z_min)
                if z_ov <= -0.1:
                    continue

                d_min = min(
                    math.hypot(p1_s[0] - p2_s[0], p1_s[1] - p2_s[1]),
                    math.hypot(p1_s[0] - p2_e[0], p1_s[1] - p2_e[1]),
                    math.hypot(p1_e[0] - p2_s[0], p1_e[1] - p2_s[1]),
                    math.hypot(p1_e[0] - p2_e[0], p1_e[1] - p2_e[1])
                )
                if d_min <= 2.0:
                    adj[i].append(j)
                    adj[j].append(i)

        visited = set()
        for i in range(n_cw):
            if i not in visited:
                comp = []
                queue = [i]
                visited.add(i)
                while queue:
                    curr = queue.pop(0)
                    comp.append(curr)
                    for neighbor in adj[curr]:
                        if neighbor not in visited:
                            visited.add(neighbor)
                            queue.append(neighbor)

                comp_walls = [detected_walls[idx] for idx in comp]
                all_x = []
                all_y = []
                all_z = []
                for w in comp_walls:
                    all_x.extend([w["start_point"][0], w["end_point"][0]])
                    all_y.extend([w["start_point"][1], w["end_point"][1]])
                    z_min = float(w.get("base_elevation_ft", w["start_point"][2]))
                    z_max = float(w.get("top_elevation_ft", z_min + w.get("height_ft", 10.0)))
                    all_z.extend([z_min, z_max])

                x0 = min(all_x) - 0.5
                x1 = max(all_x) + 0.5
                y0 = min(all_y) - 0.5
                y1 = max(all_y) + 0.5
                z0 = min(all_z) - 0.2
                z1 = max(all_z) + 0.2

                pt_cnt = 0
                for p in pts_eval:
                    if x0 <= p[0] <= x1 and y0 <= p[1] <= y1 and z0 <= p[2] <= z1:
                        pt_cnt += 1
                pt_cnt *= stride

                all_equip = all(w.get("wall_subcategory") == "Equipment / Clutter Boxes" for w in comp_walls)
                all_soffit = all(w.get("wall_subcategory") == "Ceiling Soffits / Bulkheads" for w in comp_walls)

                if all_equip:
                    classification = "Rooftop / Equipment Cluster"
                    action = "Exclude"
                elif all_soffit:
                    classification = "Ceiling / Soffit Zone"
                    action = "Include"
                else:
                    classification = "Architectural Wall Network"
                    action = "Include"

                raw_regions.append({
                    "classification": classification,
                    "action": action,
                    "bounds": [x0, x1, y0, y1, z0, z1],
                    "point_count": pt_cnt
                })

    # 2. Dense unmatched noise voxel islands
    if noise_voxels:
        cell_size = 3.0
        grid_map = defaultdict(list)
        for nv in noise_voxels:
            gx = int(math.floor(nv[0] / cell_size))
            gy = int(math.floor(nv[1] / cell_size))
            gz = int(math.floor(nv[2] / cell_size))
            grid_map[(gx, gy, gz)].append(nv)

        grid_keys = set(grid_map.keys())
        visited_cells = set()
        for cell in grid_keys:
            if cell not in visited_cells:
                cell_comp = []
                queue = [cell]
                visited_cells.add(cell)
                while queue:
                    curr = queue.pop(0)
                    cell_comp.append(curr)
                    cx, cy, cz = curr
                    for dx in (-1, 0, 1):
                        for dy in (-1, 0, 1):
                            for dz in (-1, 0, 1):
                                if dx == 0 and dy == 0 and dz == 0:
                                    continue
                                neighbor = (cx + dx, cy + dy, cz + dz)
                                if neighbor in grid_keys and neighbor not in visited_cells:
                                    visited_cells.add(neighbor)
                                    queue.append(neighbor)

                comp_pts = []
                for c in cell_comp:
                    comp_pts.extend(grid_map[c])

                if len(comp_pts) >= 15:
                    ix0 = min(p[0] for p in comp_pts) - 0.5
                    ix1 = max(p[0] for p in comp_pts) + 0.5
                    iy0 = min(p[1] for p in comp_pts) - 0.5
                    iy1 = max(p[1] for p in comp_pts) + 0.5
                    iz0 = min(p[2] for p in comp_pts) - 0.2
                    iz1 = max(p[2] for p in comp_pts) + 0.2
                    island_vol = max(0.01, (ix1 - ix0) * (iy1 - iy0) * (iz1 - iz0))

                    max_ov = 0.0
                    for reg in raw_regions:
                        rb = reg["bounds"]
                        ox = max(0.0, min(ix1, rb[1]) - max(ix0, rb[0]))
                        oy = max(0.0, min(iy1, rb[3]) - max(iy0, rb[2]))
                        oz = max(0.0, min(iz1, rb[5]) - max(iz0, rb[4]))
                        inter_vol = ox * oy * oz
                        ov = inter_vol / island_vol
                        if ov > max_ov:
                            max_ov = ov

                    if max_ov <= 0.50:
                        pt_cnt = sum(1 for p in pts_eval if ix0 <= p[0] <= ix1 and iy0 <= p[1] <= iy1 and iz0 <= p[2] <= iz1) * stride
                        raw_regions.append({
                            "classification": "Isolated Clutter Island",
                            "action": "Exclude",
                            "bounds": [ix0, ix1, iy0, iy1, iz0, iz1],
                            "point_count": pt_cnt
                        })

    raw_regions = raw_regions[:max_regions]
    cluster_regions = []
    for idx, r in enumerate(raw_regions, 1):
        x0, x1, y0, y1, z0, z1 = r["bounds"]
        cluster_regions.append({
            "region_id": "REG_{}".format(idx),
            "name": "R{}: {}".format(idx, r["classification"]),
            "classification": r["classification"],
            "action": r["action"],
            "bounds": [round(x0, 3), round(x1, 3), round(y0, 3), round(y1, 3), round(z0, 3), round(z1, 3)],
            "point_count": r["point_count"],
            "dimensions_text": "{:.1f}' x {:.1f}' x {:.1f}'".format(x1 - x0, y1 - y0, z1 - z0)
        })

    return cluster_regions


# =============================================================================
# 2D 1-INCH SLICE AVERAGING & PREVIEW PIPELINE (Module A + B + C Chain)
# =============================================================================

def _build_lean_vertical_slices(raw_slices, overlays_map):
    """Strips heavy raw 'grid' bytearrays and 'active_cells' from vertical slices."""
    lean = []
    for vs in (raw_slices or []):
        vsid = vs.get("slice_id", "")
        lean.append({
            "slice_index": vs.get("slice_index", 0),
            "slice_id": vsid,
            "axis": vs.get("axis", "x"),
            "coord_min": vs.get("coord_min", 0.0),
            "coord_max": vs.get("coord_max", 0.0),
            "coord_mid": vs.get("coord_mid", 0.0),
            "u_axis": vs.get("u_axis", "y"),
            "point_count": vs.get("point_count", 0),
            "plenum_point_count": vs.get("plenum_point_count", 0),
            "u_min": vs.get("u_min", 0.0),
            "u_max": vs.get("u_max", 0.0),
            "z_min": vs.get("z_min", 0.0),
            "z_max": vs.get("z_max", 0.0),
            "grid_meta": vs.get("grid_meta", {}),
            "png_path": vs.get("png_path"),
            "p98": vs.get("p98", 1.0),
            "overlays": overlays_map.get(vsid, {"segments": [], "paired": []})
        })
    return lean


def run_2d_slice_averaging_pipeline(payload):
    """
    Executes the 2D 1-inch slice averaging & cut-plane preview pipeline.
    Chains slicer_2d -> line_averager -> preview_bridge.
    IronPython 2.7 compatible (no f-strings, no type annotations).

    Parameters:
        payload (dict):
            - "points": 3D point cloud coordinates [[x, y, z, ...], ...]
            - "bounds": [min_x, max_x, min_y, max_y, min_z, max_z] (optional)
            - "params": dict with:
                - "export_pngs": bool (default True)
                - "slice_cache_dir": str (optional target directory for PNGs)
                - "reference_cut_ft": float (default 4.0 ft above floor)
                - "slice_height_ft": float (optional override)

    Returns:
        dict:
            - "datum": dict with z_floor, z_ceiling, z_deck, story_height, peaks
            - "slice_manifest": lean slice manifest dict (stripped of heavy 'grid' bytearrays)
            - "averaged_lines": list of classified averaged centerline wall/duct dicts
            - "openings": list of classified opening dicts (Door / Window)
            - "preview_lines": list of projected 2D preview line dicts at reference cut plane
            - "stats": dict with execution metrics and counts
    """
    t0 = time.time()
    payload = payload or {}
    points = payload.get("points") or []
    bounds = payload.get("bounds")
    params = payload.get("params") or {}

    mask_rects = params.get("mask_rects") or []
    if mask_rects and points:
        norm_masks = []
        for mr in mask_rects:
            if mr and len(mr) >= 4:
                try:
                    x0, x1 = float(mr[0]), float(mr[1])
                    y0, y1 = float(mr[2]), float(mr[3])
                    norm_masks.append((min(x0, x1), max(x0, x1), min(y0, y1), max(y0, y1)))
                except (ValueError, TypeError):
                    continue
        if norm_masks:
            filtered_pts = []
            for p in points:
                px = float(p[0])
                py = float(p[1])
                masked = False
                for mx0, mx1, my0, my1 in norm_masks:
                    if mx0 <= px <= mx1 and my0 <= py <= my1:
                        masked = True
                        break
                if not masked:
                    filtered_pts.append(p)
            points = filtered_pts

    if not points:
        empty_datum = {
            "z_floor": 0.0,
            "z_ceiling": 10.0,
            "z_deck": 12.0,
            "story_height": 10.0,
            "peaks": []
        }
        empty_manifest = {
            "session_dir": "",
            "datum": empty_datum,
            "grid_meta": {
                "origin_x": 0.0,
                "origin_y": 0.0,
                "px_per_ft": 48.0,
                "width": 1,
                "height": 1
            },
            "slices": [],
            "x_slices": [],
            "y_slices": []
        }
        return {
            "datum": empty_datum,
            "slice_manifest": empty_manifest,
            "averaged_lines": [],
            "openings": [],
            "preview_lines": [],
            "stats": {
                "slice_count": 0,
                "averaged_line_count": 0,
                "opening_count": 0,
                "preview_line_count": 0,
                "duration_sec": 0.0
            }
        }

    # a & b. Datum elevation detection
    datum = None
    pts_for_slicer = points
    if slicer_2d is not None:
        pts_np = slicer_2d._extract_xyz_array_numpy(points)
        if pts_np is not None:
            pts_for_slicer = pts_np
        datum = slicer_2d.detect_datum_elevations(pts_for_slicer)
    if not datum:
        datum = {
            "z_floor": 0.0,
            "z_ceiling": 10.0,
            "z_deck": 12.0,
            "story_height": 10.0,
            "peaks": []
        }

    # c. Export PNG setup (enabled by default for 1-inch MRI PNG generation)
    export_pngs = bool(params.get("export_pngs", True))
    output_dir = params.get("slice_cache_dir")
    if export_pngs and not output_dir:
        output_dir = tempfile.mkdtemp(prefix="scan2bim_slices_")

    # d. 1-inch slice generation (all 1-inch slices in memory; milestone PNGs on disk)
    slice_manifest = None
    if slicer_2d is not None:
        milestone_step_ft = params.get("export_milestone_step_ft", 2.0)
        milestone_elevs_ft = params.get("milestone_elevs_ft")
        cap_z_to_milestones = bool(params.get("cap_z_to_milestones", True))
        slice_manifest = slicer_2d.generate_1inch_slices(
            pts_for_slicer,
            bounds=bounds,
            datum=datum,
            output_dir=output_dir,
            export_pngs=export_pngs,
            export_milestone_step_ft=milestone_step_ft,
            milestone_elevs_ft=milestone_elevs_ft,
            cap_z_to_milestones=cap_z_to_milestones
        )
    else:
        slice_manifest = {
            "session_dir": output_dir or "",
            "datum": datum,
            "grid_meta": {
                "origin_x": 0.0,
                "origin_y": 0.0,
                "px_per_ft": 48.0,
                "width": 1,
                "height": 1
            },
            "slices": []
        }

    # e. Line averaging across stacked slices
    avg_res = {}
    if line_averager is not None:
        major_walls_only = bool(params.get("major_walls_only", True))
        avg_res = line_averager.run_line_averaging(
            slice_manifest,
            pts_for_slicer,
            datum,
            major_walls_only=major_walls_only
        )
    averaged_lines = avg_res.get("averaged_lines", [])
    openings = avg_res.get("openings", [])
    per_slice_overlays = avg_res.get("per_slice_overlays", {})

    # e2. X-axis and Y-axis vertical MRI slices + continuous line overlays
    x_slices_clean = []
    y_slices_clean = []
    if slicer_2d is not None and hasattr(slicer_2d, "generate_vertical_axis_slices"):
        raw_x_slices = slicer_2d.generate_vertical_axis_slices(
            pts_for_slicer,
            datum=datum,
            axis="X",
            max_slices=12,
            output_dir=output_dir,
            export_pngs=export_pngs
        )
        raw_y_slices = slicer_2d.generate_vertical_axis_slices(
            pts_for_slicer,
            datum=datum,
            axis="Y",
            max_slices=12,
            output_dir=output_dir,
            export_pngs=export_pngs
        )
        x_overlays = {}
        y_overlays = {}
        if line_averager is not None and hasattr(line_averager, "extract_vertical_axis_lines"):
            x_grid_meta = raw_x_slices[0].get("grid_meta") if raw_x_slices else None
            y_grid_meta = raw_y_slices[0].get("grid_meta") if raw_y_slices else None
            x_overlays = line_averager.extract_vertical_axis_lines(raw_x_slices, x_grid_meta)
            y_overlays = line_averager.extract_vertical_axis_lines(raw_y_slices, y_grid_meta)

        x_slices_clean = _build_lean_vertical_slices(raw_x_slices, x_overlays)
        y_slices_clean = _build_lean_vertical_slices(raw_y_slices, y_overlays)

    # f & g. Cut-plane preview network projection
    cut_elev = float(params.get("reference_cut_ft", 4.0))
    preview_lines = []
    if preview_bridge is not None:
        preview_lines = preview_bridge.slice_averaged_network_at_elevation(
            averaged_lines,
            openings,
            cut_elev_above_floor_ft=cut_elev,
            datum=datum
        )

    # h. Strip heavy raw 'grid' bytearrays (and active_cells) for lean JSON IPC
    clean_slices = []
    for s in slice_manifest.get("slices", []):
        sid = s.get("slice_id", "")
        clean_s = {
            "slice_index": s.get("slice_index", 0),
            "slice_id": sid,
            "band_index": s.get("band_index", 0),
            "z_min": s.get("z_min", 0.0),
            "z_max": s.get("z_max", 0.0),
            "z_mid": s.get("z_mid", 0.0),
            "domain": s.get("domain", ""),
            "is_ref_cut_4ft": s.get("is_ref_cut_4ft", False),
            "is_door_header_7ft": s.get("is_door_header_7ft", False),
            "point_count": s.get("point_count", 0),
            "png_path": s.get("png_path"),
            "p98": s.get("p98", 1.0),
            "overlays": per_slice_overlays.get(sid, {"segments": [], "paired": []})
        }
        clean_slices.append(clean_s)

    clean_manifest = {
        "session_dir": slice_manifest.get("session_dir", ""),
        "datum": slice_manifest.get("datum", datum),
        "grid_meta": slice_manifest.get("grid_meta", {}),
        "z_max_cap": slice_manifest.get("z_max_cap"),
        "slices": clean_slices,
        "x_slices": x_slices_clean,
        "y_slices": y_slices_clean
    }

    t_end = time.time()
    stats = {
        "slice_count": len(clean_slices),
        "x_slice_count": len(x_slices_clean),
        "y_slice_count": len(y_slices_clean),
        "averaged_line_count": len(averaged_lines),
        "opening_count": len(openings),
        "preview_line_count": len(preview_lines),
        "duration_sec": round(t_end - t0, 3)
    }

    return {
        "datum": datum,
        "slice_manifest": clean_manifest,
        "averaged_lines": averaged_lines,
        "openings": openings,
        "preview_lines": preview_lines,
        "stats": stats
    }


def run_gpu_milestone_line_extraction(payload):
    """
    Extracts tiled OpenCV MORPH_CLOSE + LSD + colinear-merged lines directly from
    Revit GPU-rendered milestone PNGs and projects preview lines at reference_cut_ft.
    IronPython 2.7 compatible.
    """
    payload = payload or {}
    params = payload.get("params") or {}
    gpu_milestones = payload.get("gpu_milestones") or params.get("gpu_milestones") or []
    datum = payload.get("datum") if payload.get("datum") is not None else params.get("datum")
    mask_rects = payload.get("mask_rects") if payload.get("mask_rects") is not None else params.get("mask_rects")
    reference_cut_ft = float(
        payload.get("reference_cut_ft", params.get("reference_cut_ft", 4.0)) or 4.0
    )
    tile_px = int(payload.get("tile_px", params.get("tile_px", 512)) or 512)
    overlap_px = int(payload.get("overlap_px", params.get("overlap_px", 48)) or 48)
    min_length_ft = float(payload.get("min_length_ft", params.get("min_length_ft", 2.5)) or 2.5)
    gap_tol_ft = float(payload.get("gap_tol_ft", params.get("gap_tol_ft", 2.5)) or 2.5)

    if line_averager is not None and hasattr(line_averager, "extract_lines_from_gpu_milestone_pngs"):
        ext_res = line_averager.extract_lines_from_gpu_milestone_pngs(
            gpu_milestones,
            datum=datum,
            mask_rects=mask_rects,
            reference_cut_ft=reference_cut_ft,
            tile_px=tile_px,
            overlap_px=overlap_px,
            min_length_ft=min_length_ft,
            gap_tol_ft=gap_tol_ft
        )
    else:
        ext_res = {"averaged_lines": [], "openings": [], "per_milestone_overlays": {}}

    averaged_lines = ext_res.get("averaged_lines", [])
    openings = ext_res.get("openings", [])
    per_milestone_overlays = ext_res.get("per_milestone_overlays", {})

    preview_lines = []
    if preview_bridge is not None and hasattr(preview_bridge, "slice_averaged_network_at_elevation"):
        preview_lines = preview_bridge.slice_averaged_network_at_elevation(
            averaged_lines,
            openings,
            cut_elev_above_floor_ft=reference_cut_ft,
            datum=datum
        )

    return {
        "status": "success",
        "averaged_lines": averaged_lines,
        "openings": openings,
        "preview_lines": preview_lines,
        "per_milestone_overlays": per_milestone_overlays
    }


# =============================================================================
# CORE DETECTION PIPELINE
# =============================================================================

def detect_bim_elements(payload):
    """
    Main detection pipeline entry point.
    payload:
    {
      "points": [[x, y, z, r, g, b], ...],
      "bounds": [min_x, max_x, min_y, max_y, min_z, max_z],
      "revit_catalog": {"levels": [...], "wall_types": [...], "floor_types": [...], "ceiling_types": [...]},
      "params": {
         "voxel_resolution": 0.20,
         "min_wall_length": 2.0,
         "max_wall_thickness": 2.0,
         "min_confidence": 60.0,
         "vision_mode": "off",
         "vision_model": "llama3.2-vision"
      }
    }
    """
    payload = payload or {}
    params = payload.get("params") or {}
    mode = payload.get("mode") or params.get("mode")
    if mode == "gpu_milestone_lines":
        return run_gpu_milestone_line_extraction(payload)

    points = payload.get("points", [])
    revit_catalog = payload.get("revit_catalog", {})

    voxel_resolution = float(params.get("voxel_resolution", 0.20))
    min_wall_length = float(params.get("min_wall_length", 2.0))
    max_wall_thickness = float(params.get("max_wall_thickness", 2.0))
    min_confidence = float(params.get("min_confidence", 60.0))
    vision_mode = str(params.get("vision_mode", "off"))
    vision_model = str(params.get("vision_model", "llama3.2-vision"))
    excluded_regions = params.get("excluded_regions", [])
    milestone_elevs_ft = params.get("milestone_elevs_ft")

    if not points:
        empty_res = run_2d_slice_averaging_pipeline(payload)
        return {
            "status": "empty",
            "levels": [],
            "walls": [],
            "floors": [],
            "ceilings": [],
            "scan_zones": [],
            "cluster_regions": [],
            "plan_slices": [],
            "closed_loops": [],
            "datum": empty_res.get("datum", {}),
            "slice_manifest": empty_res.get("slice_manifest", {}),
            "averaged_lines": empty_res.get("averaged_lines", []),
            "openings": empty_res.get("openings", []),
            "preview_lines": empty_res.get("preview_lines", []),
            "stats": empty_res.get("stats", {}),
            "summary": {"wall_count": 0, "floor_count": 0, "ceiling_count": 0, "level_count": 0},
            "point_cloud_audit": {
                "total_voxels": 0,
                "inlier_count": 0,
                "noise_count": 0,
                "noise_ratio_pct": 0.0,
                "inlier_sample": [],
                "noise_sample": []
            }
        }

    # Pre-Filter by excluded_regions:
    active_points = []
    masked_noise_points = []
    if excluded_regions:
        for p in points:
            px, py, pz = p[0], p[1], p[2]
            is_excluded = False
            for b in excluded_regions:
                if len(b) >= 6:
                    x0, x1, y0, y1, z0, z1 = b[0], b[1], b[2], b[3], b[4], b[5]
                    if (min(x0, x1) <= px <= max(x0, x1) and
                        min(y0, y1) <= py <= max(y0, y1) and
                        min(z0, z1) <= pz <= max(z0, z1)):
                        is_excluded = True
                        break
            if is_excluded:
                masked_noise_points.append(p)
            else:
                active_points.append(p)
    else:
        active_points = list(points)

    if not active_points:
        def _sample_masked(pts, max_samples=800):
            if len(pts) <= max_samples:
                return [[round(p[0], 3), round(p[1], 3), round(p[2], 3)] for p in pts]
            step = float(len(pts)) / float(max_samples)
            return [[round(pts[int(i * step)][0], 3), round(pts[int(i * step)][1], 3), round(pts[int(i * step)][2], 3)] for i in range(max_samples)]

        noise_sample = _sample_masked(masked_noise_points, 800)
        empty_res = run_2d_slice_averaging_pipeline(payload)
        return {
            "status": "empty",
            "levels": [],
            "walls": [],
            "floors": [],
            "ceilings": [],
            "scan_zones": [],
            "cluster_regions": [],
            "plan_slices": [],
            "closed_loops": [],
            "datum": empty_res.get("datum", {}),
            "slice_manifest": empty_res.get("slice_manifest", {}),
            "averaged_lines": empty_res.get("averaged_lines", []),
            "openings": empty_res.get("openings", []),
            "preview_lines": empty_res.get("preview_lines", []),
            "stats": empty_res.get("stats", {}),
            "summary": {"wall_count": 0, "floor_count": 0, "ceiling_count": 0, "level_count": 0},
            "point_cloud_audit": {
                "total_voxels": len(masked_noise_points),
                "inlier_count": 0,
                "noise_count": len(masked_noise_points),
                "noise_ratio_pct": 100.0 if masked_noise_points else 0.0,
                "inlier_sample": [],
                "noise_sample": noise_sample
            }
        }

    # =========================================================================
    # STAGE A: Voxelization & Normal Estimation
    # =========================================================================
    # Group points into 3D voxel centroids
    v_dict = {}
    for pt in active_points:
        x, y, z = pt[0], pt[1], pt[2]
        r = pt[3] if len(pt) > 3 else 128
        g = pt[4] if len(pt) > 4 else 128
        b = pt[5] if len(pt) > 5 else 128
        ix = int(math.floor(x / voxel_resolution))
        iy = int(math.floor(y / voxel_resolution))
        iz = int(math.floor(z / voxel_resolution))
        key = (ix, iy, iz)
        if key not in v_dict:
            v_dict[key] = [x, y, z, r, g, b, 1]
        else:
            entry = v_dict[key]
            entry[0] += x
            entry[1] += y
            entry[2] += z
            entry[3] += r
            entry[4] += g
            entry[5] += b
            entry[6] += 1

    voxels = []
    for entry in v_dict.values():
        c = float(entry[6])
        voxels.append([entry[0] / c, entry[1] / c, entry[2] / c, int(entry[3] / c), int(entry[4] / c), int(entry[5] / c)])

    if len(voxels) > 25000:
        step = float(len(voxels)) / 25000.0
        voxels = [voxels[int(i * step)] for i in range(25000)]

    # Spatial hash for fast local neighborhood queries
    search_r = max(0.60, 2.5 * voxel_resolution)
    r_sq = search_r * search_r
    inv_cell_sz = 1.0 / search_r
    shash = defaultdict(list)
    v_cells = []
    floor = math.floor
    for v in voxels:
        vx, vy, vz = v[0], v[1], v[2]
        cell = (int(floor(vx * inv_cell_sz)), int(floor(vy * inv_cell_sz)), int(floor(vz * inv_cell_sz)))
        shash[cell].append((vx, vy, vz))
        v_cells.append(cell)

    # Estimate surface normal per voxel (center-first neighbor order + single-pass covariance)
    horizontal_voxels = []  # [[x, y, z, nx, ny, nz], ...]
    vertical_voxels = []    # [[x, y, z, nx, ny, nz], ...]
    shash_get = shash.get
    neighbor_offsets = (
        (0, 0, 0),
        (-1, 0, 0), (1, 0, 0), (0, -1, 0), (0, 1, 0), (0, 0, -1), (0, 0, 1),
        (-1, -1, 0), (-1, 1, 0), (1, -1, 0), (1, 1, 0),
        (-1, 0, -1), (-1, 0, 1), (1, 0, -1), (1, 0, 1),
        (0, -1, -1), (0, -1, 1), (0, 1, -1), (0, 1, 1),
        (-1, -1, -1), (-1, -1, 1), (-1, 1, -1), (-1, 1, 1),
        (1, -1, -1), (1, -1, 1), (1, 1, -1), (1, 1, 1)
    )

    for idx, v in enumerate(voxels):
        vx, vy, vz = v[0], v[1], v[2]
        cx, cy, cz = v_cells[idx]
        cnt = 0
        sx = 0.0; sy = 0.0; sz = 0.0
        sxx = 0.0; syy = 0.0; szz = 0.0
        sxy = 0.0; sxz = 0.0; syz = 0.0

        for dx_o, dy_o, dz_o in neighbor_offsets:
            cell_list = shash_get((cx + dx_o, cy + dy_o, cz + dz_o))
            if cell_list:
                for nx_p, ny_p, nz_p in cell_list:
                    ddx = nx_p - vx
                    ddy = ny_p - vy
                    ddz = nz_p - vz
                    if ddx * ddx + ddy * ddy + ddz * ddz <= r_sq:
                        sx += ddx; sy += ddy; sz += ddz
                        sxx += ddx * ddx; syy += ddy * ddy; szz += ddz * ddz
                        sxy += ddx * ddy; sxz += ddx * ddz; syz += ddy * ddz
                        cnt += 1
                        if cnt >= 18:
                            break
                if cnt >= 18:
                    break

        if cnt >= 4:
            inv_k = 1.0 / float(cnt)
            mx = sx * inv_k
            my = sy * inv_k
            mz = sz * inv_k
            c00 = sxx * inv_k - mx * mx
            c11 = syy * inv_k - my * my
            c22 = szz * inv_k - mz * mz
            c01 = sxy * inv_k - mx * my
            c02 = sxz * inv_k - mx * mz
            c12 = syz * inv_k - my * mz

            nx, ny, nz = _fast_pca_normal_3x3(c00, c11, c22, c01, c02, c12)

            if abs(nz) >= 0.78:
                horizontal_voxels.append([vx, vy, vz, nx, ny, nz])
            elif abs(nz) <= 0.32:
                vertical_voxels.append([vx, vy, vz, nx, ny, nz])

    # =========================================================================
    # STAGE B: 1D Z-Histogram -> Levels, Floor Slabs, and Ceiling Slabs
    # =========================================================================
    interactive_mode = params.get("interactive_target") or params.get("interactive_mode")
    slab_inlier_keys = set()
    wall_inlier_keys = set()

    detected_floors = []
    detected_ceilings = []
    detected_levels = []
    floor_peak_elevations = []
    ceiling_peak_elevations = []

    catalog_levels = revit_catalog.get("levels", [])
    catalog_wall_types = revit_catalog.get("wall_types", [])
    catalog_floor_types = revit_catalog.get("floor_types", [])
    catalog_ceiling_types = revit_catalog.get("ceiling_types", [])

    if horizontal_voxels:
        z_vals = [p[2] for p in horizontal_voxels]
        min_z = min(z_vals)
        max_z = max(z_vals)
        bin_w = 0.15
        num_bins = int(math.ceil((max_z - min_z) / bin_w)) + 1
        bins = [0] * num_bins
        for z in z_vals:
            b = int(round((z - min_z) / bin_w))
            if 0 <= b < num_bins:
                bins[b] += 1

        # 3-tap smoothing: [0.25, 0.5, 0.25]
        smoothed = list(bins)
        for i in range(1, num_bins - 1):
            smoothed[i] = 0.25 * bins[i - 1] + 0.50 * bins[i] + 0.25 * bins[i + 1]

        if interactive_mode == "slab":
            min_support = 4
            min_cluster_size = 4
        else:
            min_support = max(10, int(0.05 * len(horizontal_voxels)))
            min_cluster_size = 8

        peaks = []
        for i in range(num_bins):
            pv = smoothed[i - 1] if i > 0 else 0
            nv = smoothed[i + 1] if i < num_bins - 1 else 0
            if smoothed[i] >= pv and smoothed[i] >= nv and smoothed[i] >= min_support:
                peak_z = min_z + i * bin_w
                peaks.append((peak_z, smoothed[i]))

        # Group voxels within +-0.35 ft of each peak and refine elevation
        peak_clusters = []
        for pz, _ in peaks:
            cluster = [p for p in horizontal_voxels if abs(p[2] - pz) <= 0.35]
            if len(cluster) >= min_cluster_size:
                refined_z = sum(p[2] for p in cluster) / len(cluster)
                peak_clusters.append((refined_z, cluster))

        peak_clusters.sort(key=lambda item: item[0])

        # Floor vs Ceiling classification
        # Lowest dominant peak(s) -> Floor; highest peak >= 6.5 ft above lower peak -> Ceiling
        classified_peaks = []  # (elev, cluster, 'Floor' or 'Ceiling')
        for i, (elev, cl) in enumerate(peak_clusters):
            is_ceiling = False
            # Check if there is a lower peak >= 6.5 ft below this one
            for lower_elev, _ in peak_clusters[:i]:
                if (elev - lower_elev) >= 6.5:
                    is_ceiling = True
                    break
            role = "Ceiling" if is_ceiling else "Floor"
            classified_peaks.append((elev, cl, role))

        # Match levels & construct boundary polygons
        for idx, (elev, cl, role) in enumerate(classified_peaks):
            cl_xy = [(p[0], p[1]) for p in cl]
            hull = convex_hull_2d(cl_xy, min_edge=1.0)
            if len(hull) < 3:
                continue

            # Accepted slab - register inlier voxels
            for p in cl:
                slab_inlier_keys.add((round(p[0], 3), round(p[1], 3), round(p[2], 3)))

            # Close polygon for geometric consumers
            boundary_closed = [
                [round(p[0], 4), round(p[1], 4), round(elev, 4)] for p in hull
            ]
            boundary_closed.append([round(hull[0][0], 4), round(hull[0][1], 4), round(elev, 4)])

            # Level matching
            matched_lvl = None
            for clvl in catalog_levels:
                if abs(clvl.get("elevation", 0.0) - elev) <= 0.50:
                    matched_lvl = clvl
                    break

            if role == "Floor":
                floor_peak_elevations.append(elev)
                matched_ft = None
                if catalog_floor_types:
                    matched_ft = min(catalog_floor_types, key=lambda ft: abs(ft.get("thickness", 0.5) - 0.50))

                lvl_id = matched_lvl["id"] if matched_lvl else None
                if not matched_lvl:
                    lvl_uid = "LVL_F{}".format(len(detected_levels) + 1)
                    detected_levels.append({
                        "uid": lvl_uid,
                        "category": "Levels",
                        "name": "Level at {:.1f}'".format(elev),
                        "elevation_ft": round(elev, 4),
                        "is_existing": False,
                        "matched_level_id": None,
                        "checked": True
                    })
                    lvl_id = lvl_uid

                detected_floors.append({
                    "uid": "FLR_{}".format(len(detected_floors) + 1),
                    "category": "Floors",
                    "detection_type": "FloorSlab",
                    "elevation_ft": round(elev, 4),
                    "boundary": boundary_closed,
                    "matched_type_id": matched_ft["id"] if matched_ft else None,
                    "matched_type_name": matched_ft["name"] if matched_ft else "Default Floor",
                    "matched_level_id": lvl_id,
                    "confidence": 92.0,
                    "checked": True
                })

            else:
                ceiling_peak_elevations.append(elev)
                matched_ct = None
                if catalog_ceiling_types:
                    matched_ct = min(catalog_ceiling_types, key=lambda ct: abs(ct.get("thickness", 0.20) - 0.20))

                lvl_id = matched_lvl["id"] if matched_lvl else None
                if not matched_lvl:
                    lvl_uid = "LVL_C{}".format(len(detected_levels) + 1)
                    detected_levels.append({
                        "uid": lvl_uid,
                        "category": "Levels",
                        "name": "Level at {:.1f}'".format(elev),
                        "elevation_ft": round(elev, 4),
                        "is_existing": False,
                        "matched_level_id": None,
                        "checked": True
                    })
                    lvl_id = lvl_uid

                detected_ceilings.append({
                    "uid": "CLG_{}".format(len(detected_ceilings) + 1),
                    "category": "Ceilings",
                    "detection_type": "CeilingSlab",
                    "elevation_ft": round(elev, 4),
                    "boundary": boundary_closed,
                    "matched_type_id": matched_ct["id"] if matched_ct else None,
                    "matched_type_name": matched_ct["name"] if matched_ct else "Default Ceiling",
                    "matched_level_id": lvl_id,
                    "confidence": 90.0,
                    "checked": True
                })

    # =========================================================================
    # STAGE C: 2D Projection, RANSAC Line Extraction & Paired-Face Wall Solver
    # =========================================================================
    # In v3: Preserve 3D Z coordinates and analyze all vertical voxels so
    # ceiling soffits, stepped walls, and rooftop equipment are fully preserved.
    wall_slice_pts = []
    for p in vertical_voxels:
        hyp = math.hypot(p[3], p[4])
        unx = p[3] / hyp if hyp > 1e-6 else 1.0
        uny = p[4] / hyp if hyp > 1e-6 else 0.0
        wall_slice_pts.append((p[0], p[1], p[2], unx, uny))

    if not wall_slice_pts:
        wall_slice_pts = [(p[0], p[1], p[2], p[3], p[4]) for p in vertical_voxels]

    # Iterative 2D RANSAC Line Extraction
    if interactive_mode == "wall":
        min_wall_length = min(min_wall_length, 1.0)
        ransac_min_inliers = 4
        min_interval_pts = 4
        min_pair_dist = 0.30
    else:
        ransac_min_inliers = 10
        min_interval_pts = 6
        min_pair_dist = 1.0

    pool = list(wall_slice_pts)
    dist_tol = max(0.12, voxel_resolution * 0.75)
    segments = []

    max_passes = 60
    pass_idx = 0
    consecutive_misses = 0

    while len(pool) >= ransac_min_inliers and consecutive_misses < 6 and pass_idx < max_passes:
        pass_idx += 1

        if len(pool) > 1200:
            eval_step = max(1, len(pool) // 1000)
            eval_pool = pool[::eval_step]
        else:
            eval_pool = pool

        if len(eval_pool) < 2:
            break

        best_count = 0
        best_p1 = None
        best_nx = 0.0
        best_ny = 0.0

        valid_trials = 0
        max_raw_pairs = 200

        for _ in range(max_raw_pairs):
            if valid_trials >= 80:
                break
            p1, p2 = random.sample(eval_pool, 2)
            d = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
            if d < min_pair_dist:
                continue
            dx = (p2[0] - p1[0]) / d
            dy = (p2[1] - p1[1]) / d
            nx, ny = -dy, dx

            if abs(p1[3] * nx + p1[4] * ny) < 0.55 or abs(p2[3] * nx + p2[4] * ny) < 0.55:
                continue

            valid_trials += 1

            cnt = 0
            for p in eval_pool:
                dist = abs((p[0] - p1[0]) * nx + (p[1] - p1[1]) * ny)
                if dist <= dist_tol:
                    dot = abs(p[3] * nx + p[4] * ny)
                    if dot >= 0.65:
                        cnt += 1

            if cnt > best_count:
                best_count = cnt
                best_p1 = p1
                best_nx = nx
                best_ny = ny

        if best_p1 is None:
            break

        best_inliers = []
        for p in pool:
            dist = abs((p[0] - best_p1[0]) * best_nx + (p[1] - best_p1[1]) * best_ny)
            if dist <= dist_tol:
                dot = abs(p[3] * best_nx + p[4] * best_ny)
                if dot >= 0.65:
                    best_inliers.append(p)

        if len(best_inliers) < ransac_min_inliers:
            consecutive_misses += 1
            bad_set = set(best_inliers)
            pool = [p for p in pool if p not in bad_set]
            continue

        # Refine line via 2x2 PCA (uses p[0] and p[1])
        (mx, my), (dx, dy), (nx, ny) = pca_line_2d(best_inliers)

        # Snap near-axis lines (within 3.5 degrees of 0 or 90)
        ang = math.atan2(dy, dx)
        if abs(math.sin(ang)) < math.sin(math.radians(3.5)):
            dx, dy = 1.0, 0.0
            nx, ny = 0.0, 1.0
        elif abs(math.cos(ang)) < math.sin(math.radians(3.5)):
            dx, dy = 0.0, 1.0
            nx, ny = -1.0, 0.0

        # Project inliers along line parameter t
        proj = []
        for p in best_inliers:
            t = (p[0] - mx) * dx + (p[1] - my) * dy
            proj.append((t, p))
        proj.sort(key=lambda item: item[0])

        # Split on longitudinal gaps > 1.5 ft
        curr_int = [proj[0]]
        intervals = []
        for item in proj[1:]:
            if item[0] - curr_int[-1][0] > 1.5:
                intervals.append(curr_int)
                curr_int = [item]
            else:
                curr_int.append(item)
        intervals.append(curr_int)

        used_pts = set()
        found_segment_in_pass = False
        for grp in intervals:
            t_min = grp[0][0]
            t_max = grp[-1][0]
            length = t_max - t_min
            if length < min_wall_length or len(grp) < min_interval_pts:
                continue

            # Check if interval has separated Z-layers across the interval
            z_vals = [item[1][2] for item in grp]
            min_z = min(z_vals)
            max_z = max(z_vals)

            z_clusters = []
            if (max_z - min_z) > 1.8:
                bin_sz = 0.40
                z_bin_map = defaultdict(list)
                for item in grp:
                    b_idx = int(math.floor((item[1][2] - min_z) / bin_sz))
                    z_bin_map[b_idx].append(item)

                sorted_bins = sorted(z_bin_map.keys())
                curr_cl = list(z_bin_map[sorted_bins[0]])
                prev_b = sorted_bins[0]

                for b in sorted_bins[1:]:
                    empty_gap = (b - prev_b - 1) * bin_sz
                    if empty_gap >= 1.8:
                        if curr_cl:
                            z_clusters.append(curr_cl)
                        curr_cl = list(z_bin_map[b])
                    else:
                        curr_cl.extend(z_bin_map[b])
                    prev_b = b

                if curr_cl:
                    z_clusters.append(curr_cl)
            else:
                z_clusters = [grp]

            for z_cl in z_clusters:
                if len(z_cl) < min_interval_pts:
                    continue
                cl_u = [item[0] for item in z_cl]
                cl_min_u = min(cl_u)
                cl_max_u = max(cl_u)
                if (cl_max_u - cl_min_u) < max(1.0, min_wall_length * 0.5) and len(z_cl) < min_interval_pts:
                    continue

                col_w = max(0.50, 2.0 * voxel_resolution)
                col_dict = defaultdict(list)
                for item in z_cl:
                    c_idx = int(math.floor((item[0] - cl_min_u) / col_w))
                    col_dict[c_idx].append(item)

                occ_cols = sorted(col_dict.keys())
                if not occ_cols:
                    continue

                raw_z_min = {}
                raw_z_max = {}
                for c in occ_cols:
                    c_pts_z = [it[1][2] for it in col_dict[c]]
                    raw_z_min[c] = min(c_pts_z)
                    raw_z_max[c] = max(c_pts_z)

                # 3-column median smoothing
                col_z_min = {}
                col_z_max = {}
                for idx_c in range(len(occ_cols)):
                    c_prev = occ_cols[max(0, idx_c - 1)]
                    c_curr = occ_cols[idx_c]
                    c_next = occ_cols[min(len(occ_cols) - 1, idx_c + 1)]
                    col_z_min[c_curr] = sorted([raw_z_min[c_prev], raw_z_min[c_curr], raw_z_min[c_next]])[1]
                    col_z_max[c_curr] = sorted([raw_z_max[c_prev], raw_z_max[c_curr], raw_z_max[c_next]])[1]

                # Walk consecutive occupied columns to detect steps
                runs = []
                curr_run = [occ_cols[0]]
                run_z_min = col_z_min[occ_cols[0]]
                run_z_max = col_z_max[occ_cols[0]]

                for idx_c in range(1, len(occ_cols)):
                    c = occ_cols[idx_c]
                    diff_max = abs(col_z_max[c] - run_z_max)
                    diff_min = abs(col_z_min[c] - run_z_min)
                    is_step = False
                    if diff_max >= 1.0 or diff_min >= 1.0:
                        if idx_c + 1 < len(occ_cols):
                            next_c = occ_cols[idx_c + 1]
                            if abs(col_z_max[next_c] - run_z_max) >= 1.0 or abs(col_z_min[next_c] - run_z_min) >= 1.0:
                                is_step = True
                        else:
                            is_step = True

                    if is_step:
                        runs.append(curr_run)
                        curr_run = [c]
                        run_z_min = col_z_min[c]
                        run_z_max = col_z_max[c]
                    else:
                        curr_run.append(c)
                        k_run = float(len(curr_run))
                        run_z_min = (run_z_min * (k_run - 1.0) + col_z_min[c]) / k_run
                        run_z_max = (run_z_max * (k_run - 1.0) + col_z_max[c]) / k_run

                if curr_run:
                    runs.append(curr_run)

                is_multi_stepped = (len(runs) > 1)

                processed_runs = []
                for r in runs:
                    r_pts = []
                    for c in r:
                        r_pts.extend(col_dict[c])
                    if not r_pts:
                        continue
                    u_arr = [it[0] for it in r_pts]
                    u_s = min(u_arr)
                    u_e = max(u_arr)
                    r_len = u_e - u_s
                    if r_len >= max(min_wall_length, 1.0) and len(r_pts) >= min_interval_pts:
                        processed_runs.append({
                            "pts": r_pts,
                            "u_start": u_s,
                            "u_end": u_e,
                            "length": r_len
                        })
                    elif processed_runs:
                        prev = processed_runs[-1]
                        prev_z_avg = sum(it[1][2] for it in prev["pts"]) / len(prev["pts"])
                        curr_z_avg = sum(it[1][2] for it in r_pts) / len(r_pts)
                        if abs(curr_z_avg - prev_z_avg) < 1.0:
                            prev["pts"].extend(r_pts)
                            all_u = [it[0] for it in prev["pts"]]
                            prev["u_start"] = min(all_u)
                            prev["u_end"] = max(all_u)
                            prev["length"] = prev["u_end"] - prev["u_start"]

                for pr in processed_runs:
                    pr_pts = pr["pts"]
                    sx = mx + pr["u_start"] * dx
                    sy = my + pr["u_start"] * dy
                    ex = mx + pr["u_end"] * dx
                    ey = my + pr["u_end"] * dy
                    pr_z = [it[1][2] for it in pr_pts]
                    pr_z_min = min(pr_z)
                    pr_z_max = max(pr_z)
                    pr_h = max(0.5, pr_z_max - pr_z_min)

                    segments.append({
                        "start": (sx, sy),
                        "end": (ex, ey),
                        "dir": (dx, dy),
                        "normal": (nx, ny),
                        "length": pr["length"],
                        "pts_count": len(pr_pts),
                        "z_min": pr_z_min,
                        "z_max": pr_z_max,
                        "height": pr_h,
                        "is_stepped": is_multi_stepped
                    })
                    found_segment_in_pass = True
                    for it in pr_pts:
                        used_pts.add(it[1])
                        pt_v = it[1]
                        wall_inlier_keys.add((round(pt_v[0], 3), round(pt_v[1], 3), round(pt_v[2], 3)))

        if not found_segment_in_pass:
            used_pts.update(best_inliers)
            consecutive_misses += 1
        else:
            consecutive_misses = 0

        pool = [p for p in pool if p not in used_pts]

    # Paired-Face Wall Solver
    used_segments = set()
    candidate_walls = []

    for i in range(len(segments)):
        if i in used_segments:
            continue
        sA = segments[i]
        best_j = None
        best_t = 0.0

        for j in range(i + 1, len(segments)):
            if j in used_segments:
                continue
            sB = segments[j]

            # Parallel check
            dot = sA["dir"][0] * sB["dir"][0] + sA["dir"][1] * sB["dir"][1]
            if abs(dot) < 0.96:
                continue

            # Perpendicular separation between lines
            nx = -sA["dir"][1]
            ny = sA["dir"][0]
            t = abs((sB["start"][0] - sA["start"][0]) * nx + (sB["start"][1] - sA["start"][1]) * ny)
            if not (0.22 <= t <= max_wall_thickness):
                continue

            # Longitudinal overlap along shared axis
            dx, dy = sA["dir"]
            projA = [sA["start"][0] * dx + sA["start"][1] * dy, sA["end"][0] * dx + sA["end"][1] * dy]
            projB = [sB["start"][0] * dx + sB["start"][1] * dy, sB["end"][0] * dx + sB["end"][1] * dy]
            minA, maxA = min(projA), max(projA)
            minB, maxB = min(projB), max(projB)
            overlap = min(maxA, maxB) - max(minA, minB)
            if overlap < 0.30 * min(sA["length"], sB["length"]):
                continue

            # Vertical Z overlap check
            z_ov = min(sA["z_max"], sB["z_max"]) - max(sA["z_min"], sB["z_min"])
            min_h = min(sA["height"], sB["height"])
            if z_ov < 0.35 * min_h:
                continue
            if abs(sA["z_min"] - sB["z_min"]) > 2.5 and z_ov < 0.60 * min_h:
                continue

            best_j = j
            best_t = t
            break

        if best_j is not None:
            used_segments.add(i)
            used_segments.add(best_j)
            sB = segments[best_j]
            dx, dy = sA["dir"]
            nx, ny = -dy, dx

            offA = sA["start"][0] * nx + sA["start"][1] * ny
            offB = sB["start"][0] * nx + sB["start"][1] * ny
            mid_off = (offA + offB) / 2.0

            projA = [sA["start"][0] * dx + sA["start"][1] * dy, sA["end"][0] * dx + sA["end"][1] * dy]
            projB = [sB["start"][0] * dx + sB["start"][1] * dy, sB["end"][0] * dx + sB["end"][1] * dy]
            min_u = min(min(projA), min(projB))
            max_u = max(max(projA), max(projB))

            c_start = (min_u * dx + mid_off * nx, min_u * dy + mid_off * ny)
            c_end = (max_u * dx + mid_off * nx, max_u * dy + mid_off * ny)

            # Match closest WallType
            matched_wt = None
            if catalog_wall_types:
                matched_wt = min(catalog_wall_types, key=lambda wt: abs(wt.get("width", 0.5) - best_t))

            comb_z_min = min(sA["z_min"], sB["z_min"])
            comb_z_max = max(sA["z_max"], sB["z_max"])
            is_stepped = bool(sA.get("is_stepped", False) or sB.get("is_stepped", False))

            candidate_walls.append({
                "start": c_start,
                "end": c_end,
                "dir": (dx, dy),
                "normal": (nx, ny),
                "thickness": round(best_t, 4),
                "length": max_u - min_u,
                "z_min": comb_z_min,
                "z_max": comb_z_max,
                "height": max(0.5, comb_z_max - comb_z_min),
                "is_stepped": is_stepped,
                "detection_type": "Paired-Face",
                "location_line": "WallCenterline",
                "matched_type_id": matched_wt["id"] if matched_wt else None,
                "matched_type_name": matched_wt["name"] if matched_wt else "Generic Wall",
                "confidence": 96.0
            })

    # Single-Face Fallback
    for i in range(len(segments)):
        if i not in used_segments:
            s = segments[i]
            matched_wt = catalog_wall_types[0] if catalog_wall_types else None
            t_def = matched_wt.get("width", 0.50) if matched_wt else 0.50
            candidate_walls.append({
                "start": s["start"],
                "end": s["end"],
                "dir": s["dir"],
                "normal": s["normal"],
                "thickness": round(t_def, 4),
                "length": s["length"],
                "z_min": s["z_min"],
                "z_max": s["z_max"],
                "height": max(0.5, s["z_max"] - s["z_min"]),
                "is_stepped": bool(s.get("is_stepped", False)),
                "detection_type": "Single-Face",
                "location_line": "FinishFaceInterior",
                "matched_type_id": matched_wt["id"] if matched_wt else None,
                "matched_type_name": matched_wt["name"] if matched_wt else "Generic Wall",
                "confidence": 72.0
            })

    # Corner Snapping (Z-Band Aware)
    snap_tol = max(1.20, 1.50 * max_wall_thickness)
    for i in range(len(candidate_walls)):
        for j in range(i + 1, len(candidate_walls)):
            w1 = candidate_walls[i]
            w2 = candidate_walls[j]
            dot = w1["dir"][0] * w2["dir"][0] + w1["dir"][1] * w2["dir"][1]
            if abs(dot) > 0.35:
                continue

            # Only snap corners between walls that overlap vertically and have similar elevations
            z_ov = min(w1["z_max"], w2["z_max"]) - max(w1["z_min"], w2["z_min"])
            if z_ov <= 0.0 or abs(w1["z_min"] - w2["z_min"]) > 2.0 or abs(w1["z_max"] - w2["z_max"]) > 2.0:
                continue

            ix_pt = intersect_lines_2d(w1["start"], w1["dir"], w2["start"], w2["dir"])
            if not ix_pt:
                continue

            d1_s = math.hypot(w1["start"][0] - ix_pt[0], w1["start"][1] - ix_pt[1])
            d1_e = math.hypot(w1["end"][0] - ix_pt[0], w1["end"][1] - ix_pt[1])
            d2_s = math.hypot(w2["start"][0] - ix_pt[0], w2["start"][1] - ix_pt[1])
            d2_e = math.hypot(w2["end"][0] - ix_pt[0], w2["end"][1] - ix_pt[1])

            if min(d1_s, d1_e) <= snap_tol and min(d2_s, d2_e) <= snap_tol:
                if d1_s < d1_e:
                    w1["start"] = ix_pt
                else:
                    w1["end"] = ix_pt
                if d2_s < d2_e:
                    w2["start"] = ix_pt
                else:
                    w2["end"] = ix_pt

    # Story Elevation Reference & Snap
    min_voxel_z = min(v[2] for v in voxels) if voxels else 0.0
    max_voxel_z = max(v[2] for v in voxels) if voxels else (min_voxel_z + 10.0)

    if floor_peak_elevations:
        story_floor_z = min(floor_peak_elevations)
    elif params.get("active_level_elevation") is not None:
        story_floor_z = float(params["active_level_elevation"])
    else:
        matching_levels = [
            lvl.get("elevation", 0.0) for lvl in catalog_levels
            if lvl.get("elevation") is not None
            and lvl.get("elevation", 0.0) <= min_voxel_z + 2.0
            and abs(lvl.get("elevation", 0.0) - min_voxel_z) <= 5.0
        ]
        if matching_levels:
            story_floor_z = min(matching_levels, key=lambda elev: abs(elev - min_voxel_z))
        else:
            story_floor_z = round(min_voxel_z, 3)

    ceil_candidates = [c for c in ceiling_peak_elevations if c >= story_floor_z + 6.0]
    if ceil_candidates:
        story_ceil_z = min(ceil_candidates)
    else:
        story_ceil_z = story_floor_z + 10.0

    story_height = max(6.0, story_ceil_z - story_floor_z)

    # Snap near-story elevations
    for cw in candidate_walls:
        z_min = cw["z_min"]
        z_max = cw["z_max"]
        if abs(z_min - story_floor_z) <= 0.65:
            z_min = story_floor_z
        if abs(z_max - story_ceil_z) <= 0.65:
            z_max = story_ceil_z
        cw["z_min"] = z_min
        cw["z_max"] = z_max
        cw["height"] = max(0.5, z_max - z_min)

    # Connected Components & Wall Sub-Category Classifier
    n_cw = len(candidate_walls)
    adj = defaultdict(list)
    for i in range(n_cw):
        w1 = candidate_walls[i]
        p1_s = w1["start"]
        p1_e = w1["end"]
        for j in range(i + 1, n_cw):
            w2 = candidate_walls[j]
            z_ov = min(w1["z_max"], w2["z_max"]) - max(w1["z_min"], w2["z_min"])
            if z_ov <= 0.0:
                continue
            p2_s = w2["start"]
            p2_e = w2["end"]
            d_min = min(
                math.hypot(p1_s[0] - p2_s[0], p1_s[1] - p2_s[1]),
                math.hypot(p1_s[0] - p2_e[0], p1_s[1] - p2_e[1]),
                math.hypot(p1_e[0] - p2_s[0], p1_e[1] - p2_s[1]),
                math.hypot(p1_e[0] - p2_e[0], p1_e[1] - p2_e[1])
            )
            if d_min <= 1.50:
                adj[i].append(j)
                adj[j].append(i)

    visited = set()
    components = []
    for i in range(n_cw):
        if i not in visited:
            comp = []
            queue = [i]
            visited.add(i)
            while queue:
                curr = queue.pop(0)
                comp.append(curr)
                for neighbor in adj[curr]:
                    if neighbor not in visited:
                        visited.add(neighbor)
                        queue.append(neighbor)
            components.append(comp)

    for comp_indices in components:
        comp_walls = [candidate_walls[idx] for idx in comp_indices]
        all_pts_x = []
        all_pts_y = []
        for w in comp_walls:
            all_pts_x.extend([w["start"][0], w["end"][0]])
            all_pts_y.extend([w["start"][1], w["end"][1]])
        comp_dx = max(all_pts_x) - min(all_pts_x) if all_pts_x else 0.0
        comp_dy = max(all_pts_y) - min(all_pts_y) if all_pts_y else 0.0
        comp_max_h = max(w["height"] for w in comp_walls) if comp_walls else 0.0
        comp_min_z = min(w["z_min"] for w in comp_walls) if comp_walls else 0.0

        is_equip = False
        # 1. Rooftop equipment
        if (comp_min_z >= story_ceil_z - 0.35 and
            max(comp_dx, comp_dy) <= 12.0 and
            comp_max_h <= 7.0):
            is_equip = True
        # 2. Closed/box-like compact cluster
        elif (len(comp_walls) >= 3 and
              max(comp_dx, comp_dy) <= 10.0 and
              min(comp_dx, comp_dy) <= 10.0 and
              comp_max_h <= 0.72 * story_height):
            is_equip = True
        # 3. Isolated tiny fragment
        elif (len(comp_walls) == 1 and
              comp_walls[0]["length"] < max(3.0, min_wall_length * 1.2) and
              comp_max_h < 4.5):
            is_equip = True

        if is_equip:
            for w in comp_walls:
                w["wall_subcategory"] = "Equipment / Clutter Boxes"
        else:
            for w in comp_walls:
                z_min = w["z_min"]
                w_h = w["height"]
                if (z_min - story_floor_z) >= 1.5:
                    w["wall_subcategory"] = "Ceiling Soffits / Bulkheads"
                elif w_h <= 0.72 * story_height or (w.get("is_stepped", False) and w_h < 0.85 * story_height):
                    w["wall_subcategory"] = "Low / Parapet / Stepped Walls"
                else:
                    w["wall_subcategory"] = "Full Walls"

    base_lvl_id = None
    top_lvl_id = None
    for clvl in catalog_levels:
        if abs(clvl.get("elevation", 0.0) - story_floor_z) <= 0.50:
            base_lvl_id = clvl["id"]
        if abs(clvl.get("elevation", 0.0) - story_ceil_z) <= 0.50:
            top_lvl_id = clvl["id"]

    # Collinear Continuous Wall Merging (v6)
    if params.get("use_slice_intent", True):
        merged = True
        while merged:
            merged = False
            n = len(candidate_walls)
            for i in range(n):
                for j in range(i + 1, n):
                    w1 = candidate_walls[i]
                    w2 = candidate_walls[j]
                    if w1.get("wall_subcategory") != w2.get("wall_subcategory"):
                        continue
                    if abs(w1["z_min"] - w2["z_min"]) > 1.2 or abs(w1["z_max"] - w2["z_max"]) > 1.2:
                        continue
                    d1 = w1["dir"]
                    d2 = w2["dir"]
                    dot = d1[0] * d2[0] + d1[1] * d2[1]
                    if abs(dot) < 0.96:
                        continue

                    dx, dy = d1[0], d1[1]
                    nx, ny = -dy, dx

                    w1_perp = w1["start"][0] * nx + w1["start"][1] * ny
                    w2_perp = w2["start"][0] * nx + w2["start"][1] * ny
                    if abs(w1_perp - w2_perp) > 0.45:
                        continue

                    u1_a = w1["start"][0] * dx + w1["start"][1] * dy
                    u1_b = w1["end"][0] * dx + w1["end"][1] * dy
                    min_u1, max_u1 = min(u1_a, u1_b), max(u1_a, u1_b)

                    u2_a = w2["start"][0] * dx + w2["start"][1] * dy
                    u2_b = w2["end"][0] * dx + w2["end"][1] * dy
                    min_u2, max_u2 = min(u2_a, u2_b), max(u2_a, u2_b)

                    if max_u1 < min_u2:
                        gap = min_u2 - max_u1
                    elif max_u2 < min_u1:
                        gap = min_u1 - max_u2
                    else:
                        gap = 0.0

                    if gap > 2.5:
                        continue

                    min_u = min(min_u1, min_u2)
                    max_u = max(max_u1, max_u2)
                    l1 = max(0.1, max_u1 - min_u1)
                    l2 = max(0.1, max_u2 - min_u2)
                    w_comb = (w1_perp * l1 + w2_perp * l2) / (l1 + l2)

                    new_start = (min_u * dx + w_comb * nx, min_u * dy + w_comb * ny)
                    new_end = (max_u * dx + w_comb * nx, max_u * dy + w_comb * ny)
                    new_len = max_u - min_u
                    z_min = min(w1["z_min"], w2["z_min"])
                    z_max = max(w1["z_max"], w2["z_max"])

                    w1["start"] = new_start
                    w1["end"] = new_end
                    w1["length"] = new_len
                    w1["z_min"] = z_min
                    w1["z_max"] = z_max
                    w1["height"] = max(0.5, z_max - z_min)
                    w1["thickness"] = max(w1["thickness"], w2["thickness"])
                    w1["confidence"] = max(w1["confidence"], w2["confidence"])
                    w1["is_stepped"] = bool(w1.get("is_stepped", False) or w2.get("is_stepped", False))
                    if w2.get("detection_type") == "Paired-Face":
                        w1["detection_type"] = "Paired-Face"

                    candidate_walls.pop(j)
                    merged = True
                    break
                if merged:
                    break

    detected_walls = []
    for idx, cw in enumerate(candidate_walls):
        sx, sy = cw["start"]
        ex, ey = cw["end"]
        length = math.hypot(ex - sx, ey - sy)
        if length < 0.50:
            continue

        z_min = cw["z_min"]
        z_max = cw["z_max"]
        height = round(max(0.5, z_max - z_min), 4)
        subcat = cw.get("wall_subcategory", "Full Walls")

        matched_top = (top_lvl_id if (subcat == "Full Walls" and abs(z_max - story_ceil_z) <= 0.65) else None)
        is_chk = False if subcat == "Equipment / Clutter Boxes" else (cw["confidence"] >= min_confidence)

        detected_walls.append({
            "uid": "WALL_{}".format(len(detected_walls) + 1),
            "category": "Walls",
            "wall_subcategory": subcat,
            "detection_type": cw["detection_type"],
            "start_point": [round(sx, 4), round(sy, 4), round(z_min, 4)],
            "end_point": [round(ex, 4), round(ey, 4), round(z_min, 4)],
            "thickness_ft": cw["thickness"],
            "base_elevation_ft": round(z_min, 4),
            "top_elevation_ft": round(z_max, 4),
            "base_offset_ft": round(z_min - story_floor_z, 4),
            "height_ft": height,
            "length_ft": round(length, 4),
            "is_stepped": bool(cw.get("is_stepped", False)),
            "location_line": cw["location_line"],
            "matched_type_id": cw["matched_type_id"],
            "matched_type_name": cw["matched_type_name"],
            "matched_base_level_id": base_lvl_id,
            "matched_top_level_id": matched_top,
            "confidence": cw["confidence"],
            "checked": is_chk
        })

    # Macro-Zone Discovery (Up to 8 scan_zones)
    b_in = payload.get("bounds")
    if b_in and len(b_in) >= 6:
        pc_min_x, pc_max_x, pc_min_y, pc_max_y, pc_min_z, pc_max_z = b_in[:6]
    elif points:
        pc_min_x = min(p[0] for p in points)
        pc_max_x = max(p[0] for p in points)
        pc_min_y = min(p[1] for p in points)
        pc_max_y = max(p[1] for p in points)
        pc_min_z = min(p[2] for p in points)
        pc_max_z = max(p[2] for p in points)
    else:
        pc_min_x, pc_max_x = -20.0, 20.0
        pc_min_y, pc_max_y = -20.0, 20.0
        pc_min_z, pc_max_z = 0.0, 10.0

    scan_zones = []
    # 1. Full Scanned Volume
    scan_zones.append({
        "zone_id": "ZONE_1",
        "name": "Full Scanned Volume",
        "bounds": [round(pc_min_x, 2), round(pc_max_x, 2), round(pc_min_y, 2), round(pc_max_y, 2), round(pc_min_z, 2), round(pc_max_z, 2)],
        "display_text": "Full Scanned Volume (Z: {:+.1f}' to {:+.1f}')".format(round(pc_min_z, 1), round(pc_max_z, 1))
    })

    # 2. Core Wall Band (Mid-Story)
    z_core_low = round(story_floor_z + 1.0, 2)
    z_core_high = round(max(story_floor_z + 3.0, story_ceil_z - 1.5), 2)
    scan_zones.append({
        "zone_id": "ZONE_2",
        "name": "Core Wall Band (Mid-Story)",
        "bounds": [round(pc_min_x, 2), round(pc_max_x, 2), round(pc_min_y, 2), round(pc_max_y, 2), z_core_low, z_core_high],
        "display_text": "Core Wall Band (Mid-Story) (Z: {:+.1f}' to {:+.1f}')".format(z_core_low, z_core_high)
    })

    # 3. Low Wall & Floor Band
    z_low_floor = round(story_floor_z - 0.5, 2)
    z_high_floor = round(story_floor_z + 4.5, 2)
    scan_zones.append({
        "zone_id": "ZONE_3",
        "name": "Low Wall & Floor Band",
        "bounds": [round(pc_min_x, 2), round(pc_max_x, 2), round(pc_min_y, 2), round(pc_max_y, 2), z_low_floor, z_high_floor],
        "display_text": "Low Wall & Floor Band (Z: {:+.1f}' to {:+.1f}')".format(z_low_floor, z_high_floor)
    })

    # 4. Ceiling & Soffit Band
    z_low_ceil = round(story_ceil_z - 2.5, 2)
    z_high_ceil = round(story_ceil_z + 0.8, 2)
    scan_zones.append({
        "zone_id": "ZONE_4",
        "name": "Ceiling & Soffit Band",
        "bounds": [round(pc_min_x, 2), round(pc_max_x, 2), round(pc_min_y, 2), round(pc_max_y, 2), z_low_ceil, z_high_ceil],
        "display_text": "Ceiling & Soffit Band (Z: {:+.1f}' to {:+.1f}')".format(z_low_ceil, z_high_ceil)
    })

    # 5. Roof & Equipment Zone
    if pc_max_z > story_ceil_z + 1.0:
        z_low_roof = round(story_ceil_z + 0.5, 2)
        z_high_roof = round(pc_max_z + 0.5, 2)
        scan_zones.append({
            "zone_id": "ZONE_5",
            "name": "Roof & Equipment Zone",
            "bounds": [round(pc_min_x, 2), round(pc_max_x, 2), round(pc_min_y, 2), round(pc_max_y, 2), z_low_roof, z_high_roof],
            "display_text": "Roof & Equipment Zone (Z: {:+.1f}' to {:+.1f}')".format(z_low_roof, z_high_roof)
        })

    scan_zones = scan_zones[:8]

    # Partition all voxels into inliers vs noise
    inlier_points = []
    noise_points = []
    for v in voxels:
        vx, vy, vz = round(v[0], 3), round(v[1], 3), round(v[2], 3)
        key = (vx, vy, vz)
        if key in wall_inlier_keys:
            inlier_points.append([vx, vy, vz, "wall"])
        elif key in slab_inlier_keys:
            inlier_points.append([vx, vy, vz, "slab"])
        else:
            noise_points.append([vx, vy, vz])

    # Merge masked_noise_points into noise_points so masked points appear as Red noise in audits/viewers
    for mp in masked_noise_points:
        noise_points.append([round(mp[0], 3), round(mp[1], 3), round(mp[2], 3)])

    def _uniform_sample(pt_list, max_samples=800):
        if len(pt_list) <= max_samples:
            return list(pt_list)
        step = float(len(pt_list)) / float(max_samples)
        return [pt_list[int(i * step)] for i in range(max_samples)]

    inlier_sample = _uniform_sample(inlier_points, 800)
    noise_sample = _uniform_sample(noise_points, 800)

    total_vox_count = len(voxels) + len(masked_noise_points)
    audit_data = {
        "total_voxels": total_vox_count,
        "inlier_count": len(inlier_points),
        "noise_count": len(noise_points),
        "noise_ratio_pct": round(100.0 * len(noise_points) / max(1, total_vox_count), 1),
        "inlier_sample": inlier_sample,
        "noise_sample": noise_sample
    }

    # Discover bounded cluster regions (v4)
    cluster_regions = discover_cluster_regions(detected_walls, points, noise_points, max_regions=16)

    # Analyze horizontal 2 ft plan-cut slices & closed loops (v6)
    plan_slices, closed_loops = analyze_horizontal_slices(
        points, vertical_voxels, voxels, params, story_floor_z, story_ceil_z
    )

    # 2D 1-inch slice averaging & preview pipeline (v7)
    slice_payload = dict(payload)
    slice_payload["points"] = active_points
    slice_params = dict(params)
    if milestone_elevs_ft is not None:
        slice_params["milestone_elevs_ft"] = milestone_elevs_ft
    slice_payload["params"] = slice_params
    slice_res = run_2d_slice_averaging_pipeline(slice_payload)

    result = {
        "status": "success",
        "levels": detected_levels,
        "walls": detected_walls,
        "floors": detected_floors,
        "ceilings": detected_ceilings,
        "scan_zones": scan_zones,
        "cluster_regions": cluster_regions,
        "plan_slices": plan_slices,
        "closed_loops": closed_loops,
        "datum": slice_res.get("datum", {}),
        "slice_manifest": slice_res.get("slice_manifest", {}),
        "averaged_lines": slice_res.get("averaged_lines", []),
        "openings": slice_res.get("openings", []),
        "preview_lines": slice_res.get("preview_lines", []),
        "stats": slice_res.get("stats", {}),
        "summary": {
            "wall_count": len(detected_walls),
            "floor_count": len(detected_floors),
            "ceiling_count": len(detected_ceilings),
            "level_count": len(detected_levels)
        },
        "point_cloud_audit": audit_data
    }

    # =========================================================================
    # STAGE D: Vision Advisor Hook
    # =========================================================================
    if vision_mode != "off":
        from . import vision_advisor
        result = vision_advisor.refine_candidates(result, points, params)

    return result


def main():
    parser = argparse.ArgumentParser(description="Scan-to-BIM Geometric Worker Engine")
    parser.add_argument("--input", required=True, help="Path to input JSON payload")
    parser.add_argument("--output", required=True, help="Path to output JSON result")
    args = parser.parse_args()

    with open(args.input, "r") as f:
        payload = json.load(f)

    result = detect_bim_elements(payload)

    with open(args.output, "w") as f:
        json.dump(result, f, indent=2)


if __name__ == "__main__":
    main()
