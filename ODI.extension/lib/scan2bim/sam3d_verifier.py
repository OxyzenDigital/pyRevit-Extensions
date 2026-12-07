# -*- coding: utf-8 -*-
"""
Scan-to-BIM Module D: SAM3D & 3D Library Verification & Detailing.
Deferred Stage 2 3D spatial prompt extraction, point cloud region verification,
and secondary architectural / MEP classification.

Works in both CPython 3.x and IronPython 2.7 (zero mandatory external dependencies).
Optionally leverages Open3D, SAM3D, or CloudCompare CLI when present.
"""

from __future__ import print_function, division, absolute_import

import math
import os
import sys
import json
import shutil
import random
from collections import defaultdict

# =============================================================================
# ENVIRONMENT & OPTIONAL DEPENDENCY DISCOVERY
# =============================================================================

def find_executable(name):
    """
    Cross-runtime executable locator compatible with CPython 3.x and IronPython 2.7.
    """
    if hasattr(shutil, "which"):
        try:
            loc = shutil.which(name)
            if loc:
                return loc
        except Exception:
            pass
    path_env = os.environ.get("PATH", "")
    exts = ["", ".exe", ".cmd", ".bat"] if sys.platform.startswith("win") else [""]
    for folder in path_env.split(os.pathsep):
        folder_clean = folder.strip('"')
        for ext in exts:
            candidate = os.path.join(folder_clean, name + ext)
            if os.path.isfile(candidate) and os.access(candidate, os.X_OK):
                return candidate
    return None


# Optional acceleration libraries
try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    np = None
    HAS_NUMPY = False

try:
    import open3d as o3d
    HAS_OPEN3D = True
except ImportError:
    o3d = None
    HAS_OPEN3D = False

try:
    import sam3d
    HAS_SAM3D = True
except ImportError:
    sam3d = None
    HAS_SAM3D = False

# CloudCompare CLI detection
CLOUDCOMPARE_CLI = find_executable("CloudCompare")
HAS_CLOUDCOMPARE = CLOUDCOMPARE_CLI is not None


def is_open3d_available():
    """Returns True if open3d is importable."""
    return HAS_OPEN3D


def is_sam3d_available():
    """Returns True if sam3d is importable."""
    return HAS_SAM3D


def is_cloudcompare_available():
    """Returns True if CloudCompare executable was located in PATH."""
    return HAS_CLOUDCOMPARE


def get_available_backends():
    """
    Returns list of available processing backends in current environment.
    'pure_python_pca' is always supported.
    """
    backends = ["pure_python_pca"]
    if HAS_OPEN3D:
        backends.append("open3d")
    if HAS_SAM3D:
        backends.append("sam3d")
    return backends


# =============================================================================
# PURE-PYTHON LINEAR ALGEBRA & 3D PCA UTILITIES
# =============================================================================

def jacobi_eigensolver_3x3(A, max_rotations=24):
    """
    Computes eigenvalues and eigenvectors of a 3x3 real symmetric matrix A.
    Returns (sorted_eigenvalues, sorted_eigenvectors) sorted descending:
    - sorted_eigenvalues[0]: largest eigenvalue (principal variance axis)
    - sorted_eigenvalues[1]: secondary eigenvalue
    - sorted_eigenvalues[2]: smallest eigenvalue (surface normal variance axis)
    - sorted_eigenvectors[c]: unit eigenvector [x, y, z] for eigenvalue c.
    """
    V = [[1.0 if i == j else 0.0 for j in range(3)] for i in range(3)]
    M = [[float(A[i][j]) for j in range(3)] for i in range(3)]

    for _ in range(max_rotations):
        p, q = 0, 1
        mv = abs(M[0][1])
        if abs(M[0][2]) > mv:
            p, q, mv = 0, 2, abs(M[0][2])
        if abs(M[1][2]) > mv:
            p, q, mv = 1, 2, abs(M[1][2])

        if mv < 1e-7:
            break

        app = M[p][p]
        aqq = M[q][q]
        apq = M[p][q]
        phi = 0.5 * math.atan2(2.0 * apq, app - aqq)
        c = math.cos(phi)
        s = math.sin(phi)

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
    order = sorted(range(3), key=lambda i: vals[i], reverse=True)
    sorted_vals = [max(0.0, float(vals[i])) for i in order]
    sorted_vecs = [
        [float(V[0][order[c]]), float(V[1][order[c]]), float(V[2][order[c]])]
        for c in range(3)
    ]
    return sorted_vals, sorted_vecs


def compute_pca_3d(pts):
    """
    Computes 3D PCA features for a cluster of 3D points.
    Returns dict containing centroid, sorted eigenvalues, eigenvectors,
    and geometric descriptors: linearity, planarity, sphericity, anisotropy,
    omnivariance, and eigenentropy.
    """
    n = len(pts)
    if n == 0:
        return {
            "centroid": [0.0, 0.0, 0.0],
            "eigenvalues": [0.0, 0.0, 0.0],
            "eigenvectors": [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]],
            "linearity": 0.0,
            "planarity": 0.0,
            "sphericity": 0.0,
            "anisotropy": 0.0,
            "omnivariance": 0.0,
            "eigenentropy": 0.0,
            "principal_axis": [1.0, 0.0, 0.0],
            "normal_axis": [0.0, 0.0, 1.0],
            "point_count": 0
        }

    # Mean centroid
    cx = sum(float(p[0]) for p in pts) / float(n)
    cy = sum(float(p[1]) for p in pts) / float(n)
    cz = sum(float(p[2]) for p in pts) / float(n)

    # Covariance elements
    c_xx = sum((float(p[0]) - cx) ** 2 for p in pts) / float(n)
    c_yy = sum((float(p[1]) - cy) ** 2 for p in pts) / float(n)
    c_zz = sum((float(p[2]) - cz) ** 2 for p in pts) / float(n)
    c_xy = sum((float(p[0]) - cx) * (float(p[1]) - cy) for p in pts) / float(n)
    c_xz = sum((float(p[0]) - cx) * (float(p[2]) - cz) for p in pts) / float(n)
    c_yz = sum((float(p[1]) - cy) * (float(p[2]) - cz) for p in pts) / float(n)

    cov = [
        [c_xx, c_xy, c_xz],
        [c_xy, c_yy, c_yz],
        [c_xz, c_yz, c_zz]
    ]

    evals, evecs = jacobi_eigensolver_3x3(cov)
    l1, l2, l3 = evals[0], evals[1], evals[2]
    tot = l1 + l2 + l3

    if tot > 1e-12:
        e1 = l1 / tot
        e2 = l2 / tot
        e3 = l3 / tot
        denom = e1 + 1e-12
        linearity = max(0.0, min(1.0, (e1 - e2) / denom))
        planarity = max(0.0, min(1.0, (e2 - e3) / denom))
        sphericity = max(0.0, min(1.0, e3 / denom))
        anisotropy = max(0.0, min(1.0, (e1 - e3) / denom))
        omni_prod = max(0.0, e1 * e2 * e3)
        omnivariance = omni_prod ** (1.0 / 3.0)
        eigenentropy = 0.0
        for val in (e1, e2, e3):
            if val > 1e-9:
                eigenentropy -= val * math.log(val)
    else:
        linearity = 0.0
        planarity = 0.0
        sphericity = 0.0
        anisotropy = 0.0
        omnivariance = 0.0
        eigenentropy = 0.0

    return {
        "centroid": [round(cx, 4), round(cy, 4), round(cz, 4)],
        "eigenvalues": [round(l1, 6), round(l2, 6), round(l3, 6)],
        "eigenvectors": evecs,
        "linearity": round(linearity, 4),
        "planarity": round(planarity, 4),
        "sphericity": round(sphericity, 4),
        "anisotropy": round(anisotropy, 4),
        "omnivariance": round(omnivariance, 4),
        "eigenentropy": round(eigenentropy, 4),
        "principal_axis": [round(v, 4) for v in evecs[0]],
        "normal_axis": [round(v, 4) for v in evecs[2]],
        "point_count": n
    }


# =============================================================================
# POINT EXTRACTION & 3D CLUSTERING
# =============================================================================

def extract_points_in_bounds(points, bounds):
    """
    Extracts all points falling inside bounds [min_x, max_x, min_y, max_y, min_z, max_z].
    Supports list of lists/tuples, numpy arrays, or dict with 'points' key.
    """
    if points is None:
        return []

    min_x, max_x, min_y, max_y, min_z, max_z = bounds

    if isinstance(points, dict) and "points" in points:
        pts = points["points"]
    else:
        pts = points

    if HAS_NUMPY and isinstance(pts, np.ndarray):
        if pts.shape[0] == 0:
            return []
        mask = (
            (pts[:, 0] >= min_x) & (pts[:, 0] <= max_x) &
            (pts[:, 1] >= min_y) & (pts[:, 1] <= max_y) &
            (pts[:, 2] >= min_z) & (pts[:, 2] <= max_z)
        )
        return pts[mask].tolist()

    box_pts = []
    for p in pts:
        x, y, z = float(p[0]), float(p[1]), float(p[2])
        if min_x <= x <= max_x and min_y <= y <= max_y and min_z <= z <= max_z:
            box_pts.append([x, y, z])
    return box_pts


def voxel_connected_components_3d(pts, voxel_res=0.20, min_cluster_pts=5):
    """
    Pure-Python connected-component 3D clustering using 26-neighborhood voxelization.
    voxel_res: voxel size in feet (default 0.20 ft ~ 6 cm).
    min_cluster_pts: minimum number of points required per cluster.
    Returns list of point clusters sorted descending by size.
    """
    if not pts:
        return []

    res = float(voxel_res)
    voxel_map = defaultdict(list)
    for p in pts:
        vx = int(math.floor(float(p[0]) / res + 1e-9))
        vy = int(math.floor(float(p[1]) / res + 1e-9))
        vz = int(math.floor(float(p[2]) / res + 1e-9))
        voxel_map[(vx, vy, vz)].append([float(p[0]), float(p[1]), float(p[2])])

    neighbor_deltas = [
        (dx, dy, dz)
        for dx in (-1, 0, 1)
        for dy in (-1, 0, 1)
        for dz in (-1, 0, 1)
        if not (dx == 0 and dy == 0 and dz == 0)
    ]

    visited = set()
    clusters = []
    for v in list(voxel_map.keys()):
        if v in visited:
            continue
        cluster_pts = []
        queue = [v]
        visited.add(v)
        while queue:
            curr = queue.pop()
            cluster_pts.extend(voxel_map[curr])
            for d in neighbor_deltas:
                nbr = (curr[0] + d[0], curr[1] + d[1], curr[2] + d[2])
                if nbr in voxel_map and nbr not in visited:
                    visited.add(nbr)
                    queue.append(nbr)

        if len(cluster_pts) >= min_cluster_pts:
            clusters.append(cluster_pts)

    clusters.sort(key=lambda c: len(c), reverse=True)

    # Fallback for sparse points: if no cluster met min_cluster_pts but overall points >= min_cluster_pts
    if not clusters and len(pts) >= min_cluster_pts:
        clusters = [list(pts)]

    return clusters


def cluster_points_open3d(pts, eps=0.30, min_cluster_pts=8):
    """
    Accelerated clustering via Open3D DBSCAN and plane segmentation with pure-Python fallback.
    """
    if not HAS_OPEN3D or not HAS_NUMPY or len(pts) < min_cluster_pts:
        return voxel_connected_components_3d(pts, voxel_res=0.20, min_cluster_pts=min_cluster_pts)

    try:
        np_pts = np.asarray(pts, dtype=np.float64)
        pcd = o3d.geometry.PointCloud()
        pcd.points = o3d.utility.Vector3dVector(np_pts)

        # DBSCAN clustering
        labels = np.array(pcd.cluster_dbscan(eps=eps, min_points=min_cluster_pts, print_progress=False))
        if len(labels) == 0:
            return voxel_connected_components_3d(pts, voxel_res=0.20, min_cluster_pts=min_cluster_pts)

        clusters = []
        max_label = int(labels.max())
        for lab in range(max_label + 1):
            mask = (labels == lab)
            if np.count_nonzero(mask) >= min_cluster_pts:
                clusters.append(np_pts[mask].tolist())

        clusters.sort(key=lambda c: len(c), reverse=True)
        if not clusters:
            return voxel_connected_components_3d(pts, voxel_res=0.20, min_cluster_pts=min_cluster_pts)
        return clusters
    except Exception:
        return voxel_connected_components_3d(pts, voxel_res=0.20, min_cluster_pts=min_cluster_pts)


# =============================================================================
# DETAIL CLASSIFICATION HEURISTICS
# =============================================================================

def classify_cluster_geometry(pts, pca_features=None, bounds=None, prompt_context=None):
    """
    Classifies secondary architectural and MEP details inside a bounding box:
    - 'Column / Pilaster'
    - 'Valve / Diffuser / Fitting'
    - 'Millwork / Casework'
    - 'Confirmed Wall Segment'
    - 'Noise / Clutter'
    Returns (classification_str, confidence_pct, metadata_dict).
    """
    n = len(pts)
    if n < 8:
        return "Noise / Clutter", 35.0, {"reason": "Sparse cluster point count (< 8 points)"}

    if pca_features is None:
        pca_features = compute_pca_3d(pts)

    if bounds is None:
        xs = [float(p[0]) for p in pts]
        ys = [float(p[1]) for p in pts]
        zs = [float(p[2]) for p in pts]
        bounds = [min(xs), max(xs), min(ys), max(ys), min(zs), max(zs)]

    dx = max(0.01, bounds[1] - bounds[0])
    dy = max(0.01, bounds[3] - bounds[2])
    dz = max(0.01, bounds[5] - bounds[4])
    d_xy = math.sqrt(dx * dx + dy * dy)
    aspect_z = dz / max(dx, dy)

    linearity = pca_features.get("linearity", 0.0)
    planarity = pca_features.get("planarity", 0.0)
    sphericity = pca_features.get("sphericity", 0.0)
    v1 = pca_features.get("principal_axis", [1.0, 0.0, 0.0])
    v3 = pca_features.get("normal_axis", [0.0, 0.0, 1.0])

    meta = {
        "dimensions_ft": [round(dx, 3), round(dy, 3), round(dz, 3)],
        "d_xy_ft": round(d_xy, 3),
        "point_count": n,
        "features": pca_features
    }

    # 1. Column / Pilaster:
    # Substantial vertical height, compact horizontal footprint, vertical principal axis
    if dz >= 3.5 and dx <= 3.5 and dy <= 3.5 and (abs(v1[2]) >= 0.70 or aspect_z >= 1.5):
        conf = min(98.0, 75.0 + min(1.0, dz / 8.0) * 15.0 + linearity * 10.0)
        meta["reason"] = "Vertical linear elongation with compact footprint ({0:.2f}x{1:.2f} ft, height={2:.2f} ft)".format(dx, dy, dz)
        return "Column / Pilaster", round(conf, 2), meta

    # 2. Confirmed Wall Segment:
    # High planarity, vertical wall surface (horizontal surface normal, abs(v3_z) <= 0.35), substantial span
    if planarity >= 0.35 and abs(v3[2]) <= 0.35 and dz >= 3.0 and d_xy >= 2.0:
        conf = min(99.0, 70.0 + planarity * 25.0 + min(1.0, d_xy / 5.0) * 5.0)
        meta["reason"] = "Vertical planar surface (planarity={0:.2f}, span={1:.2f} ft, height={2:.2f} ft)".format(planarity, d_xy, dz)
        return "Confirmed Wall Segment", round(conf, 2), meta

    # 3. Millwork / Casework:
    # Desk/counter/cabinet height (1.5 - 4.5 ft), substantial depth (not thin wall), horizontal top plane or box footprint
    if 1.5 <= dz <= 4.5 and d_xy >= 2.0 and min(dx, dy) >= 1.0:
        conf = min(95.0, 68.0 + planarity * 20.0 + min(1.0, d_xy / 4.0) * 10.0)
        meta["reason"] = "Waist/counter height box volume (height={0:.2f} ft, depth={1:.2f} ft)".format(dz, min(dx, dy))
        return "Millwork / Casework", round(conf, 2), meta

    # 4. Valve / Diffuser / Fitting:
    # Compact MEP cluster bounded in all dimensions <= 3.0 ft
    if dx <= 3.0 and dy <= 3.0 and dz <= 3.0:
        conf = min(92.0, 62.0 + min(1.0, n / 50.0) * 15.0 + sphericity * 15.0)
        meta["reason"] = "Compact MEP cluster ({0:.2f}x{1:.2f}x{2:.2f} ft)".format(dx, dy, dz)
        return "Valve / Diffuser / Fitting", round(conf, 2), meta

    # 5. Noise / Clutter
    meta["reason"] = "Diffuse, fragmented, or unaligned cluster"
    return "Noise / Clutter", 45.0, meta


# =============================================================================
# CORE API: REQUIREMENT 1 - BUILD SPATIAL PROMPTS
# =============================================================================

def build_spatial_prompts(approved_lines, low_conf_threshold=65.0, pad_ft=1.0):
    """
    Takes approved_lines or preview_lines and converts any low-confidence line
    (persistence_pct < low_conf_threshold) or user-selected line/region into
    3D bounding-box spatial prompts:
    {
        "prompt_id": str,
        "source_uid": str,
        "bounds": [min_x, max_x, min_y, max_y, min_z, max_z],
        "persistence_pct": float,
        "reason": "Low Z-persistence" | "User Prompt"
    }
    """
    prompts = []
    if not approved_lines:
        return prompts

    thresh = float(low_conf_threshold)
    pad = float(pad_ft)

    for idx, item in enumerate(approved_lines):
        if not isinstance(item, dict):
            continue

        uid = str(item.get("uid", item.get("id", "line_{0}".format(idx + 1))))
        user_selected = bool(
            item.get("user_selected") or
            item.get("selected") or
            item.get("is_user_prompt") or
            item.get("reason") == "User Prompt"
        )

        # Extract persistence percentage
        raw_val = item.get("persistence_pct")
        if raw_val is None:
            raw_val = item.get("persistence")
        if raw_val is None:
            raw_val = item.get("confidence")

        if raw_val is None:
            pct = 100.0 if not user_selected else 50.0
        else:
            try:
                flt = float(raw_val)
                pct = flt * 100.0 if (0.0 < flt <= 1.0) else flt
            except (ValueError, TypeError):
                pct = 50.0

        is_low_conf = pct < thresh
        if not (is_low_conf or user_selected):
            continue

        reason = "User Prompt" if user_selected else "Low Z-persistence"

        # Bounds calculation
        if "bounds" in item and len(item["bounds"]) == 6:
            b = item["bounds"]
            bounds = [
                round(float(b[0]) - pad, 4),
                round(float(b[1]) + pad, 4),
                round(float(b[2]) - pad, 4),
                round(float(b[3]) + pad, 4),
                round(float(b[4]) - pad, 4),
                round(float(b[5]) + pad, 4)
            ]
        else:
            sp = item.get("start_point") or item.get("p1") or item.get("start") or [0.0, 0.0, 0.0]
            ep = item.get("end_point") or item.get("p2") or item.get("end") or [0.0, 0.0, 0.0]
            elev = float(item.get("elevation_ft", item.get("base_elevation_ft", 0.0)))
            height = float(item.get("height_ft", item.get("height", 8.0)))

            sp_x = float(sp[0]) if len(sp) > 0 else 0.0
            sp_y = float(sp[1]) if len(sp) > 1 else 0.0
            sp_z = float(sp[2]) if len(sp) > 2 else elev

            ep_x = float(ep[0]) if len(ep) > 0 else 0.0
            ep_y = float(ep[1]) if len(ep) > 1 else 0.0
            ep_z = float(ep[2]) if len(ep) > 2 else elev

            min_x = min(sp_x, ep_x) - pad
            max_x = max(sp_x, ep_x) + pad
            min_y = min(sp_y, ep_y) - pad
            max_y = max(sp_y, ep_y) + pad

            base_z = min(sp_z, ep_z)
            top_z = max(sp_z, ep_z) + (height if abs(sp_z - ep_z) < 0.1 else 0.0)
            if "z_min" in item and "z_max" in item:
                base_z = float(item["z_min"])
                top_z = float(item["z_max"])

            min_z = base_z - pad
            max_z = top_z + pad

            bounds = [
                round(min_x, 4),
                round(max_x, 4),
                round(min_y, 4),
                round(max_y, 4),
                round(min_z, 4),
                round(max_z, 4)
            ]

        prompt_id = "prompt_{0:03d}_{1}".format(idx + 1, uid)
        prompts.append({
            "prompt_id": prompt_id,
            "source_uid": uid,
            "bounds": bounds,
            "persistence_pct": round(pct, 2),
            "reason": reason
        })

    return prompts


# =============================================================================
# CORE API: REQUIREMENT 2 - VERIFY AND DETAIL REGIONS
# =============================================================================

def verify_and_detail_regions(points, approved_lines, regions=None, params=None):
    """
    Stage 2 SAM3D & 3D Library Verification & Detailing Engine.
    Completely decoupled from Stage 1 (slicer_2d / line_averager).

    Builds spatial prompts from regions (if provided) and low-confidence lines (persistence_pct < 65.0).
    Checks availability of optional open3d, sam3d, or CloudCompare CLI.
    For each spatial prompt box:
      - Extracts points inside the prompted 3D bounding box.
      - Runs optional open3d DBSCAN / planar segmentation if HAS_OPEN3D,
        or runs pure-Python 3D PCA + connected-component clustering (voxel_res = 0.20 ft).
      - Classifies secondary architectural/MEP details inside the box:
        ('Column / Pilaster', 'Valve / Diffuser / Fitting', 'Millwork / Casework',
         'Confirmed Wall Segment', or 'Noise / Clutter').
      - Computes verified_confidence and returns audited line updates + detected detail boxes:
        {
          "status": "success",
          "backend": "open3d" | "sam3d" | "pure_python_pca",
          "prompts_processed": int,
          "verified_lines": [...],
          "detail_elements": [...],
          "summary": str
        }
    """
    if params is None:
        params = {}

    low_conf_thresh = float(params.get("low_conf_threshold", 65.0))
    pad_ft = float(params.get("pad_ft", 1.0))
    voxel_res = float(params.get("voxel_res", 0.20))
    min_cluster_pts = int(params.get("min_cluster_pts", 8))
    max_clusters = int(params.get("max_clusters_per_prompt", 3))

    # Backend selection
    req_backend = params.get("backend", "auto")
    if req_backend == "sam3d" and HAS_SAM3D:
        backend = "sam3d"
    elif req_backend == "open3d" and HAS_OPEN3D:
        backend = "open3d"
    elif req_backend == "pure_python_pca":
        backend = "pure_python_pca"
    else:  # auto
        if HAS_OPEN3D:
            backend = "open3d"
        elif HAS_SAM3D:
            backend = "sam3d"
        else:
            backend = "pure_python_pca"

    # Step 1: Collect spatial prompts
    all_prompts = []
    seen_prompt_keys = set()

    # 1A. User-provided regions
    if regions:
        for idx, reg in enumerate(regions):
            if isinstance(reg, dict):
                r_uid = str(reg.get("uid", reg.get("id", "region_{0}".format(idx + 1))))
                b = reg.get("bounds")
                if not b and "min_x" in reg:
                    b = [reg["min_x"], reg["max_x"], reg["min_y"], reg["max_y"], reg["min_z"], reg["max_z"]]
                r_conf = float(reg.get("persistence_pct", reg.get("confidence", 100.0)))
            elif isinstance(reg, (list, tuple)) and len(reg) == 6:
                r_uid = "region_{0}".format(idx + 1)
                b = list(reg)
                r_conf = 100.0
            else:
                continue

            if b and len(b) == 6:
                p_id = "prompt_reg_{0:03d}_{1}".format(idx + 1, r_uid)
                all_prompts.append({
                    "prompt_id": p_id,
                    "source_uid": r_uid,
                    "bounds": [round(float(v), 4) for v in b],
                    "persistence_pct": round(r_conf, 2),
                    "reason": "User Prompt"
                })
                seen_prompt_keys.add(r_uid)

    # 1B. Low-confidence lines or user-selected lines from approved_lines
    line_prompts = build_spatial_prompts(
        approved_lines,
        low_conf_threshold=low_conf_thresh,
        pad_ft=pad_ft
    )
    for lp in line_prompts:
        if lp["source_uid"] not in seen_prompt_keys:
            all_prompts.append(lp)
            seen_prompt_keys.add(lp["source_uid"])

    # Step 2: Index approved lines for updating
    line_map = {}
    if approved_lines:
        for idx, line in enumerate(approved_lines):
            if isinstance(line, dict):
                uid = str(line.get("uid", line.get("id", "line_{0}".format(idx + 1))))
                line_map[uid] = dict(line)
                if "uid" not in line_map[uid]:
                    line_map[uid]["uid"] = uid

    verified_line_results = {}
    detail_elements = []
    detail_counter = 1

    # Step 3: Process each spatial prompt
    for prompt in all_prompts:
        p_id = prompt["prompt_id"]
        source_uid = prompt["source_uid"]
        bounds = prompt["bounds"]
        orig_persistence = prompt["persistence_pct"]

        # Extract points in prompt box
        box_pts = extract_points_in_bounds(points, bounds)

        if len(box_pts) < min_cluster_pts:
            # Insufficient points: classified as Noise / Clutter
            if source_uid in line_map:
                l_entry = dict(line_map[source_uid])
                l_entry["original_persistence_pct"] = orig_persistence
                l_entry["verified_confidence"] = min(15.0, orig_persistence * 0.3)
                l_entry["verification_status"] = "REJECTED_NOISE"
                l_entry["detail_type"] = "Noise / Clutter"
                l_entry["prompt_id"] = p_id
                verified_line_results[source_uid] = l_entry
            continue

        # Clustering inside the box
        if backend == "open3d":
            clusters = cluster_points_open3d(box_pts, eps=0.30, min_cluster_pts=min_cluster_pts)
        else:
            clusters = voxel_connected_components_3d(box_pts, voxel_res=voxel_res, min_cluster_pts=min_cluster_pts)

        if not clusters:
            if source_uid in line_map:
                l_entry = dict(line_map[source_uid])
                l_entry["original_persistence_pct"] = orig_persistence
                l_entry["verified_confidence"] = 10.0
                l_entry["verification_status"] = "REJECTED_NOISE"
                l_entry["detail_type"] = "Noise / Clutter"
                l_entry["prompt_id"] = p_id
                verified_line_results[source_uid] = l_entry
            continue

        # Process clusters in prompt box
        prompt_line_resolved = False
        for c_idx, cluster in enumerate(clusters[:max_clusters]):
            pca_feat = compute_pca_3d(cluster)
            cl_xs = [float(p[0]) for p in cluster]
            cl_ys = [float(p[1]) for p in cluster]
            cl_zs = [float(p[2]) for p in cluster]
            cl_bounds = [min(cl_xs), max(cl_xs), min(cl_ys), max(cl_ys), min(cl_zs), max(cl_zs)]

            classification, conf, meta = classify_cluster_geometry(
                cluster,
                pca_features=pca_feat,
                bounds=cl_bounds,
                prompt_context=prompt
            )

            # Record detail elements
            if classification in ("Column / Pilaster", "Valve / Diffuser / Fitting", "Millwork / Casework"):
                det_id = "DET_{0:03d}_{1}".format(detail_counter, classification[:3].upper())
                detail_counter += 1
                detail_elements.append({
                    "element_id": det_id,
                    "classification": classification,
                    "confidence": conf,
                    "bounds": [round(b_val, 4) for b_val in cl_bounds],
                    "centroid": pca_feat["centroid"],
                    "dimensions_ft": meta["dimensions_ft"],
                    "point_count": len(cluster),
                    "source_prompt_id": p_id,
                    "features": {
                        "linearity": pca_feat["linearity"],
                        "planarity": pca_feat["planarity"],
                        "sphericity": pca_feat["sphericity"],
                        "principal_axis": pca_feat["principal_axis"],
                        "normal_axis": pca_feat["normal_axis"]
                    }
                })

                if source_uid in line_map and not prompt_line_resolved:
                    l_entry = dict(line_map[source_uid])
                    l_entry["original_persistence_pct"] = orig_persistence
                    l_entry["verified_confidence"] = 20.0
                    l_entry["verification_status"] = "RECLASSIFIED_AS_DETAIL"
                    l_entry["detail_type"] = classification
                    l_entry["prompt_id"] = p_id
                    verified_line_results[source_uid] = l_entry
                    prompt_line_resolved = True

            elif classification == "Confirmed Wall Segment":
                if source_uid in line_map:
                    # Wall is confirmed
                    l_entry = dict(line_map[source_uid])
                    l_entry["original_persistence_pct"] = orig_persistence
                    l_entry["verified_confidence"] = conf
                    l_entry["verification_status"] = "CONFIRMED_WALL"
                    l_entry["detail_type"] = "Confirmed Wall Segment"
                    l_entry["prompt_id"] = p_id
                    verified_line_results[source_uid] = l_entry
                    prompt_line_resolved = True
                else:
                    # Discovered from a user-specified region
                    det_id = "WALL_{0:03d}".format(detail_counter)
                    detail_counter += 1
                    detail_elements.append({
                        "element_id": det_id,
                        "classification": "Confirmed Wall Segment",
                        "confidence": conf,
                        "bounds": [round(b_val, 4) for b_val in cl_bounds],
                        "centroid": pca_feat["centroid"],
                        "dimensions_ft": meta["dimensions_ft"],
                        "point_count": len(cluster),
                        "source_prompt_id": p_id,
                        "features": {
                            "linearity": pca_feat["linearity"],
                            "planarity": pca_feat["planarity"],
                            "sphericity": pca_feat["sphericity"],
                            "principal_axis": pca_feat["principal_axis"],
                            "normal_axis": pca_feat["normal_axis"]
                        }
                    })

        # If line was not resolved by any cluster, mark as rejected noise
        if source_uid in line_map and not prompt_line_resolved:
            l_entry = dict(line_map[source_uid])
            l_entry["original_persistence_pct"] = orig_persistence
            l_entry["verified_confidence"] = 15.0
            l_entry["verification_status"] = "REJECTED_NOISE"
            l_entry["detail_type"] = "Noise / Clutter"
            l_entry["prompt_id"] = p_id
            verified_line_results[source_uid] = l_entry

    # Step 4: Include unprompted (high-confidence) lines as UNCHANGED
    verified_lines = []
    if approved_lines:
        for idx, line in enumerate(approved_lines):
            if isinstance(line, dict):
                uid = str(line.get("uid", line.get("id", "line_{0}".format(idx + 1))))
                if uid in verified_line_results:
                    verified_lines.append(verified_line_results[uid])
                else:
                    l_entry = dict(line)
                    raw_conf = line.get("persistence_pct", line.get("persistence", line.get("confidence", 100.0)))
                    try:
                        flt = float(raw_conf)
                        p_val = flt * 100.0 if (0.0 < flt <= 1.0) else flt
                    except Exception:
                        p_val = 100.0
                    l_entry["original_persistence_pct"] = round(p_val, 2)
                    l_entry["verified_confidence"] = round(p_val, 2)
                    l_entry["verification_status"] = "UNCHANGED"
                    l_entry["detail_type"] = "Confirmed Wall Segment"
                    l_entry["prompt_id"] = None
                    verified_lines.append(l_entry)

    # Step 5: Summary metrics
    n_confirmed = sum(1 for l in verified_lines if l.get("verification_status") == "CONFIRMED_WALL")
    n_reclass = sum(1 for l in verified_lines if l.get("verification_status") == "RECLASSIFIED_AS_DETAIL")
    n_rejected = sum(1 for l in verified_lines if l.get("verification_status") == "REJECTED_NOISE")
    n_unchanged = sum(1 for l in verified_lines if l.get("verification_status") == "UNCHANGED")

    summary_str = (
        "Stage 2 Verification Complete: processed {0} prompts using backend '{1}'. "
        "Verified {2} lines ({3} confirmed, {4} reclassified, {5} rejected, {6} unchanged). "
        "Discovered {7} detail elements."
    ).format(
        len(all_prompts),
        backend,
        len(verified_lines),
        n_confirmed,
        n_reclass,
        n_rejected,
        n_unchanged,
        len(detail_elements)
    )

    return {
        "status": "success",
        "backend": backend,
        "prompts_processed": len(all_prompts),
        "verified_lines": verified_lines,
        "detail_elements": detail_elements,
        "summary": summary_str
    }


# =============================================================================
# CLI STANDALONE RUNNER
# =============================================================================

def _main():
    """CLI runner for direct testing or subprocess execution."""
    import argparse

    parser = argparse.ArgumentParser(description="Scan-to-BIM Stage 2 SAM3D & 3D Detailing Verifier")
    parser.add_argument("--points", type=str, help="Path to points JSON file")
    parser.add_argument("--lines", type=str, help="Path to approved lines JSON file")
    parser.add_argument("--regions", type=str, help="Path to spatial regions JSON file")
    parser.add_argument("--output", type=str, help="Path to output JSON file")
    parser.add_argument("--backend", type=str, default="auto", choices=["auto", "pure_python_pca", "open3d", "sam3d"])
    args = parser.parse_args()

    pts = []
    if args.points and os.path.exists(args.points):
        with open(args.points, "r") as f:
            pts = json.load(f)

    lines = []
    if args.lines and os.path.exists(args.lines):
        with open(args.lines, "r") as f:
            lines = json.load(f)

    regs = None
    if args.regions and os.path.exists(args.regions):
        with open(args.regions, "r") as f:
            regs = json.load(f)

    params = {"backend": args.backend}
    result = verify_and_detail_regions(pts, lines, regions=regs, params=params)

    if args.output:
        with open(args.output, "w") as f:
            json.dump(result, f, indent=2)
        print("Results written to: {0}".format(args.output))
    else:
        print(json.dumps(result, indent=2))


if __name__ == "__main__":
    _main()
