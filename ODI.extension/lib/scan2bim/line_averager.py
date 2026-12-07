# -*- coding: utf-8 -*-
"""
Scan-to-BIM 2D PNG Slice & Line-Averaging Engine (Module B).
Extracts 2D wall/duct face line segments from raster slices, pairs dual faces into centerlines,
merges colinear segments across stacked Z-slices using 3D spatial occupancy connectivity,
and classifies wall openings (doors, windows, curtainwalls) via Z-persistence profiling.

Runtime Compatibility:
- CPython 3.x (pure stdlib fallback, zero required third-party dependencies)
- IronPython 2.7 (zero py3-only syntax, os.path only)
- Optional acceleration via numpy and cv2 when available
"""

from __future__ import division, print_function, absolute_import

import math
import os
import sys
import struct
import zlib
import random
from collections import defaultdict

# Optional acceleration packages (fallback to pure Python stdlib when absent)
try:
    import numpy as np
    HAS_NUMPY = True
except Exception:
    HAS_NUMPY = False
    np = None

try:
    import cv2
    HAS_CV2 = True
except Exception:
    HAS_CV2 = False
    cv2 = None


# =============================================================================
# DATA STRUCTURES / COMPATIBILITY HELPERS
# =============================================================================

class OpeningClassificationResult(tuple):
    """
    Dual-access container for opening classification output.
    Supports tuple unpacking: (averaged_lines, openings) = classify_openings(...)
    and dictionary-style lookup: res["averaged_lines"], res["openings"], res.get(...)
    """
    def __new__(cls, averaged_lines, openings):
        return super(OpeningClassificationResult, cls).__new__(cls, (averaged_lines, openings))

    @property
    def averaged_lines(self):
        return self[0]

    @property
    def openings(self):
        return self[1]

    def get(self, key, default=None):
        if key == "averaged_lines":
            return self[0]
        if key == "openings":
            return self[1]
        return default

    def __getitem__(self, key):
        if isinstance(key, str):
            if key == "averaged_lines":
                return self[0]
            if key == "openings":
                return self[1]
            raise KeyError(key)
        return super(OpeningClassificationResult, self).__getitem__(key)


# =============================================================================
# PURE-PYTHON STDLIB PNG DECODER (Zero-Dependency Fallback)
# =============================================================================

def _paeth_predictor(a, b, c):
    """Paeth filter predictor for PNG scanlines."""
    p = a + b - c
    pa = abs(p - a)
    pb = abs(p - b)
    pc = abs(p - c)
    if pa <= pb and pa <= pc:
        return a
    elif pb <= pc:
        return b
    else:
        return c


def _read_png_grayscale(png_path_or_bytes):
    """
    Pure-Python PNG decoder using only stdlib struct & zlib.
    Reads 8-bit Grayscale, RGB, or RGBA PNG data and returns (width, height, flat_grid_0_255).
    """
    if isinstance(png_path_or_bytes, bytes) or isinstance(png_path_or_bytes, bytearray):
        data = bytes(png_path_or_bytes)
    else:
        if not os.path.isfile(png_path_or_bytes):
            raise IOError("PNG file not found: %s" % str(png_path_or_bytes))
        with open(png_path_or_bytes, "rb") as f:
            data = f.read()

    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        raise ValueError("Invalid PNG signature")

    pos = 8
    length_data = len(data)
    w, h, bit_depth, color_type = 0, 0, 8, 0
    idat_parts = []

    while pos < length_data:
        chunk_len = struct.unpack(">I", data[pos:pos + 4])[0]
        chunk_type = data[pos + 4:pos + 8]
        chunk_data = data[pos + 8:pos + 8 + chunk_len]
        pos += 12 + chunk_len

        if chunk_type == b"IHDR":
            w, h, bit_depth, color_type = struct.unpack(">IIBB", chunk_data[:10])
        elif chunk_type == b"IDAT":
            idat_parts.append(chunk_data)
        elif chunk_type == b"IEND":
            break

    if w <= 0 or h <= 0:
        raise ValueError("Invalid PNG dimensions: %dx%d" % (w, h))

    if color_type == 0:
        bpp = 1
    elif color_type == 2:
        bpp = 3
    elif color_type == 6:
        bpp = 4
    elif color_type == 4:
        bpp = 2
    else:
        bpp = 1

    decompressed = bytearray(zlib.decompress(b"".join(idat_parts)))
    stride = 1 + w * bpp
    recon = bytearray(h * w * bpp)
    prior = bytearray(w * bpp)

    for y in range(h):
        filt = decompressed[y * stride]
        line = decompressed[y * stride + 1:(y + 1) * stride]
        row_recon = bytearray(w * bpp)
        for x in range(w * bpp):
            left = row_recon[x - bpp] if x >= bpp else 0
            up = prior[x]
            up_left = prior[x - bpp] if x >= bpp else 0
            b = line[x]
            if filt == 0:
                val = b
            elif filt == 1:
                val = (b + left) & 0xFF
            elif filt == 2:
                val = (b + up) & 0xFF
            elif filt == 3:
                val = (b + ((left + up) >> 1)) & 0xFF
            elif filt == 4:
                val = (b + _paeth_predictor(left, up, up_left)) & 0xFF
            else:
                val = b
            row_recon[x] = val
        recon[y * w * bpp:(y + 1) * w * bpp] = row_recon
        prior = row_recon

    grid = [0] * (w * h)
    for y in range(h):
        for x in range(w):
            idx = y * w + x
            if bpp == 1:
                grid[idx] = recon[idx]
            elif bpp == 3:
                r = recon[idx * 3]
                g = recon[idx * 3 + 1]
                b = recon[idx * 3 + 2]
                grid[idx] = int(0.299 * r + 0.587 * g + 0.114 * b)
            elif bpp == 4:
                r = recon[idx * 4]
                g = recon[idx * 4 + 1]
                b = recon[idx * 4 + 2]
                grid[idx] = int(0.299 * r + 0.587 * g + 0.114 * b)

    return w, h, grid


# =============================================================================
# MATH & LINEAR ALGEBRA UTILITIES (Pure Python Stdlib)
# =============================================================================

def snap_thickness_to_nominal_in(thickness_in, domain="Walls & Partitions"):
    """
    Snaps measured thickness in inches to standard nominal AEC thicknesses.
    Walls: 3.5", 4.5", 4.875", 5.0", 6.0", 7.25", 8.0", 10.0", 12.0", 14.0".
    MEP Ducts: 6", 8", 10", 12", 14", 16", 18", 20", 24", 30", 36", 42", 48", 54", 60".
    """
    domain_str = str(domain or "")
    if "MEP" in domain_str or "Duct" in domain_str:
        nominals = [6.0, 8.0, 10.0, 12.0, 14.0, 16.0, 18.0, 20.0, 24.0, 30.0, 36.0, 42.0, 48.0, 54.0, 60.0]
    else:
        nominals = [3.5, 4.5, 4.875, 5.0, 6.0, 7.25, 8.0, 10.0, 12.0, 14.0]

    val = float(thickness_in)
    best = min(nominals, key=lambda nom: abs(nom - val))
    return best


def _snap_orthogonal_dir(dx, dy, tol_deg=4.0):
    """Snaps a 2D direction vector to (1, 0) or (0, 1) if within +/-tol_deg of horizontal/vertical."""
    hyp = math.hypot(dx, dy)
    if hyp <= 1e-9:
        return 1.0, 0.0
    dx = dx / hyp
    dy = dy / hyp
    ang = math.atan2(dy, dx)
    sin_tol = math.sin(math.radians(tol_deg))
    if abs(math.sin(ang)) < sin_tol:
        return (1.0, 0.0) if dx >= 0.0 else (-1.0, 0.0)
    elif abs(math.cos(ang)) < sin_tol:
        return (0.0, 1.0) if dy >= 0.0 else (0.0, -1.0)
    return dx, dy


def _snap_segment_endpoints_orthogonal(sx, sy, ex, ey, tol_deg=4.0):
    """Snaps a segment's direction within +/-tol_deg of 0/90 deg while preserving midpoint and length."""
    dx_raw = ex - sx
    dy_raw = ey - sy
    length_ft = math.hypot(dx_raw, dy_raw)
    if length_ft <= 1e-9:
        return sx, sy, ex, ey, 1.0, 0.0, 0.0
    dx, dy = _snap_orthogonal_dir(dx_raw, dy_raw, tol_deg=tol_deg)
    mid_x = 0.5 * (sx + ex)
    mid_y = 0.5 * (sy + ey)
    half_len = 0.5 * length_ft
    nsx = mid_x - half_len * dx
    nsy = mid_y - half_len * dy
    nex = mid_x + half_len * dx
    ney = mid_y + half_len * dy
    return nsx, nsy, nex, ney, dx, dy, length_ft


def _weighted_pca_line_2d(pts_weights):
    """
    Computes weighted 2D mean, principal line direction (unit vector), and line normal.
    pts_weights: list of (x, y, weight) or [x, y, weight, ...] tuples/lists.
    Returns ((mx, my), (dx, dy), (nx, ny)).
    """
    n = len(pts_weights)
    if n == 0:
        return ((0.0, 0.0), (1.0, 0.0), (0.0, 1.0))

    total_w = sum(p[2] for p in pts_weights)
    if total_w <= 1e-9:
        total_w = float(n)
        weights = [1.0] * n
    else:
        weights = [p[2] for p in pts_weights]

    mx = sum(pts_weights[i][0] * weights[i] for i in range(n)) / total_w
    my = sum(pts_weights[i][1] * weights[i] for i in range(n)) / total_w

    cxx = sum(((pts_weights[i][0] - mx) ** 2) * weights[i] for i in range(n)) / total_w
    cyy = sum(((pts_weights[i][1] - my) ** 2) * weights[i] for i in range(n)) / total_w
    cxy = sum((pts_weights[i][0] - mx) * (pts_weights[i][1] - my) * weights[i] for i in range(n)) / total_w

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

    # Orthogonal snap within 4.0 deg
    dx, dy = _snap_orthogonal_dir(dx, dy, tol_deg=4.0)

    nx, ny = -dy, dx
    return ((mx, my), (dx, dy), (nx, ny))


# =============================================================================
# REQUIREMENT 1: GAUSSIAN SMOOTHING & PER-SLICE VECTORIZATION
# =============================================================================

def _separable_gaussian_blur_sparse(active_cells, width, height, threshold=28.0, compute_normals=True):
    """
    Fast sparse 1D Gaussian blur strictly over active non-zero coordinates using
    scatter accumulation (mathematically identical to 5-tap separable convolution).
    Uses flat integer indices to avoid tuple allocations and redundant dict lookups.
    """
    if not active_cells or width <= 0 or height <= 0:
        return []

    w0 = 0.38774
    w1 = 0.24477
    w2 = 0.06136
    w_lim = width - 1
    w_lim2 = width - 2

    h_raw = defaultdict(float)
    for idx, val in active_cells.items():
        y = idx // width
        x = idx - y * width
        vw0 = val * w0
        vw1 = val * w1
        vw2 = val * w2
        h_raw[idx] += vw0
        if x >= 1:
            h_raw[idx - 1] += vw1
            if x >= 2:
                h_raw[idx - 2] += vw2
        if x < w_lim:
            h_raw[idx + 1] += vw1
            if x < w_lim2:
                h_raw[idx + 2] += vw2

    width2 = width + width
    total_minus_w = (height - 1) * width
    total_minus_w2 = (height - 2) * width

    v_raw = defaultdict(float)
    for idx, hv in h_raw.items():
        if hv <= 6.0:
            continue
        hw0 = hv * w0
        hw1 = hv * w1
        hw2 = hv * w2
        v_raw[idx] += hw0
        if idx >= width:
            v_raw[idx - width] += hw1
            if idx >= width2:
                v_raw[idx - width2] += hw2
        if idx < total_minus_w:
            v_raw[idx + width] += hw1
            if idx < total_minus_w2:
                v_raw[idx + width2] += hw2

    if not v_raw:
        return []

    if not compute_normals:
        foreground = []
        for idx, val in v_raw.items():
            if val >= threshold:
                y = idx // width
                x = idx - y * width
                foreground.append((x, y, val, 0.0, 0.0))
        return foreground

    v_buf = {}
    for idx, val in v_raw.items():
        if val >= threshold:
            v_buf[idx] = val

    if not v_buf:
        return []

    foreground = []
    v_get = v_buf.get
    hypot = math.hypot
    for idx, intensity in v_buf.items():
        y = idx // width
        x = idx - y * width
        gx = (v_get(idx + 1, 0.0) if x < w_lim else 0.0) - (v_get(idx - 1, 0.0) if x > 0 else 0.0)
        gy = (v_get(idx + width, 0.0) if idx < total_minus_w else 0.0) - (v_get(idx - width, 0.0) if idx >= width else 0.0)
        gmag = hypot(gx, gy)
        if gmag > 1e-4:
            nx = gx / gmag
            ny = gy / gmag
        else:
            nx = 0.0
            ny = 0.0
        foreground.append((x, y, intensity, nx, ny))

    return foreground


def _separable_gaussian_blur_active(grid, width, height, threshold=28.0):
    """
    Applies separable 1D Gaussian blur (sigma = 1.0 px, 5-tap kernel
    [0.06136, 0.24477, 0.38774, 0.24477, 0.06136]) strictly over active non-zero pixels.
    Returns list of foreground points: [(px, py, smoothed_intensity, nx, ny), ...].
    """
    if not grid or width <= 0 or height <= 0:
        return []

    k5 = ((-2, 0.06136), (-1, 0.24477), (0, 0.38774), (1, 0.24477), (2, 0.06136))

    # Identify active rows containing non-zero pixels
    active_rows = set()
    for idx, v in enumerate(grid):
        if v > 0:
            active_rows.add(idx // width)

    if not active_rows:
        return []

    # 1. Horizontal 1D Gaussian Blur Pass
    h_buf = {}
    for y in active_rows:
        row_off = y * width
        row_vals = grid[row_off:row_off + width]
        nz_x = [x for x, val in enumerate(row_vals) if val > 0]
        if not nz_x:
            continue
        cand_x = set()
        for x in nz_x:
            for di in (-2, -1, 0, 1, 2):
                rx = x + di
                if 0 <= rx < width:
                    cand_x.add(rx)
        for x in cand_x:
            val = 0.0
            for di, kw in k5:
                rx = x + di
                if 0 <= rx < width:
                    pv = row_vals[rx]
                    if pv:
                        val += pv * kw
            if val > 6.0:
                h_buf[(x, y)] = val

    if not h_buf:
        return []

    # 2. Vertical 1D Gaussian Blur Pass
    v_buf = {}
    cand_xy = set()
    for (x, y) in h_buf:
        for dy in (-2, -1, 0, 1, 2):
            ny = y + dy
            if 0 <= ny < height:
                cand_xy.add((x, ny))

    for (x, ny) in cand_xy:
        val = 0.0
        for dj, kw in k5:
            ry = ny + dj
            hv = h_buf.get((x, ry))
            if hv:
                val += hv * kw
        if val >= threshold:
            v_buf[(x, ny)] = val

    if not v_buf:
        return []

    # 3. Extract boundary foreground points with 3x3 gradient normal estimation
    foreground = []
    for (x, y), intensity in v_buf.items():
        gx = v_buf.get((x + 1, y), 0.0) - v_buf.get((x - 1, y), 0.0)
        gy = v_buf.get((x, y + 1), 0.0) - v_buf.get((x, y - 1), 0.0)
        gmag = math.hypot(gx, gy)
        if gmag > 1e-4:
            nx = gx / gmag
            ny = gy / gmag
        else:
            nx = 0.0
            ny = 0.0
        foreground.append((x, y, intensity, nx, ny))

    return foreground


def _extract_slice_segments_stdlib(slice_entry, grid_meta, min_length_ft=1.8):
    """
    Pure Python fallback for extract_slice_segments:
    1. Separable Gaussian blur on active pixels
    2. Dense foreground extraction where smoothed intensity >= 28
    3. Weighted 2D RANSAC + gap-splitting (gap <= 1.5 ft)
    """
    domain = str(slice_entry.get("domain", "Walls & Partitions"))
    if domain == "Floor / Slab":
        return []
    if "point_count" in slice_entry and int(slice_entry.get("point_count", 0) or 0) < 15:
        return []

    tiles = slice_entry.get("tiles")
    if tiles:
        z_mid = float(slice_entry.get("z_mid", slice_entry.get("z", slice_entry.get("elevation_ft", 0.0))))
        raw_tile_segs = []
        for tile in tiles:
            if not isinstance(tile, dict):
                continue
            if int(tile.get("point_count", 0) or 0) < 6 or not tile.get("active_cells"):
                continue
            t_meta = tile.get("grid_meta") or {}
            t_entry = {
                "active_cells": tile["active_cells"],
                "point_count": tile.get("point_count", 0),
                "z_mid": z_mid,
                "domain": domain
            }
            t_segs = _extract_slice_segments_stdlib(t_entry, t_meta, min_length_ft=0.25)
            if t_segs:
                raw_tile_segs.extend(t_segs)
        return _merge_colinear_slice_segments(
            raw_tile_segs,
            perp_tol_ft=0.20,
            gap_tol_ft=1.2,
            angle_tol_deg=4.0,
            min_length_ft=min_length_ft
        )

    grid = slice_entry.get("grid")
    active_cells = slice_entry.get("active_cells")
    origin_x = float(grid_meta.get("origin_x", grid_meta.get("min_x", 0.0)))
    origin_y = float(grid_meta.get("origin_y", grid_meta.get("min_y", 0.0)))
    px_per_ft = float(grid_meta.get("px_per_ft", grid_meta.get("pixels_per_foot", 24.0)))
    if px_per_ft <= 0.0:
        px_per_ft = 24.0

    width = int(grid_meta.get("width", grid_meta.get("img_w", 0)))
    height = int(grid_meta.get("height", grid_meta.get("img_h", 0)))

    if grid is None and active_cells is None and "png_path" in slice_entry and slice_entry["png_path"]:
        w_read, h_read, grid_read = _read_png_grayscale(slice_entry["png_path"])
        grid = grid_read
        if width <= 0 or height <= 0:
            width, height = w_read, h_read

    if (grid is None and not active_cells) or width <= 0 or height <= 0:
        return []

    if "point_count" in slice_entry and int(slice_entry.get("point_count", 0) or 0) < 6:
        return []

    z_mid = float(slice_entry.get("z_mid", slice_entry.get("z", slice_entry.get("elevation_ft", 0.0))))

    # Blur & Extract foreground points
    if active_cells is not None:
        fg_pixels = _separable_gaussian_blur_sparse(
            active_cells, width, height, threshold=28.0, compute_normals=False
        )
    else:
        fg_pixels = _separable_gaussian_blur_active(grid, width, height, threshold=28.0)

    min_inliers = 5
    if not fg_pixels or len(fg_pixels) < min_inliers:
        return []

    # Map to world coordinates: (wx, wy, weight) and compute bounding box
    inv_px_per_ft = 1.0 / px_per_ft
    pool = []
    min_wx = 1e30
    max_wx = -1e30
    min_wy = 1e30
    max_wy = -1e30
    for px, py, intensity, _, _ in fg_pixels:
        wx = origin_x + px * inv_px_per_ft
        wy = origin_y + py * inv_px_per_ft
        if wx < min_wx:
            min_wx = wx
        if wx > max_wx:
            max_wx = wx
        if wy < min_wy:
            min_wy = wy
        if wy > max_wy:
            max_wy = wy
        pool.append((wx, wy, intensity))

    hypot = math.hypot
    if hypot(max_wx - min_wx, max_wy - min_wy) < min_length_ft:
        return []

    # Fast 2D Weighted RANSAC + Gap-Splitting (gap <= 1.5 ft)
    dist_tol = max(0.12, 2.5 * inv_px_per_ft)
    inv_dist_tol = 1.0 / dist_tol
    min_sample_dist = max(0.40, min_length_ft * 0.35)
    segments = []
    random_state = random.Random(42)

    misses = 0
    max_passes = 15
    rand = random_state.random
    pool_changed = True

    while len(pool) >= min_inliers and misses < 2 and len(segments) < max_passes:
        # Downsample candidate evaluation pool cleanly to <= 90 points
        n_pool = len(pool)
        if n_pool > 90:
            step_ep = (n_pool + 89) // 90
            eval_pool = pool[::step_ep]
        else:
            eval_pool = pool

        n_ep = len(eval_pool)
        if n_ep < 2:
            break

        best_score = 0.0
        best_count = 0
        best_p1 = None
        best_dir = None

        # Seed orthogonal (1, 0) and (0, 1) hypotheses in O(n_ep) when pool changed
        if pool_changed:
            for ortho_dx, ortho_dy in ((1.0, 0.0), (0.0, 1.0)):
                ortho_nx, ortho_ny = -ortho_dy, ortho_dx
                buckets = {}
                for p in eval_pool:
                    perp_coord = p[0] * ortho_nx + p[1] * ortho_ny
                    b_idx = int(round(perp_coord * inv_dist_tol))
                    b_list = buckets.get(b_idx)
                    if b_list is None:
                        buckets[b_idx] = [(perp_coord, p)]
                    else:
                        b_list.append((perp_coord, p))
                buckets_get = buckets.get
                for b_idx, b_items in buckets.items():
                    prev_b = buckets_get(b_idx - 1)
                    next_b = buckets_get(b_idx + 1)
                    ref_coord = b_items[0][0]
                    lo_b = ref_coord - dist_tol
                    hi_b = ref_coord + dist_tol
                    cnt = 0
                    score = 0.0
                    for pc, p in b_items:
                        if lo_b <= pc <= hi_b:
                            cnt += 1
                            score += p[2]
                    if prev_b is not None:
                        for pc, p in prev_b:
                            if lo_b <= pc <= hi_b:
                                cnt += 1
                                score += p[2]
                    if next_b is not None:
                        for pc, p in next_b:
                            if lo_b <= pc <= hi_b:
                                cnt += 1
                                score += p[2]
                    if score > best_score:
                        best_score = score
                        best_count = cnt
                        best_p1 = b_items[0][1]
                        best_dir = (ortho_dx, ortho_dy, ortho_nx, ortho_ny)

        min_eval_inliers = min_inliers if n_ep == n_pool else 3

        if n_ep <= 8:
            # Exhaustive deterministic check of all <= 28 pairs
            if pool_changed:
                for i1 in range(n_ep - 1):
                    p1 = eval_pool[i1]
                    p1x, p1y = p1[0], p1[1]
                    for i2 in range(i1 + 1, n_ep):
                        p2 = eval_pool[i2]
                        dx_raw = p2[0] - p1x
                        dy_raw = p2[1] - p1y
                        d = hypot(dx_raw, dy_raw)
                        if d < min_sample_dist:
                            continue
                        inv_d = 1.0 / d
                        dx = dx_raw * inv_d
                        dy = dy_raw * inv_d
                        nx, ny = -dy, dx
                        c_val = p1x * nx + p1y * ny
                        lo = c_val - dist_tol
                        hi = c_val + dist_tol
                        cnt = 0
                        score = 0.0
                        for px, py, pw in eval_pool:
                            proj = px * nx + py * ny
                            if lo <= proj <= hi:
                                cnt += 1
                                score += pw
                        if score > best_score:
                            best_score = score
                            best_count = cnt
                            best_p1 = p1
                            best_dir = (dx, dy, nx, ny)
            if best_count < min_eval_inliers:
                break
        else:
            trials = min(35, n_ep)
            for _ in range(trials):
                i1 = int(rand() * n_ep)
                i2 = int(rand() * n_ep)
                if i1 == i2:
                    continue
                p1 = eval_pool[i1]
                p2 = eval_pool[i2]
                p1x, p1y = p1[0], p1[1]
                dx_raw = p2[0] - p1x
                dy_raw = p2[1] - p1y
                d = hypot(dx_raw, dy_raw)
                if d < min_sample_dist:
                    continue

                inv_d = 1.0 / d
                dx = dx_raw * inv_d
                dy = dy_raw * inv_d
                nx, ny = -dy, dx
                c_val = p1x * nx + p1y * ny
                lo = c_val - dist_tol
                hi = c_val + dist_tol

                cnt = 0
                score = 0.0
                for px, py, pw in eval_pool:
                    proj = px * nx + py * ny
                    if lo <= proj <= hi:
                        cnt += 1
                        score += pw

                if score > best_score:
                    best_score = score
                    best_count = cnt
                    best_p1 = p1
                    best_dir = (dx, dy, nx, ny)

            if best_count < min_eval_inliers:
                misses += 1
                pool_changed = False
                continue

        # Gather inliers from full pool and partition remaining pool in one pass
        p1 = best_p1
        dx, dy, nx, ny = best_dir
        c_full = p1[0] * nx + p1[1] * ny
        lo_full = c_full - dist_tol
        hi_full = c_full + dist_tol
        full_inliers = []
        rest_pool = []
        for p in pool:
            proj = p[0] * nx + p[1] * ny
            if lo_full <= proj <= hi_full:
                full_inliers.append(p)
            else:
                rest_pool.append(p)

        pool = rest_pool
        pool_changed = True

        if len(full_inliers) < min_inliers:
            misses += 1
            continue

        misses = 0

        # Weighted PCA fit on inliers
        (mx, my), (dx, dy), (nx, ny) = _weighted_pca_line_2d(full_inliers)

        # Project points onto line: t = (x - mx) * dx + (y - my) * dy
        t_pts = [((p[0] - mx) * dx + (p[1] - my) * dy, p) for p in full_inliers]
        t_pts.sort(key=lambda item: item[0])

        # Gap splitting (gap <= 0.90 ft to prevent bridging unrelated noise blobs)
        runs = []
        curr_run = [t_pts[0]]
        for item in t_pts[1:]:
            if item[0] - curr_run[-1][0] > 0.90:
                runs.append(curr_run)
                curr_run = [item]
            else:
                curr_run.append(item)
        runs.append(curr_run)

        # Convert valid runs to crisp boundary segments
        floor = math.floor
        ceil = math.ceil
        for r in runs:
            t_min = r[0][0]
            t_max = r[-1][0]
            seg_len = t_max - t_min
            if seg_len >= min_length_ft and len(r) >= min_inliers:
                # Require continuous longitudinal spatial support across 0.40 ft bins
                occ_bins = set(int(floor((item[0] - t_min) / 0.40)) for item in r)
                expected_bins = max(1, int(ceil(seg_len / 0.40)))
                if len(occ_bins) < 4 or float(len(occ_bins)) < 0.50 * float(expected_bins):
                    continue
                seg_weight = sum(item[1][2] for item in r)
                sx = mx + t_min * dx
                sy = my + t_min * dy
                ex = mx + t_max * dx
                ey = my + t_max * dy
                sx, sy, ex, ey, sdx, sdy, slen = _snap_segment_endpoints_orthogonal(
                    sx, sy, ex, ey, tol_deg=4.0
                )
                snx, sny = -sdy, sdx
                segments.append({
                    "start": [round(sx, 4), round(sy, 4)],
                    "end": [round(ex, 4), round(ey, 4)],
                    "dir": [round(sdx, 4), round(sdy, 4)],
                    "normal": [round(snx, 4), round(sny, 4)],
                    "length_ft": round(slen, 4),
                    "weight": round(seg_weight, 2),
                    "z_mid": round(z_mid, 4),
                    "domain": domain
                })

    return segments


def _merge_colinear_slice_segments(segments, perp_tol_ft=0.20, gap_tol_ft=1.2,
                                   angle_tol_deg=4.0, min_length_ft=1.8):
    """
    Fast colinear chain-merger for raw per-slice line segments (e.g. from cv2.LSD).
    1. Snaps near-orthogonal directions (+/- angle_tol_deg) to (1, 0) or (0, 1).
    2. Merges colinear overlapping/nearby segments along the same wall face
       within perp_tol_ft and gap_tol_ft into one continuous segment.
    3. Filters out tiny noise fragments (length_ft < min_length_ft).
    """
    if not segments:
        return []

    cos_tol = math.cos(math.radians(float(angle_tol_deg)))
    perp_tol = float(perp_tol_ft)
    gap_tol = float(gap_tol_ft)
    min_len = float(min_length_ft)

    buckets = {"H": [], "V": [], "A": []}

    for s in segments:
        sx0, sy0 = float(s["start"][0]), float(s["start"][1])
        ex0, ey0 = float(s["end"][0]), float(s["end"][1])
        sx, sy, ex, ey, dx, dy, seg_len = _snap_segment_endpoints_orthogonal(
            sx0, sy0, ex0, ey0, tol_deg=angle_tol_deg
        )
        if seg_len <= 1e-4:
            continue

        # Canonicalize direction to half-circle [0, pi)
        if dx < -1e-6 or (abs(dx) <= 1e-6 and dy < 0.0):
            dx, dy = -dx, -dy
            sx, sy, ex, ey = ex, ey, sx, sy

        nx, ny = -dy, dx
        mx = 0.5 * (sx + ex)
        my = 0.5 * (sy + ey)
        w_off = mx * nx + my * ny
        u0 = sx * dx + sy * dy
        u1 = ex * dx + ey * dy
        u_min = min(u0, u1)
        u_max = max(u0, u1)

        item = {
            "sx": sx, "sy": sy, "ex": ex, "ey": ey,
            "dx": dx, "dy": dy, "nx": nx, "ny": ny,
            "mx": mx, "my": my, "w": w_off,
            "u_min": u_min, "u_max": u_max,
            "length_ft": seg_len,
            "weight": float(s.get("weight", seg_len * 50.0)),
            "z_mid": float(s.get("z_mid", 0.0)),
            "domain": s.get("domain", "Walls & Partitions")
        }

        if abs(dy) <= 1e-6:
            buckets["H"].append(item)
        elif abs(dx) <= 1e-6:
            buckets["V"].append(item)
        else:
            buckets["A"].append(item)

    merged_out = []

    for b_key in ("H", "V", "A"):
        items = buckets[b_key]
        if not items:
            continue

        items.sort(key=lambda it: (it["u_min"], it["w"]))
        active_chains = []
        finished_chains = []

        for item in items:
            u_min_i = item["u_min"]
            still_active = []
            for ch in active_chains:
                if ch["u_max"] + gap_tol < u_min_i:
                    finished_chains.append(ch)
                else:
                    still_active.append(ch)
            active_chains = still_active

            best_ch = None
            best_perp_diff = 1e9
            for ch in active_chains:
                dot = ch["dx"] * item["dx"] + ch["dy"] * item["dy"]
                if abs(dot) < cos_tol:
                    continue
                ch_w = ch["w_sum"] / ch["w_wt"]
                item_w_ch = item["mx"] * ch["nx"] + item["my"] * ch["ny"]
                perp_diff = abs(item_w_ch - ch_w)
                if perp_diff <= perp_tol and perp_diff < best_perp_diff:
                    best_perp_diff = perp_diff
                    best_ch = ch

            if best_ch is not None:
                wt = max(0.05, item["weight"])
                item_w_ch = item["mx"] * best_ch["nx"] + item["my"] * best_ch["ny"]
                best_ch["w_sum"] += item_w_ch * wt
                best_ch["w_wt"] += wt
                u_a = item["sx"] * best_ch["dx"] + item["sy"] * best_ch["dy"]
                u_b = item["ex"] * best_ch["dx"] + item["ey"] * best_ch["dy"]
                best_ch["u_min"] = min(best_ch["u_min"], u_a, u_b)
                best_ch["u_max"] = max(best_ch["u_max"], u_a, u_b)
                best_ch["segs"].append(item)
            else:
                wt = max(0.05, item["weight"])
                active_chains.append({
                    "dx": item["dx"], "dy": item["dy"],
                    "nx": item["nx"], "ny": item["ny"],
                    "w_sum": item["w"] * wt,
                    "w_wt": wt,
                    "u_min": item["u_min"],
                    "u_max": item["u_max"],
                    "segs": [item]
                })

        finished_chains.extend(active_chains)

        for ch in finished_chains:
            segs = ch["segs"]
            if len(segs) == 1:
                it = segs[0]
                if it["length_ft"] < min_len:
                    continue
                merged_out.append({
                    "start": [round(it["sx"], 4), round(it["sy"], 4)],
                    "end": [round(it["ex"], 4), round(it["ey"], 4)],
                    "dir": [round(it["dx"], 4), round(it["dy"], 4)],
                    "normal": [round(it["nx"], 4), round(it["ny"], 4)],
                    "length_ft": round(it["length_ft"], 4),
                    "weight": round(it["weight"], 2),
                    "z_mid": round(it["z_mid"], 4),
                    "domain": it["domain"]
                })
                continue

            # Weighted average direction snapped orthogonally
            sum_dx = 0.0
            sum_dy = 0.0
            total_len_w = 0.0
            total_wt = 0.0
            z_weighted = 0.0
            for it in segs:
                lw = max(0.05, it["length_ft"])
                dot = it["dx"] * ch["dx"] + it["dy"] * ch["dy"]
                sgn = 1.0 if dot >= 0.0 else -1.0
                sum_dx += it["dx"] * sgn * lw
                sum_dy += it["dy"] * sgn * lw
                total_len_w += lw
                total_wt += it["weight"]
                z_weighted += it["z_mid"] * lw

            hyp = math.hypot(sum_dx, sum_dy)
            if hyp > 1e-9:
                avg_dx, avg_dy = sum_dx / hyp, sum_dy / hyp
            else:
                avg_dx, avg_dy = ch["dx"], ch["dy"]

            avg_dx, avg_dy = _snap_orthogonal_dir(avg_dx, avg_dy, tol_deg=angle_tol_deg)
            if avg_dx < -1e-6 or (abs(avg_dx) <= 1e-6 and avg_dy < 0.0):
                avg_dx, avg_dy = -avg_dx, -avg_dy
            avg_nx, avg_ny = -avg_dy, avg_dx

            w_num = 0.0
            w_den = 0.0
            u_min_f = 1e30
            u_max_f = -1e30
            for it in segs:
                wt = max(0.05, it["weight"])
                w_num += (it["mx"] * avg_nx + it["my"] * avg_ny) * wt
                w_den += wt
                u_a = it["sx"] * avg_dx + it["sy"] * avg_dy
                u_b = it["ex"] * avg_dx + it["ey"] * avg_dy
                if u_a < u_min_f:
                    u_min_f = u_a
                if u_b < u_min_f:
                    u_min_f = u_b
                if u_a > u_max_f:
                    u_max_f = u_a
                if u_b > u_max_f:
                    u_max_f = u_b

            final_len = u_max_f - u_min_f
            if final_len < min_len:
                continue

            w_final = w_num / max(1e-9, w_den)
            fsx = u_min_f * avg_dx + w_final * avg_nx
            fsy = u_min_f * avg_dy + w_final * avg_ny
            fex = u_max_f * avg_dx + w_final * avg_nx
            fey = u_max_f * avg_dy + w_final * avg_ny
            z_final = z_weighted / max(1e-9, total_len_w)

            merged_out.append({
                "start": [round(fsx, 4), round(fsy, 4)],
                "end": [round(fex, 4), round(fey, 4)],
                "dir": [round(avg_dx, 4), round(avg_dy, 4)],
                "normal": [round(avg_nx, 4), round(avg_ny, 4)],
                "length_ft": round(final_len, 4),
                "weight": round(total_wt, 2),
                "z_mid": round(z_final, 4),
                "domain": segs[0]["domain"]
            })

    merged_out.sort(key=lambda seg: (-seg["length_ft"], -seg["weight"]))
    return merged_out


_CV2_LSD_INSTANCE = None
_CV2_MORPH_KERNEL_3 = None
_CV2_MORPH_KERNEL_5 = None


def _get_cv2_lsd():
    """Returns a cached singleton cv2.LineSegmentDetector(0) instance."""
    global _CV2_LSD_INSTANCE
    if _CV2_LSD_INSTANCE is None and HAS_CV2:
        _CV2_LSD_INSTANCE = cv2.createLineSegmentDetector(0)
    return _CV2_LSD_INSTANCE


def _get_cv2_close_kernel(px_per_ft):
    """Returns a cached elliptical morphological closing kernel (5x5 for >=20 px/ft, else 3x3)."""
    global _CV2_MORPH_KERNEL_3, _CV2_MORPH_KERNEL_5
    if not HAS_CV2:
        return None
    if float(px_per_ft) >= 20.0:
        if _CV2_MORPH_KERNEL_5 is None:
            _CV2_MORPH_KERNEL_5 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
        return _CV2_MORPH_KERNEL_5
    if _CV2_MORPH_KERNEL_3 is None:
        _CV2_MORPH_KERNEL_3 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
    return _CV2_MORPH_KERNEL_3


def _build_compact_img_from_sparse_numpy(rows, cols, vals, width, height, max_dim=None, pad=4):
    """
    Builds a compact cropped np.uint8 2D array from sparse (rows, cols, vals).
    Optionally caps the raster to max_dim for fast dense cv2.LSD execution.
    Returns (img, c0, r0, scale).
    """
    if len(rows) == 0 or width <= 0 or height <= 0:
        return None, 0, 0, 1.0

    scale = 1.0
    target_w = int(width)
    target_h = int(height)
    if max_dim is not None and max(target_w, target_h) > int(max_dim):
        scale = float(max_dim) / float(max(target_w, target_h))
        target_w = max(1, int(math.ceil(width * scale)))
        target_h = max(1, int(math.ceil(height * scale)))
        s_cols = np.clip((cols * scale).astype(np.int32), 0, target_w - 1)
        s_rows = np.clip((rows * scale).astype(np.int32), 0, target_h - 1)
    else:
        s_cols = cols.astype(np.int32, copy=False)
        s_rows = rows.astype(np.int32, copy=False)

    c0 = max(0, int(s_cols.min()) - pad)
    c1 = min(target_w, int(s_cols.max()) + pad + 1)
    r0 = max(0, int(s_rows.min()) - pad)
    r1 = min(target_h, int(s_rows.max()) + pad + 1)
    crop_w = max(1, c1 - c0)
    crop_h = max(1, r1 - r0)

    img = np.zeros((crop_h, crop_w), dtype=np.uint8)
    if scale < 1.0:
        np.maximum.at(img, (s_rows - r0, s_cols - c0), vals)
    else:
        img[s_rows - r0, s_cols - c0] = vals
    return img, c0, r0, scale


def _active_cells_to_compact_numpy(active_cells, width, height, max_dim=None, pad=4):
    """Converts sparse {flat_idx: val} dict directly into a compact cropped np.uint8 image."""
    if not active_cells or width <= 0 or height <= 0:
        return None, 0, 0, 1.0
    w = int(width)
    h = int(height)
    idxs = np.fromiter(active_cells.keys(), dtype=np.int64, count=len(active_cells))
    vals = np.fromiter(active_cells.values(), dtype=np.uint8, count=len(active_cells))
    valid = (idxs >= 0) & (idxs < (w * h)) & (vals > 0)
    if not np.any(valid):
        return None, 0, 0, 1.0
    idxs = idxs[valid]
    vals = vals[valid]
    rows = idxs // w
    cols = idxs - rows * w
    return _build_compact_img_from_sparse_numpy(rows, cols, vals, w, h, max_dim=max_dim, pad=pad)


def _detect_cv2_lsd_segments_on_img(img, origin_x, origin_y, px_per_ft, c0, r0, scale,
                                    z_mid, domain, sigma, lsd):
    """Runs morphological closing + GaussianBlur + cached cv2.LSD on a compact uint8 image and maps to world coords."""
    if img is None or lsd is None:
        return []
    img_h, img_w = img.shape[:2]
    if img_w <= 0 or img_h <= 0:
        return []

    close_kernel = _get_cv2_close_kernel(px_per_ft)
    if close_kernel is not None:
        img = cv2.morphologyEx(img, cv2.MORPH_CLOSE, close_kernel)

    k_size = int(max(3, round(sigma * 3.0)))
    if k_size % 2 == 0:
        k_size += 1
    blurred = cv2.GaussianBlur(img, (k_size, k_size), float(sigma))

    detected = lsd.detect(blurred)
    lines = detected[0] if detected is not None else None
    if lines is None:
        return []

    eff_ppf = float(px_per_ft) * float(scale)
    if eff_ppf <= 0.0:
        eff_ppf = 24.0
    inv_ppf = 1.0 / eff_ppf

    raw_segments = []
    for raw_line in lines:
        pts = raw_line.flatten()
        if len(pts) < 4:
            continue
        x1, y1, x2, y2 = float(pts[0]), float(pts[1]), float(pts[2]), float(pts[3])

        sx = origin_x + (x1 + c0) * inv_ppf
        sy = origin_y + (y1 + r0) * inv_ppf
        ex = origin_x + (x2 + c0) * inv_ppf
        ey = origin_y + (y2 + r0) * inv_ppf
        length_ft = math.hypot(ex - sx, ey - sy)

        # Keep sub-segments >= 0.25 ft so colinear chain-merger can reassemble walls
        if length_ft < 0.25:
            continue

        sx, sy, ex, ey, dx, dy, length_ft = _snap_segment_endpoints_orthogonal(
            sx, sy, ex, ey, tol_deg=4.0
        )
        nx, ny = -dy, dx

        mid_px = int(round(0.5 * (x1 + x2)))
        mid_py = int(round(0.5 * (y1 + y2)))
        intensity = float(blurred[mid_py, mid_px]) if (0 <= mid_py < img_h and 0 <= mid_px < img_w) else 128.0
        weight = length_ft * (intensity / 255.0) * 100.0

        raw_segments.append({
            "start": [round(sx, 4), round(sy, 4)],
            "end": [round(ex, 4), round(ey, 4)],
            "dir": [round(dx, 4), round(dy, 4)],
            "normal": [round(nx, 4), round(ny, 4)],
            "length_ft": round(length_ft, 4),
            "weight": round(weight, 2),
            "z_mid": round(z_mid, 4),
            "domain": domain
        })
    return raw_segments


def extract_slice_segments(slice_entry, grid_meta, sigma=1.0, min_length_ft=1.8):
    """
    Gaussian Smoothing & Per-Slice Vectorization.
    Extracts crisp boundary line segments from a 2D slice entry and grid metadata.

    Parameters:
    - slice_entry: dict with "tiles", "active_cells", "grid", or "png_path",
                   "z_mid" (elevation), and "domain".
    - grid_meta: dict with "origin_x", "origin_y", "px_per_ft", "width", "height".
    - sigma: Gaussian blur sigma (default 1.0).
    - min_length_ft: minimum segment length in world decimal feet (default 1.8).

    Returns list of dicts:
    {"start": [sx, sy], "end": [ex, ey], "dir": [dx, dy], "normal": [nx, ny],
     "length_ft": L, "weight": w, "z_mid": z_mid, "domain": domain}
    """
    domain = str(slice_entry.get("domain", "Walls & Partitions"))
    if domain == "Floor / Slab":
        return []
    if "point_count" in slice_entry and int(slice_entry.get("point_count", 0) or 0) < 15:
        return []

    origin_x = float(grid_meta.get("origin_x", grid_meta.get("min_x", 0.0)))
    origin_y = float(grid_meta.get("origin_y", grid_meta.get("min_y", 0.0)))
    px_per_ft = float(grid_meta.get("px_per_ft", grid_meta.get("pixels_per_foot", 24.0)))
    if px_per_ft <= 0.0:
        px_per_ft = 24.0

    width = int(grid_meta.get("width", grid_meta.get("img_w", 0)))
    height = int(grid_meta.get("height", grid_meta.get("img_h", 0)))
    z_mid = float(slice_entry.get("z_mid", slice_entry.get("z", slice_entry.get("elevation_ft", 0.0))))

    # Try optional cv2 & numpy acceleration
    if HAS_CV2 and HAS_NUMPY:
        try:
            lsd = _get_cv2_lsd()
            tiles = slice_entry.get("tiles")
            if tiles:
                raw_segments = []
                dilate_k3 = np.ones((3, 3), dtype=np.uint8)
                for tile in tiles:
                    if not isinstance(tile, dict):
                        continue
                    if int(tile.get("point_count", 0) or 0) < 6:
                        continue
                    t_cells = tile.get("active_cells")
                    t_meta = tile.get("grid_meta") or {}
                    t_w = int(t_meta.get("width", 0))
                    t_h = int(t_meta.get("height", 0))
                    t_ox = float(t_meta.get("origin_x", 0.0))
                    t_oy = float(t_meta.get("origin_y", 0.0))
                    t_ppf = float(t_meta.get("px_per_ft", 24.0))
                    if not t_cells or t_w <= 0 or t_h <= 0:
                        continue
                    t_img, c0, r0, scale = _active_cells_to_compact_numpy(
                        t_cells, t_w, t_h, max_dim=None, pad=4
                    )
                    if t_img is not None:
                        if t_ppf >= 20.0:
                            t_img = cv2.dilate(t_img, dilate_k3, iterations=1)
                        t_segs = _detect_cv2_lsd_segments_on_img(
                            t_img, t_ox, t_oy, t_ppf, c0, r0, scale,
                            z_mid, domain, sigma, lsd
                        )
                        if t_segs:
                            raw_segments.extend(t_segs)
                return _merge_colinear_slice_segments(
                    raw_segments,
                    perp_tol_ft=0.20,
                    gap_tol_ft=1.2,
                    angle_tol_deg=4.0,
                    min_length_ft=min_length_ft
                )

            img = None
            c0, r0, scale = 0, 0, 1.0
            max_lsd_dim = 192
            active_cells = slice_entry.get("active_cells")
            if active_cells is not None and width > 0 and height > 0:
                img, c0, r0, scale = _active_cells_to_compact_numpy(
                    active_cells, width, height, max_dim=max_lsd_dim, pad=4
                )
            else:
                full_img = None
                grid = slice_entry.get("grid")
                if grid is not None and width > 0 and height > 0 and len(grid) == (width * height):
                    if isinstance(grid, np.ndarray):
                        full_img = grid.reshape((height, width))
                    else:
                        full_img = np.frombuffer(
                            bytearray(grid) if not isinstance(grid, (bytes, bytearray)) else grid,
                            dtype=np.uint8
                        ).reshape((height, width))
                elif "png_path" in slice_entry and slice_entry["png_path"] and os.path.isfile(slice_entry["png_path"]):
                    full_img = cv2.imread(slice_entry["png_path"], cv2.IMREAD_GRAYSCALE)
                    if full_img is not None:
                        height, width = full_img.shape

                if full_img is not None and width > 0 and height > 0:
                    nz_r, nz_c = np.nonzero(full_img)
                    if len(nz_r) > 0:
                        nz_vals = full_img[nz_r, nz_c]
                        img, c0, r0, scale = _build_compact_img_from_sparse_numpy(
                            nz_r, nz_c, nz_vals, width, height, max_dim=max_lsd_dim, pad=4
                        )

            if img is not None:
                raw_segments = _detect_cv2_lsd_segments_on_img(
                    img, origin_x, origin_y, px_per_ft, c0, r0, scale,
                    z_mid, domain, sigma, lsd
                )
                return _merge_colinear_slice_segments(
                    raw_segments,
                    perp_tol_ft=0.20,
                    gap_tol_ft=1.2,
                    angle_tol_deg=4.0,
                    min_length_ft=min_length_ft
                )
            return []
        except Exception:
            # Fall back to pure Python stdlib on any cv2 error
            pass

    # Pure Python stdlib fallback
    return _extract_slice_segments_stdlib(slice_entry, grid_meta, min_length_ft=min_length_ft)


# =============================================================================
# REQUIREMENT 2: DUAL-FACE PAIRING
# =============================================================================

def pair_dual_face_segments(segments, domain="Walls & Partitions", angle_tol_deg=2.0):
    """
    Pairs parallel opposing face segments within domain thickness tolerances
    and longitudinal overlap >= 30% into single centerline wall/duct elements.

    Tolerances:
    - Angular tolerance: cos_tol = math.cos(math.radians(angle_tol_deg + 1.0)) (allowing 3.0° - 3.5°)
    - Domain thickness:
      - Walls ("Walls" in domain): 3.5" to 14.0" (0.2917 to 1.1667 ft), default 0.50 ft
      - Ducts ("MEP" or "Duct" in domain): 6.0" to 60.0" (0.50 to 5.0 ft), default 1.0 ft
    - Unpaired segments remain as single-face fallback with is_paired = False.

    Returns list of centerline segment dicts:
    {"start": [sx, sy], "end": [ex, ey], "dir": [dx, dy], "normal": [nx, ny],
     "thickness_ft": t, "length_ft": L, "weight": w, "is_paired": bool,
     "z_mid": z_mid, "domain": domain}
    """
    if not segments:
        return []

    domain_str = str(domain or "")
    if "MEP" in domain_str or "Duct" in domain_str:
        min_t = 6.0 / 12.0
        max_t = 60.0 / 12.0
        nominal_default_t = 1.00
    else:
        min_t = 3.5 / 12.0
        max_t = 14.0 / 12.0
        nominal_default_t = 0.50

    effective_angle = max(3.0, float(angle_tol_deg) + 1.0)
    cos_tol = math.cos(math.radians(effective_angle))

    n_segs = len(segments)
    used = set()
    paired_centerlines = []

    for i in range(n_segs):
        if i in used:
            continue
        sA = segments[i]
        dxA, dyA = sA["dir"][0], sA["dir"][1]
        nxA, nyA = -dyA, dxA

        best_j = None
        best_overlap = -1.0
        best_t = 0.0

        wA = sA["start"][0] * nxA + sA["start"][1] * nyA
        uA1 = sA["start"][0] * dxA + sA["start"][1] * dyA
        uA2 = sA["end"][0] * dxA + sA["end"][1] * dyA
        minA, maxA = min(uA1, uA2), max(uA1, uA2)
        lenA = max(0.1, maxA - minA)

        for j in range(i + 1, n_segs):
            if j in used:
                continue
            sB = segments[j]
            dxB, dyB = sB["dir"][0], sB["dir"][1]
            dot = dxA * dxB + dyA * dyB
            if abs(dot) < cos_tol:
                continue

            wB = sB["start"][0] * nxA + sB["start"][1] * nyA
            t = abs(wB - wA)
            if not (min_t <= t <= max_t):
                continue

            uB1 = sB["start"][0] * dxA + sB["start"][1] * dyA
            uB2 = sB["end"][0] * dxA + sB["end"][1] * dyA
            minB, maxB = min(uB1, uB2), max(uB1, uB2)
            lenB = max(0.1, maxB - minB)

            overlap = min(maxA, maxB) - max(minA, minB)
            min_len = min(lenA, lenB)

            if overlap >= 0.30 * min_len:
                if overlap > best_overlap:
                    best_overlap = overlap
                    best_j = j
                    best_t = t

        if best_j is not None:
            used.add(i)
            used.add(best_j)
            sB = segments[best_j]

            uB1 = sB["start"][0] * dxA + sB["start"][1] * dyA
            uB2 = sB["end"][0] * dxA + sB["end"][1] * dyA
            minB, maxB = min(uB1, uB2), max(uB1, uB2)

            min_u = min(minA, minB)
            max_u = max(maxA, maxB)

            wB = sB["start"][0] * nxA + sB["start"][1] * nyA
            mid_w = 0.5 * (wA + wB)

            sx = min_u * dxA + mid_w * nxA
            sy = min_u * dyA + mid_w * nyA
            ex = max_u * dxA + mid_w * nxA
            ey = max_u * dyA + mid_w * nyA
            length_ft = max_u - min_u
            weight = sA.get("weight", 1.0) + sB.get("weight", 1.0)
            z_mid = 0.5 * (sA.get("z_mid", 0.0) + sB.get("z_mid", 0.0))

            paired_centerlines.append({
                "start": [round(sx, 4), round(sy, 4)],
                "end": [round(ex, 4), round(ey, 4)],
                "dir": [round(dxA, 4), round(dyA, 4)],
                "normal": [round(nxA, 4), round(nyA, 4)],
                "thickness_ft": round(best_t, 4),
                "length_ft": round(length_ft, 4),
                "weight": round(weight, 2),
                "is_paired": True,
                "z_mid": round(z_mid, 4),
                "domain": sA.get("domain", domain),
                "constituent_segments": [sA, sB]
            })
        else:
            used.add(i)
            paired_centerlines.append({
                "start": [round(sA["start"][0], 4), round(sA["start"][1], 4)],
                "end": [round(sA["end"][0], 4), round(sA["end"][1], 4)],
                "dir": [round(sA["dir"][0], 4), round(sA["dir"][1], 4)],
                "normal": [round(sA["normal"][0], 4), round(sA["normal"][1], 4)],
                "thickness_ft": nominal_default_t,
                "length_ft": round(sA["length_ft"], 4),
                "weight": round(sA.get("weight", 1.0), 2),
                "is_paired": False,
                "z_mid": round(sA.get("z_mid", 0.0), 4),
                "domain": sA.get("domain", domain),
                "constituent_segments": [sA]
            })

    return paired_centerlines


# =============================================================================
# REQUIREMENT 3: SPARSE 3D NEIGHBOR CONNECTIVITY & Z-STACK LINE AVERAGING
# =============================================================================

def _build_spatial_occupancy_set(points, grid_step_ft=0.50):
    """
    Builds a sparse 3D spatial occupancy hash set from 3D points on a 6" (0.50 ft) grid:
    {(int(math.floor(x / grid_step)), int(math.floor(y / grid_step)), int(math.floor(z / grid_step)))}.
    """
    step = float(grid_step_ft) if grid_step_ft > 0 else 0.50
    occupancy = set()
    if points is None or len(points) == 0:
        return occupancy

    if HAS_NUMPY:
        try:
            arr = points if isinstance(points, np.ndarray) else np.asarray(points, dtype=np.float64)
            if arr.ndim == 2 and arr.shape[1] >= 3:
                g = np.floor(arr[:, :3] / step).astype(np.int32)
                uniq = np.unique(g, axis=0)
                return set(map(tuple, uniq.tolist()))
        except Exception:
            pass

    for p in points:
        gx = int(math.floor(p[0] / step))
        gy = int(math.floor(p[1] / step))
        gz = int(math.floor(p[2] / step))
        occupancy.add((gx, gy, gz))

    return occupancy


def _check_3d_gap_connectivity(start_2d, end_2d, z_mid, occupancy_set, grid_step_ft=0.50):
    """
    Checks the 6" sparse 3D neighbor connectivity grid along the gap between two colinear segments.
    Returns True if solid 3D point cloud support exists along the gap,
    or False if the gap is an open structural void (e.g. door, window, wall break).
    """
    if not occupancy_set:
        # Without 3D points, allow gaps up to 1.5 ft, reject larger
        gap_d = math.hypot(end_2d[0] - start_2d[0], end_2d[1] - start_2d[1])
        return gap_d <= 1.5

    step = float(grid_step_ft) if grid_step_ft > 0 else 0.50
    dx = end_2d[0] - start_2d[0]
    dy = end_2d[1] - start_2d[1]
    gap_dist = math.hypot(dx, dy)

    if gap_dist <= step:
        return True

    ux = dx / gap_dist
    uy = dy / gap_dist
    num_samples = max(2, int(math.ceil(gap_dist / step)))
    dt = gap_dist / float(num_samples)

    missing_samples = 0
    for i in range(1, num_samples):
        qx = start_2d[0] + i * dt * ux
        qy = start_2d[1] + i * dt * uy
        gx = int(math.floor(qx / step))
        gy = int(math.floor(qy / step))
        gz = int(math.floor(z_mid / step))

        # Check 3x3x3 neighborhood around query voxel
        found = False
        for cx in (-1, 0, 1):
            for cy in (-1, 0, 1):
                for cz in (-1, 0, 1):
                    if (gx + cx, gy + cy, gz + cz) in occupancy_set:
                        found = True
                        break
                if found:
                    break
            if found:
                break

        if not found:
            missing_samples += 1
            if missing_samples >= 2:
                return False

    return True


def _compute_wall_band_persistence_pct(cluster_slice_keys, wall_band_slice_keys, total_non_empty_slices):
    """Computes persistence_pct = slice_count / wall_band_slice_count * 100.0 (clamped 0..100)."""
    if wall_band_slice_keys:
        hits = len(cluster_slice_keys.intersection(wall_band_slice_keys))
        denom = float(len(wall_band_slice_keys))
    else:
        hits = len(cluster_slice_keys)
        denom = float(max(1, total_non_empty_slices))
    if denom <= 0.0:
        return 100.0 if hits > 0 else 0.0
    return round(min(100.0, (float(hits) / denom) * 100.0), 1)


def _deduplicate_averaged_lines(averaged_lines, eff_perp_tol_ft, wall_band_slice_keys, total_non_empty_slices):
    """
    Consolidates duplicate overlapping centerlines belonging to the same physical wall
    (e.g. a paired centerline and an adjacent stray face or shifted duplicate centerline)
    and recomputes slice_count and persistence_pct cleanly.
    """
    if len(averaged_lines) <= 1:
        for line in averaged_lines:
            line.pop("_slice_keys", None)
        return averaged_lines

    ordered = sorted(
        averaged_lines,
        key=lambda l: (
            1 if l.get("is_paired") else 0,
            int(l.get("slice_count", 1)),
            float(l.get("length_ft", 0.0)),
            float(l.get("weight", 0.0))
        ),
        reverse=True
    )

    kept = []
    for cand in ordered:
        c_dx, c_dy = cand["dir"][0], cand["dir"][1]
        c_mx = 0.5 * (cand["start"][0] + cand["end"][0])
        c_my = 0.5 * (cand["start"][1] + cand["end"][1])
        c_t = float(cand.get("thickness_ft", 0.50))
        c_paired = bool(cand.get("is_paired", False))
        c_z_min = float(cand.get("z_min", 0.0))
        c_z_max = float(cand.get("z_max", 0.0))
        c_dom = cand.get("domain", "Walls & Partitions")

        merged_into = None
        for k_line in kept:
            k_dom = k_line.get("domain", "Walls & Partitions")
            if ("MEP" in str(c_dom)) != ("MEP" in str(k_dom)):
                continue

            # Require Z intervals to overlap or be adjacent within 1.5 ft
            k_z_min = float(k_line.get("z_min", 0.0))
            k_z_max = float(k_line.get("z_max", 0.0))
            if max(k_z_min, c_z_min) > min(k_z_max, c_z_max) + 1.5:
                continue

            k_dx, k_dy = k_line["dir"][0], k_line["dir"][1]
            dot = k_dx * c_dx + k_dy * c_dy
            if abs(dot) < 0.995:
                continue

            k_nx, k_ny = -k_dy, k_dx
            k_mx = 0.5 * (k_line["start"][0] + k_line["end"][0])
            k_my = 0.5 * (k_line["start"][1] + k_line["end"][1])
            perp_dist = abs((c_mx - k_mx) * k_nx + (c_my - k_my) * k_ny)

            k_t = float(k_line.get("thickness_ft", 0.50))
            k_paired = bool(k_line.get("is_paired", False))
            if k_paired != c_paired:
                ref_t = k_t if k_paired else c_t
                merge_tol = max(eff_perp_tol_ft, 0.55 * ref_t + 0.12)
            else:
                merge_tol = max(eff_perp_tol_ft, 0.35 * (k_t + c_t))

            if perp_dist > merge_tol:
                continue

            ku1 = k_line["start"][0] * k_dx + k_line["start"][1] * k_dy
            ku2 = k_line["end"][0] * k_dx + k_line["end"][1] * k_dy
            min_ku, max_ku = min(ku1, ku2), max(ku1, ku2)

            cu1 = cand["start"][0] * k_dx + cand["start"][1] * k_dy
            cu2 = cand["end"][0] * k_dx + cand["end"][1] * k_dy
            min_cu, max_cu = min(cu1, cu2), max(cu1, cu2)

            overlap = min(max_ku, max_cu) - max(min_ku, min_cu)
            min_len = max(0.1, min(max_ku - min_ku, max_cu - min_cu))
            if overlap >= 0.30 * min_len or overlap >= 0.8:
                merged_into = k_line
                break

        if merged_into is not None:
            merged_into["segments"].extend(cand.get("segments", []))
            merged_into["segment_count"] = len(merged_into["segments"])
            merged_into["weight"] = round(float(merged_into.get("weight", 0.0)) + float(cand.get("weight", 0.0)), 2)
            merged_into["z_min"] = round(min(float(merged_into.get("z_min", 0.0)), c_z_min), 4)
            merged_into["z_max"] = round(max(float(merged_into.get("z_max", 0.0)), c_z_max), 4)
            merged_into["is_paired"] = bool(merged_into.get("is_paired", False) or c_paired)

            # Expand longitudinal span only when both are paired or candidate is also paired
            if c_paired or not bool(merged_into.get("is_paired", False)):
                k_dx, k_dy = merged_into["dir"][0], merged_into["dir"][1]
                k_nx, k_ny = -k_dy, k_dx
                k_mx = 0.5 * (merged_into["start"][0] + merged_into["end"][0])
                k_my = 0.5 * (merged_into["start"][1] + merged_into["end"][1])
                w_keep = k_mx * k_nx + k_my * k_ny
                ku1 = merged_into["start"][0] * k_dx + merged_into["start"][1] * k_dy
                ku2 = merged_into["end"][0] * k_dx + merged_into["end"][1] * k_dy
                cu1 = cand["start"][0] * k_dx + cand["start"][1] * k_dy
                cu2 = cand["end"][0] * k_dx + cand["end"][1] * k_dy
                u_lo = min(ku1, ku2, cu1, cu2)
                u_hi = max(ku1, ku2, cu1, cu2)
                merged_into["start"] = [round(u_lo * k_dx + w_keep * k_nx, 4), round(u_lo * k_dy + w_keep * k_ny, 4)]
                merged_into["end"] = [round(u_hi * k_dx + w_keep * k_nx, 4), round(u_hi * k_dy + w_keep * k_ny, 4)]
                merged_into["length_ft"] = round(u_hi - u_lo, 4)

            k_keys = merged_into.get("_slice_keys")
            c_keys = cand.get("_slice_keys")
            if k_keys is not None and c_keys is not None:
                k_keys.update(c_keys)
                merged_into["slice_count"] = len(k_keys)
                merged_into["persistence_pct"] = _compute_wall_band_persistence_pct(
                    k_keys, wall_band_slice_keys, total_non_empty_slices
                )
        else:
            kept.append(cand)

    for line in kept:
        line.pop("_slice_keys", None)
    return kept


def average_stacked_lines(slice_results, points, datum=None, perp_tol_in=0.75, grid_step_ft=0.50):
    """
    Sparse 3D Neighbor Connectivity & Z-Stack Colinear Line Averaging.
    Groups colinear centerline segments across stacked slices within perpendicular tolerance
    and checks the 6" sparse 3D neighbor connectivity grid along gaps between them
    so true structural voids are NOT falsely merged.

    Parameters:
    - slice_results: list of slice segment lists, or flat list of centerline segments.
    - points: list of 3D point cloud coordinates [[x, y, z, ...], ...].
    - datum: floor/ceiling datum dict or float.
    - perp_tol_in: perpendicular tolerance in inches (default 0.75" = 0.0625 ft).
    - grid_step_ft: 3D sparse grid step in feet (default 0.50 ft = 6").

    Returns list of averaged line dicts:
    {"start": [sx, sy], "end": [ex, ey], "dir": [dx, dy], "normal": [nx, ny],
     "length_ft": L, "thickness_ft": t, "thickness_in": t_in, "weight": w,
     "z_min": z_min, "z_max": z_max, "is_paired": bool, "domain": domain,
     "slice_count": int, "persistence_pct": float, "segment_count": int, "segments": [...]}
    """
    # 1. Flatten slice results while tracking per-segment slice membership
    all_segments = []
    seg_slice_keys = []
    non_empty_slice_keys = set()
    slice_z_map = {}

    if isinstance(slice_results, list):
        for slice_idx, item in enumerate(slice_results):
            if isinstance(item, list):
                if item:
                    s_key = ("idx", slice_idx)
                    non_empty_slice_keys.add(s_key)
                    slice_z_map[s_key] = float(item[0].get("z_mid", 0.0))
                    for s in item:
                        all_segments.append(s)
                        seg_slice_keys.append(s_key)
            elif isinstance(item, dict):
                if "segments" in item:
                    segs = item["segments"]
                    if segs:
                        s_key = ("idx", slice_idx)
                        non_empty_slice_keys.add(s_key)
                        slice_z_map[s_key] = float(item.get("z_mid", segs[0].get("z_mid", 0.0)))
                        for s in segs:
                            all_segments.append(s)
                            seg_slice_keys.append(s_key)
                elif "centerlines" in item:
                    segs = item["centerlines"]
                    if segs:
                        s_key = ("idx", slice_idx)
                        non_empty_slice_keys.add(s_key)
                        slice_z_map[s_key] = float(item.get("z_mid", segs[0].get("z_mid", 0.0)))
                        for s in segs:
                            all_segments.append(s)
                            seg_slice_keys.append(s_key)
                elif "start" in item and "end" in item:
                    zm = float(item.get("z_mid", 0.0))
                    s_key = ("z", round(zm, 3))
                    non_empty_slice_keys.add(s_key)
                    slice_z_map[s_key] = zm
                    all_segments.append(item)
                    seg_slice_keys.append(s_key)
    elif isinstance(slice_results, dict):
        segs = slice_results.get("segments") or slice_results.get("centerlines") or []
        for s in segs:
            zm = float(s.get("z_mid", 0.0))
            s_key = ("z", round(zm, 3))
            non_empty_slice_keys.add(s_key)
            slice_z_map[s_key] = zm
            all_segments.append(s)
            seg_slice_keys.append(s_key)

    if not all_segments:
        return []

    total_non_empty_slices = len(non_empty_slice_keys)

    # Determine wall-band slice keys for persistence_pct calculation
    if isinstance(datum, dict):
        z_floor_wb = float(datum.get("floor_z", datum.get("z_floor", datum.get("base_elevation", 0.0))))
        z_ceil_wb = float(datum.get("ceiling_z", datum.get("z_ceiling", datum.get("top_elevation", z_floor_wb + 10.0))))
        if z_ceil_wb <= z_floor_wb:
            z_ceil_wb = z_floor_wb + 10.0
        wall_band_slice_keys = set(
            k for k, zm in slice_z_map.items()
            if (z_floor_wb - 0.2) <= zm <= (z_ceil_wb + 0.2)
        )
        if not wall_band_slice_keys:
            wall_band_slice_keys = set(non_empty_slice_keys)
    else:
        wall_band_slice_keys = set(non_empty_slice_keys)

    # 2. Build 6" sparse 3D occupancy set from point cloud
    occupancy_set = _build_spatial_occupancy_set(points, grid_step_ft=grid_step_ft)

    # Effective clustering perpendicular tolerance (minimum 3.0 in = 0.25 ft)
    eff_perp_tol_ft = max(float(perp_tol_in) / 12.0, 0.25)
    n = len(all_segments)

    # Disjoint Set Union (Union-Find) for colinear clustering
    parent = list(range(n))

    def find(i):
        path = []
        while parent[i] != i:
            path.append(i)
            i = parent[i]
        for node in path:
            parent[node] = i
        return i

    def union(i, j):
        root_i = find(i)
        root_j = find(j)
        if root_i != root_j:
            parent[root_j] = root_i

    # Test pair-wise colinear merge compatibility
    for i in range(n):
        s1 = all_segments[i]
        d1 = s1["dir"]
        m1x = 0.5 * (s1["start"][0] + s1["end"][0])
        m1y = 0.5 * (s1["start"][1] + s1["end"][1])
        for j in range(i + 1, n):
            s2 = all_segments[j]
            d2 = s2["dir"]

            dot = d1[0] * d2[0] + d1[1] * d2[1]
            if abs(dot) < 0.995:
                continue

            dx, dy = d1[0], d1[1]
            nx, ny = -dy, dx

            w1 = m1x * nx + m1y * ny
            m2x = 0.5 * (s2["start"][0] + s2["end"][0])
            m2y = 0.5 * (s2["start"][1] + s2["end"][1])
            w2 = m2x * nx + m2y * ny
            perp_diff = abs(w2 - w1)

            is_p1 = bool(s1.get("is_paired", False))
            is_p2 = bool(s2.get("is_paired", False))
            if is_p1 != is_p2:
                paired_seg = s1 if is_p1 else s2
                t_ft = float(paired_seg.get("thickness_ft", 0.50))
                allowed_perp = max(eff_perp_tol_ft, 0.5 * t_ft + 0.10)
            else:
                allowed_perp = eff_perp_tol_ft

            if perp_diff > allowed_perp:
                continue

            # Longitudinal bounds
            u1_a = s1["start"][0] * dx + s1["start"][1] * dy
            u1_b = s1["end"][0] * dx + s1["end"][1] * dy
            min_u1, max_u1 = min(u1_a, u1_b), max(u1_a, u1_b)

            u2_a = s2["start"][0] * dx + s2["start"][1] * dy
            u2_b = s2["end"][0] * dx + s2["end"][1] * dy
            min_u2, max_u2 = min(u2_a, u2_b), max(u2_a, u2_b)

            # Check longitudinal overlap vs gap
            if max_u1 < min_u2:
                gap = min_u2 - max_u1
                gap_start = [max_u1 * dx + w1 * nx, max_u1 * dy + w1 * ny]
                gap_end = [min_u2 * dx + w2 * nx, min_u2 * dy + w2 * ny]
            elif max_u2 < min_u1:
                gap = min_u1 - max_u2
                gap_start = [max_u2 * dx + w2 * nx, max_u2 * dy + w2 * ny]
                gap_end = [min_u1 * dx + w1 * nx, min_u1 * dy + w1 * ny]
            else:
                gap = 0.0

            z_mid = 0.5 * (s1.get("z_mid", 0.0) + s2.get("z_mid", 0.0))

            if gap <= grid_step_ft:
                # Contiguous or overlapping
                union(i, j)
            else:
                # Separated by gap: check 6" sparse 3D neighbor connectivity grid
                if _check_3d_gap_connectivity(gap_start, gap_end, z_mid, occupancy_set, grid_step_ft=grid_step_ft):
                    union(i, j)

    # 3. Assemble clusters
    clusters = defaultdict(list)
    for idx in range(n):
        clusters[find(idx)].append(idx)

    averaged_lines = []
    for root_id, idx_list in clusters.items():
        group = [all_segments[k] for k in idx_list]
        cluster_slice_keys = set(seg_slice_keys[k] for k in idx_list)
        slice_count = len(cluster_slice_keys)
        pers_pct = _compute_wall_band_persistence_pct(
            cluster_slice_keys, wall_band_slice_keys, total_non_empty_slices
        )
        domain = group[0].get("domain", "Walls & Partitions")
        any_paired = any(s.get("is_paired", False) for s in group)

        if len(group) == 1:
            s = group[0]
            sx, sy, ex, ey, sdx, sdy, seg_len = _snap_segment_endpoints_orthogonal(
                s["start"][0], s["start"][1], s["end"][0], s["end"][1], tol_deg=4.0
            )
            if total_non_empty_slices > 2 and slice_count < 2 and seg_len < 3.0:
                continue
            snx, sny = -sdy, sdx
            raw_t = s.get("thickness_ft", 0.50)
            snapped_t_in = snap_thickness_to_nominal_in(raw_t * 12.0, domain=domain)
            averaged_lines.append({
                "start": [round(sx, 4), round(sy, 4)],
                "end": [round(ex, 4), round(ey, 4)],
                "dir": [round(sdx, 4), round(sdy, 4)],
                "normal": [round(snx, 4), round(sny, 4)],
                "length_ft": round(seg_len, 4),
                "thickness_ft": round(snapped_t_in / 12.0, 4),
                "thickness_in": round(snapped_t_in, 2),
                "weight": round(s.get("weight", 1.0), 2),
                "z_min": round(s.get("z_mid", 0.0), 4),
                "z_max": round(s.get("z_mid", 0.0), 4),
                "is_paired": any_paired,
                "domain": domain,
                "slice_count": slice_count,
                "persistence_pct": pers_pct,
                "segment_count": 1,
                "segments": group,
                "_slice_keys": cluster_slice_keys
            })
            continue

        # Density-weighted average direction, orthogonally snapped within 4.0 deg
        ref_d = group[0]["dir"]
        total_w = sum(max(0.1, s.get("weight", 1.0) * s.get("length_ft", 1.0)) for s in group)

        sum_dx = 0.0
        sum_dy = 0.0

        for s in group:
            w_i = max(0.1, s.get("weight", 1.0) * s.get("length_ft", 1.0))
            dot = s["dir"][0] * ref_d[0] + s["dir"][1] * ref_d[1]
            sgn = 1.0 if dot >= 0.0 else -1.0
            sum_dx += s["dir"][0] * sgn * w_i
            sum_dy += s["dir"][1] * sgn * w_i

        hyp = math.hypot(sum_dx, sum_dy)
        if hyp > 1e-9:
            avg_dx, avg_dy = sum_dx / hyp, sum_dy / hyp
        else:
            avg_dx, avg_dy = ref_d[0], ref_d[1]

        avg_dx, avg_dy = _snap_orthogonal_dir(avg_dx, avg_dy, tol_deg=4.0)
        avg_nx, avg_ny = -avg_dy, avg_dx

        # Median perpendicular offset across stacked segments in cluster
        # (prefer paired centerlines when present so stray single-face segments do not bias center)
        paired_offsets = []
        all_offsets = []
        for s in group:
            mid_x = 0.5 * (s["start"][0] + s["end"][0])
            mid_y = 0.5 * (s["start"][1] + s["end"][1])
            perp_val = mid_x * avg_nx + mid_y * avg_ny
            all_offsets.append(perp_val)
            if s.get("is_paired"):
                paired_offsets.append(perp_val)

        offset_src = paired_offsets if paired_offsets else all_offsets
        sorted_offsets = sorted(offset_src)
        median_perp = sorted_offsets[len(sorted_offsets) // 2]

        # Median thickness (prefer paired observations when available)
        paired_t_vals = [s.get("thickness_ft", 0.50) for s in group if s.get("is_paired")]
        t_candidates = sorted(paired_t_vals if paired_t_vals else [s.get("thickness_ft", 0.50) for s in group])
        raw_t = t_candidates[len(t_candidates) // 2]
        snapped_t_in = snap_thickness_to_nominal_in(raw_t * 12.0, domain=domain)
        snapped_t_ft = snapped_t_in / 12.0

        # Project cluster's full extent [t_min, t_max] onto the median line
        u_vals = []
        for s in group:
            u_vals.append(s["start"][0] * avg_dx + s["start"][1] * avg_dy)
            u_vals.append(s["end"][0] * avg_dx + s["end"][1] * avg_dy)

        t_min = min(u_vals)
        t_max = max(u_vals)
        seg_len = t_max - t_min

        if total_non_empty_slices > 2 and slice_count < 2 and seg_len < 3.0:
            continue

        sx = t_min * avg_dx + median_perp * avg_nx
        sy = t_min * avg_dy + median_perp * avg_ny
        ex = t_max * avg_dx + median_perp * avg_nx
        ey = t_max * avg_dy + median_perp * avg_ny

        z_vals = [s.get("z_mid", 0.0) for s in group]
        z_min = min(z_vals)
        z_max = max(z_vals)

        averaged_lines.append({
            "start": [round(sx, 4), round(sy, 4)],
            "end": [round(ex, 4), round(ey, 4)],
            "dir": [round(avg_dx, 4), round(avg_dy, 4)],
            "normal": [round(avg_nx, 4), round(avg_ny, 4)],
            "length_ft": round(seg_len, 4),
            "thickness_ft": round(snapped_t_ft, 4),
            "thickness_in": round(snapped_t_in, 2),
            "weight": round(total_w, 2),
            "z_min": round(z_min, 4),
            "z_max": round(z_max, 4),
            "is_paired": any_paired,
            "domain": domain,
            "slice_count": slice_count,
            "persistence_pct": pers_pct,
            "segment_count": len(group),
            "segments": group,
            "_slice_keys": cluster_slice_keys
        })

    return _deduplicate_averaged_lines(
        averaged_lines,
        eff_perp_tol_ft,
        wall_band_slice_keys,
        total_non_empty_slices
    )


# =============================================================================
# REQUIREMENT 4: Z-PERSISTENCE PROFILING & AUTOMATIC OPENING CLASSIFICATION
# =============================================================================

def classify_openings_from_z_profile(averaged_lines, datum=None, slice_manifest=None):
    """
    Z-Persistence Profiling & Automatic Opening Classification.
    Tracks Z-persistence along each averaged line across slices from z_floor to z_ceiling:
    - persistence_pct: % of wall-band slices containing support along the line.
    - Door: Void at Z_floor + 4'-0", solid wall header above Z_floor + 7'-0".
    - Window: Solid sill below Z_floor + 2'-6", void at Z_floor + 4'-0", solid header above Z_floor + 7'-0".
    - Curtainwall: Periodic mullion clusters (36"-72" o.c.) at 4'-0" without continuous drywall face.

    Returns OpeningClassificationResult(averaged_lines, openings).
    """
    if not averaged_lines:
        return OpeningClassificationResult([], [])

    # 1. Parse floor & ceiling elevations from datum
    z_floor = 0.0
    z_ceiling = 10.0

    if isinstance(datum, dict):
        z_floor = float(datum.get("floor_z", datum.get("z_floor", datum.get("base_elevation", 0.0))))
        z_ceiling = float(datum.get("ceiling_z", datum.get("z_ceiling", datum.get("top_elevation", z_floor + 10.0))))
    elif datum is not None and isinstance(datum, (int, float)):
        z_floor = float(datum)
        z_ceiling = z_floor + 10.0
    else:
        all_z_min = [l.get("z_min", 0.0) for l in averaged_lines]
        all_z_max = [l.get("z_max", 10.0) for l in averaged_lines]
        if all_z_min and all_z_max:
            z_floor = min(all_z_min)
            z_ceiling = max(all_z_max)

    if z_ceiling <= z_floor:
        z_ceiling = z_floor + 10.0

    # 2. Extract wall-band slices from slice_manifest
    slices = []
    if isinstance(slice_manifest, dict):
        slices = slice_manifest.get("slices", [])
    elif isinstance(slice_manifest, list):
        slices = slice_manifest

    wall_slices = [
        s for s in slices
        if (z_floor - 0.2) <= float(s.get("z_mid", s.get("z", 0.0))) <= (z_ceiling + 0.2)
        and s.get("domain", "") != "Floor / Slab"
        and s.get("point_count", 6) >= 6
    ]
    wall_slice_z = sorted(list(set(round(float(s.get("z_mid", s.get("z", 0.0))), 3) for s in wall_slices)))

    all_openings = []

    for line_idx, line in enumerate(averaged_lines):
        sx, sy = line["start"]
        ex, ey = line["end"]
        dx, dy = line["dir"]
        length_ft = line["length_ft"]
        constituents = line.get("segments", [])

        # Overall Z-persistence
        line_z_set = set(round(float(s.get("z_mid", 0.0)), 3) for s in constituents)
        if wall_slice_z:
            pers_pct = (len(line_z_set.intersection(wall_slice_z)) / float(len(wall_slice_z))) * 100.0
        else:
            pers_pct = 100.0 if line_z_set else 0.0
        line["persistence_pct"] = round(pers_pct, 1)

        # 3. Discretize wall into 0.5 ft bins along length
        bin_w = 0.50
        nbins = max(1, int(math.ceil(length_ft / bin_w)))
        bin_z_support = [set() for _ in range(nbins)]

        for s in constituents:
            sz = round(float(s.get("z_mid", 0.0)), 3)
            u1 = (s["start"][0] - sx) * dx + (s["start"][1] - sy) * dy
            u2 = (s["end"][0] - sx) * dx + (s["end"][1] - sy) * dy
            min_u, max_u = min(u1, u2), max(u1, u2)
            for b in range(nbins):
                u_mid = (b + 0.5) * bin_w
                if (min_u - 0.05) <= u_mid <= (max_u + 0.05):
                    bin_z_support[b].add(sz)

        # 4. Check Curtainwall: Periodic mullion clusters (36"-72" o.c.) at 4'-0"
        # Body aperture band: z_floor + 3.0 to z_floor + 5.5
        body_bins = [
            b for b in range(nbins)
            if any((z_floor + 3.0) <= z <= (z_floor + 5.5) for z in bin_z_support[b])
        ]

        is_curtainwall = False
        if body_bins and len(body_bins) < nbins:
            clusters = []
            curr_cluster = [body_bins[0]]
            for b in body_bins[1:]:
                if b == curr_cluster[-1] + 1:
                    curr_cluster.append(b)
                else:
                    clusters.append(curr_cluster)
                    curr_cluster = [b]
            clusters.append(curr_cluster)

            if len(clusters) >= 3:
                all_narrow = all(len(c) * bin_w <= 1.5 for c in clusters)
                spacings = []
                for ci in range(len(clusters) - 1):
                    mid1 = (clusters[ci][0] + clusters[ci][-1] + 1) * 0.5 * bin_w
                    mid2 = (clusters[ci + 1][0] + clusters[ci + 1][-1] + 1) * 0.5 * bin_w
                    spacings.append(mid2 - mid1)
                # 36" to 72" on center = 3.0 to 6.0 ft
                if all_narrow and spacings and all(2.8 <= sp <= 6.2 for sp in spacings):
                    is_curtainwall = True

        line["wall_type"] = "Curtainwall" if is_curtainwall else "Basic Wall"

        # 5. Detect Door and Window Openings
        # Identify contiguous intervals of bins where body support is missing (void at 4'-0")
        line_openings = []
        in_void = False
        v_start = 0

        for b in range(nbins):
            has_body = any((z_floor + 3.0) <= z <= (z_floor + 5.5) for z in bin_z_support[b])
            if not has_body:
                if not in_void:
                    in_void = True
                    v_start = b
            else:
                if in_void:
                    in_void = False
                    v_end = b - 1
                    op_w = (v_end - v_start + 1) * bin_w
                    if 1.5 <= op_w <= 12.0:
                        sill_cnt = sum(
                            1 for bi in range(v_start, v_end + 1)
                            if any(z <= (z_floor + 2.5) for z in bin_z_support[bi])
                        )
                        hdr_cnt = sum(
                            1 for bi in range(v_start, v_end + 1)
                            if any(z >= (z_floor + 7.0) for z in bin_z_support[bi])
                        )
                        if hdr_cnt >= max(1, int((v_end - v_start + 1) * 0.25)):
                            is_window = sill_cnt >= max(1, int((v_end - v_start + 1) * 0.35))
                            op_type = "Window" if is_window else "Door"
                            sill_h = 2.5 if is_window else 0.0
                            hdr_h = 7.0
                            op_u_start = v_start * bin_w
                            op_u_end = (v_end + 1) * bin_w
                            op_u_mid = 0.5 * (op_u_start + op_u_end)
                            op_sx = sx + op_u_start * dx
                            op_sy = sy + op_u_start * dy
                            op_ex = sx + op_u_end * dx
                            op_ey = sy + op_u_end * dy
                            op_cx = sx + op_u_mid * dx
                            op_cy = sy + op_u_mid * dy

                            opening_entry = {
                                "type": op_type,
                                "host_wall_index": line_idx,
                                "start": [round(op_sx, 4), round(op_sy, 4)],
                                "end": [round(op_ex, 4), round(op_ey, 4)],
                                "center": [
                                    round(op_cx, 4),
                                    round(op_cy, 4),
                                    round(z_floor + (sill_h + hdr_h) * 0.5, 4)
                                ],
                                "width_ft": round(op_w, 3),
                                "height_ft": round(hdr_h - sill_h, 3),
                                "sill_height_ft": round(sill_h, 3),
                                "header_height_ft": round(hdr_h, 3),
                                "elevation_ft": round(z_floor + sill_h, 3)
                            }
                            line_openings.append(opening_entry)
                            all_openings.append(opening_entry)

        if in_void:
            v_end = nbins - 1
            op_w = (v_end - v_start + 1) * bin_w
            if 1.5 <= op_w <= 12.0:
                sill_cnt = sum(
                    1 for bi in range(v_start, v_end + 1)
                    if any(z <= (z_floor + 2.5) for z in bin_z_support[bi])
                )
                hdr_cnt = sum(
                    1 for bi in range(v_start, v_end + 1)
                    if any(z >= (z_floor + 7.0) for z in bin_z_support[bi])
                )
                if hdr_cnt >= max(1, int((v_end - v_start + 1) * 0.25)):
                    is_window = sill_cnt >= max(1, int((v_end - v_start + 1) * 0.35))
                    op_type = "Window" if is_window else "Door"
                    sill_h = 2.5 if is_window else 0.0
                    hdr_h = 7.0
                    op_u_start = v_start * bin_w
                    op_u_end = (v_end + 1) * bin_w
                    op_u_mid = 0.5 * (op_u_start + op_u_end)
                    op_sx = sx + op_u_start * dx
                    op_sy = sy + op_u_start * dy
                    op_ex = sx + op_u_end * dx
                    op_ey = sy + op_u_end * dy
                    op_cx = sx + op_u_mid * dx
                    op_cy = sy + op_u_mid * dy

                    opening_entry = {
                        "type": op_type,
                        "host_wall_index": line_idx,
                        "start": [round(op_sx, 4), round(op_sy, 4)],
                        "end": [round(op_ex, 4), round(op_ey, 4)],
                        "center": [
                            round(op_cx, 4),
                            round(op_cy, 4),
                            round(z_floor + (sill_h + hdr_h) * 0.5, 4)
                        ],
                        "width_ft": round(op_w, 3),
                        "height_ft": round(hdr_h - sill_h, 3),
                        "sill_height_ft": round(sill_h, 3),
                        "header_height_ft": round(hdr_h, 3),
                        "elevation_ft": round(z_floor + sill_h, 3)
                    }
                    line_openings.append(opening_entry)
                    all_openings.append(opening_entry)

        line["openings"] = line_openings

    return OpeningClassificationResult(averaged_lines, all_openings)


# =============================================================================
# REQUIREMENT 5: TOP-LEVEL CONVENIENCE ENTRY POINT
# =============================================================================

def _classify_vertical_segment(seg, datum):
    """
    Classifies a 2D (u, Z) segment extracted from a vertical cross-section slice
    into architectural/MEP categories based on orientation and Z elevation.
    """
    dx = float(seg["dir"][0])
    dy = float(seg["dir"][1])
    z_mid = 0.5 * (float(seg["start"][1]) + float(seg["end"][1]))

    if abs(dy) >= abs(dx) and abs(dy) >= 0.85:
        orientation = "vertical"
        kind = "Wall Edge"
    elif abs(dx) > abs(dy) and abs(dx) >= 0.85:
        orientation = "horizontal"
        z_floor = datum.get("z_floor", 0.0) if isinstance(datum, dict) else 0.0
        z_ceil = datum.get("z_ceiling", z_floor + 10.0) if isinstance(datum, dict) else 10.0
        if abs(z_mid - z_floor) <= 0.65:
            kind = "Floor / Slab"
        elif abs(z_mid - z_ceil) <= 0.65:
            kind = "Ceiling / Soffit"
        elif z_mid > (z_ceil + 0.50):
            kind = "MEP / Duct"
        else:
            kind = "Horizontal Edge"
    else:
        orientation = "angled"
        kind = "Sloped / Brace"

    return orientation, kind


def _build_active_cells_from_points_2d(pts_2d, meta_uv):
    """Fallback sparse rasterizer if a vertical slice lacks grid/active_cells/png_path."""
    origin_u = float(meta_uv.get("origin_x", 0.0))
    origin_v = float(meta_uv.get("origin_y", 0.0))
    px_per_ft = float(meta_uv.get("px_per_ft", 24.0))
    width = int(meta_uv.get("width", 0))
    height = int(meta_uv.get("height", 0))
    if not pts_2d or width <= 0 or height <= 0 or px_per_ft <= 0.0:
        return {}
    counts = {}
    for pt in pts_2d:
        col = int(math.floor((float(pt[0]) - origin_u) * px_per_ft))
        row = int(math.floor((float(pt[1]) - origin_v) * px_per_ft))
        if 0 <= col < width and 0 <= row < height:
            flat_idx = row * width + col
            counts[flat_idx] = counts.get(flat_idx, 0) + 1
    if not counts:
        return {}
    max_c = float(max(counts.values()))
    inv = 255.0 / max(1.0, max_c)
    active = {}
    for k, c in counts.items():
        val = int(c * inv + 0.5)
        active[k] = 255 if val > 255 else val
    return active


def extract_vertical_axis_lines(vertical_slices, grid_meta=None, sigma=1.0, min_length_ft=1.8):
    """
    Extracts continuous 2D (u, Z) line segments and parallel paired overlays
    from X or Y vertical cross-section MRI slices (e.g. vertical wall edges
    and horizontal floor/ceiling/duct soffit lines).

    Parameters:
    - vertical_slices: list of vertical slice dicts (or dict {"slices": [...]})
    - grid_meta: fallback grid_meta dict if slice lacks per-slice grid_meta
    - sigma: Gaussian blur sigma (default 1.0)
    - min_length_ft: minimum segment length in feet (default 1.8)

    Returns dict mapping slice_id -> {"segments": [...], "paired": [...]}
    """
    slices = []
    if isinstance(vertical_slices, dict):
        slices = vertical_slices.get("slices", [])
    elif isinstance(vertical_slices, list):
        slices = vertical_slices

    per_slice_overlays = {}
    for idx, s_entry in enumerate(slices):
        sid = s_entry.get("slice_id", "VERT_{0:03d}".format(idx + 1))
        if s_entry.get("point_count", 0) < 6:
            per_slice_overlays[sid] = {"segments": [], "paired": []}
            continue

        s_meta = s_entry.get("grid_meta") or grid_meta or {}
        meta_uv = {
            "origin_x": float(s_meta.get("origin_u", s_meta.get("origin_x", s_meta.get("min_x", 0.0)))),
            "origin_y": float(s_meta.get("origin_v", s_meta.get("origin_y", s_meta.get("min_y", 0.0)))),
            "px_per_ft": float(s_meta.get("px_per_ft", s_meta.get("pixels_per_foot", 24.0))),
            "width": int(s_meta.get("width", s_meta.get("img_w", 0))),
            "height": int(s_meta.get("height", s_meta.get("img_h", 0)))
        }

        work_entry = s_entry
        if (s_entry.get("grid") is None and
                s_entry.get("active_cells") is None and
                not s_entry.get("png_path") and
                s_entry.get("points_2d")):
            work_entry = dict(s_entry)
            work_entry["active_cells"] = _build_active_cells_from_points_2d(
                s_entry["points_2d"], meta_uv
            )
            work_entry["grid"] = bytearray(1)

        raw_segs = extract_slice_segments(
            work_entry,
            meta_uv,
            sigma=sigma,
            min_length_ft=min_length_ft
        )

        datum = s_entry.get("datum") or {}
        seg_overlays = []
        vert_segs = []
        horiz_segs = []

        for seg in raw_segs:
            sx, sy, ex, ey, sdx, sdy, slen = _snap_segment_endpoints_orthogonal(
                seg["start"][0], seg["start"][1], seg["end"][0], seg["end"][1], tol_deg=4.0
            )
            snx, sny = -sdy, sdx
            snapped_seg = dict(seg)
            snapped_seg["start"] = [round(sx, 4), round(sy, 4)]
            snapped_seg["end"] = [round(ex, 4), round(ey, 4)]
            snapped_seg["dir"] = [round(sdx, 4), round(sdy, 4)]
            snapped_seg["normal"] = [round(snx, 4), round(sny, 4)]
            snapped_seg["length_ft"] = round(slen, 4)

            orientation, kind = _classify_vertical_segment(snapped_seg, datum)
            seg_overlays.append({
                "start": [snapped_seg["start"][0], snapped_seg["start"][1]],
                "end": [snapped_seg["end"][0], snapped_seg["end"][1]],
                "length_ft": snapped_seg.get("length_ft", 0.0),
                "orientation": orientation,
                "kind": kind
            })
            if orientation == "vertical":
                vert_segs.append(snapped_seg)
            else:
                horiz_segs.append(snapped_seg)

        paired_vert = pair_dual_face_segments(
            vert_segs, domain="Walls & Partitions", angle_tol_deg=2.5
        )
        paired_horiz = pair_dual_face_segments(
            horiz_segs, domain="MEP Ducts & Plenum", angle_tol_deg=2.5
        )

        paired_overlays = []
        for p_seg in paired_vert:
            paired_overlays.append({
                "start": [p_seg["start"][0], p_seg["start"][1]],
                "end": [p_seg["end"][0], p_seg["end"][1]],
                "thickness_in": round(float(p_seg.get("thickness_ft", 0.5)) * 12.0, 2),
                "is_paired": bool(p_seg.get("is_paired", False)),
                "orientation": "vertical",
                "kind": "Wall"
            })
        for p_seg in paired_horiz:
            _, h_kind = _classify_vertical_segment(p_seg, datum)
            paired_overlays.append({
                "start": [p_seg["start"][0], p_seg["start"][1]],
                "end": [p_seg["end"][0], p_seg["end"][1]],
                "thickness_in": round(float(p_seg.get("thickness_ft", 1.0)) * 12.0, 2),
                "is_paired": bool(p_seg.get("is_paired", False)),
                "orientation": "horizontal",
                "kind": h_kind
            })

        per_slice_overlays[sid] = {
            "segments": seg_overlays,
            "paired": paired_overlays
        }

    return per_slice_overlays


def run_line_averaging(slice_manifest, points, datum=None, major_walls_only=True, **kwargs):
    """
    Top-Level Convenience Entry Point for Module B.
    Runs extract_slice_segments + pair_dual_face_segments per slice in slice_manifest,
    then average_stacked_lines and classify_openings_from_z_profile.

    Parameters:
    - slice_manifest: list of slice entries or dict {"slices": [...], "grid_meta": {...}}
    - points: list of 3D point cloud coordinates [[x, y, z, ...], ...]
    - datum: optional datum dict or float
    - major_walls_only: when True (default), filters averaged_lines to keep major structural walls
                        (persistence_pct >= 35.0 and (length_ft >= 3.0 or is_paired))
    - kwargs: optional overrides for sigma, min_length_ft, angle_tol_deg, perp_tol_in, grid_step_ft

    Returns dict:
    {"averaged_lines": [...], "openings": [...], "slice_segment_count": int, "per_slice_overlays": {...}}
    """
    sigma = float(kwargs.get("sigma", 1.0))
    min_length_ft = float(kwargs.get("min_length_ft", 1.8))
    angle_tol_deg = float(kwargs.get("angle_tol_deg", 2.0))
    perp_tol_in = float(kwargs.get("perp_tol_in", 0.75))
    grid_step_ft = float(kwargs.get("grid_step_ft", 0.50))
    major_walls_only = bool(kwargs.get("major_walls_only", major_walls_only))

    slices = []
    global_grid_meta = {}
    if isinstance(slice_manifest, dict):
        slices = slice_manifest.get("slices", [])
        global_grid_meta = slice_manifest.get("grid_meta", {})
        if datum is None:
            datum = slice_manifest.get("datum")
    elif isinstance(slice_manifest, list):
        slices = slice_manifest

    all_paired_slices = []
    per_slice_overlays = {}
    total_raw_segment_count = 0

    for idx, s_entry in enumerate(slices):
        sid = s_entry.get("slice_id", "SLICE_{0:03d}".format(idx + 1))
        if s_entry.get("point_count", 0) < 15:
            per_slice_overlays[sid] = {"segments": [], "paired": []}
            continue
        domain = s_entry.get("domain", "Walls & Partitions")
        if domain == "Floor / Slab":
            per_slice_overlays[sid] = {"segments": [], "paired": []}
            continue
        grid_meta = s_entry.get("grid_meta", global_grid_meta)

        # 1. Gaussian Smoothing & Vectorization
        raw_segs = extract_slice_segments(
            s_entry,
            grid_meta,
            sigma=sigma,
            min_length_ft=min_length_ft
        )
        total_raw_segment_count += len(raw_segs)

        # 2. Dual-Face Pairing
        paired_segs = pair_dual_face_segments(
            raw_segs,
            domain=domain,
            angle_tol_deg=angle_tol_deg
        )
        all_paired_slices.append(paired_segs)

        per_slice_overlays[sid] = {
            "segments": [
                {
                    "start": [seg["start"][0], seg["start"][1]],
                    "end": [seg["end"][0], seg["end"][1]],
                    "length_ft": seg.get("length_ft", 0.0)
                }
                for seg in raw_segs
            ],
            "paired": [
                {
                    "start": [p_seg["start"][0], p_seg["start"][1]],
                    "end": [p_seg["end"][0], p_seg["end"][1]],
                    "thickness_in": round(float(p_seg.get("thickness_ft", 0.5)) * 12.0, 2),
                    "is_paired": bool(p_seg.get("is_paired", False))
                }
                for p_seg in paired_segs
            ]
        }

    # 3. Sparse 3D Neighbor Connectivity & Z-Stack Line Averaging
    averaged_lines = average_stacked_lines(
        all_paired_slices,
        points,
        datum=datum,
        perp_tol_in=perp_tol_in,
        grid_step_ft=grid_step_ft
    )

    # 4. Z-Persistence Profiling & Automatic Opening Classification
    classified_lines, openings = classify_openings_from_z_profile(
        averaged_lines,
        datum=datum,
        slice_manifest=slices
    )

    # 5. Major Walls Filter (remove low-persistence clutter / short noise stubs)
    if major_walls_only and classified_lines:
        kept_indices = {}
        filtered_lines = []
        for old_idx, ln in enumerate(classified_lines):
            pers = float(ln.get("persistence_pct", 0.0) or 0.0)
            length_ft = float(ln.get("length_ft", 0.0) or 0.0)
            is_paired = bool(ln.get("is_paired", False))
            if pers >= 35.0 and (length_ft >= 3.0 or is_paired):
                kept_indices[old_idx] = len(filtered_lines)
                filtered_lines.append(ln)
        filtered_openings = []
        for op in openings:
            old_hi = op.get("host_wall_index")
            if old_hi in kept_indices:
                op_copy = dict(op)
                op_copy["host_wall_index"] = kept_indices[old_hi]
                filtered_openings.append(op_copy)
        classified_lines = filtered_lines
        openings = filtered_openings

    return {
        "averaged_lines": classified_lines,
        "openings": openings,
        "slice_segment_count": total_raw_segment_count,
        "per_slice_overlays": per_slice_overlays
    }


def extract_lines_from_gpu_milestone_pngs(
    gpu_milestones,
    datum=None,
    mask_rects=None,
    reference_cut_ft=4.0,
    tile_px=512,
    overlap_px=48,
    min_length_ft=2.5,
    gap_tol_ft=2.5
):
    """
    Extracts crisp full-length wall/duct segments directly from Revit GPU-rendered
    milestone PNGs using tiled OpenCV MORPH_CLOSE + LSD + colinear line-growing.

    IronPython 2.7 compatible (no f-strings, no Python 3 type annotations).
    """
    if not gpu_milestones:
        return {
            "averaged_lines": [],
            "openings": [],
            "per_milestone_overlays": {}
        }

    z_floor = 0.0
    if isinstance(datum, dict):
        try:
            z_floor = float(datum.get("z_floor", datum.get("z_floor_ft", datum.get("base_elevation", 0.0))) or 0.0)
        except (ValueError, TypeError):
            z_floor = 0.0
    elif datum is not None and isinstance(datum, (int, float)):
        z_floor = float(datum)

    norm_masks = []
    if mask_rects:
        for mr in mask_rects:
            if mr and len(mr) >= 4:
                try:
                    x0, x1 = float(mr[0]), float(mr[1])
                    y0, y1 = float(mr[2]), float(mr[3])
                    norm_masks.append((min(x0, x1), max(x0, x1), min(y0, y1), max(y0, y1)))
                except (ValueError, TypeError):
                    continue

    t_px = max(64, int(tile_px or 512))
    ov_px = max(0, min(t_px // 2, int(overlap_px if overlap_px is not None else 48)))
    step_px = max(1, t_px - ov_px)
    min_len_f = float(min_length_ft or 2.5)
    gap_tol_f = float(gap_tol_ft if gap_tol_ft is not None else 2.5)

    all_paired_slices = []
    milestone_slice_entries = []
    per_milestone_overlays = {}

    lsd = _get_cv2_lsd() if (HAS_CV2 and HAS_NUMPY) else None
    kernel_5 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5)) if (HAS_CV2 and HAS_NUMPY) else None

    for gm in gpu_milestones:
        if not isinstance(gm, dict):
            continue
        png_path = gm.get("png_path")
        if not png_path or not os.path.isfile(png_path):
            continue

        grid_meta = gm.get("grid_meta") or gm.get("gpu_grid_meta") or {}
        origin_x = float(grid_meta.get("origin_x", grid_meta.get("min_x", 0.0)) or 0.0)
        origin_y = float(grid_meta.get("origin_y", grid_meta.get("min_y", 0.0)) or 0.0)
        px_per_ft = float(grid_meta.get("px_per_ft", grid_meta.get("pixels_per_foot", 24.0)) or 24.0)
        if px_per_ft <= 0.0:
            px_per_ft = 24.0
        inv_ppf = 1.0 / px_per_ft
        y_top_down = bool(gm.get("y_top_down", grid_meta.get("y_top_down", True)))

        elev_above = gm.get("elev_above_floor_ft")
        if elev_above is not None:
            elev_above = float(elev_above)
            z_mid = z_floor + elev_above
        else:
            z_mid = float(gm.get("z_mid", z_floor + float(reference_cut_ft or 4.0)))
            elev_above = z_mid - z_floor
        elev_key = round(float(elev_above), 4)

        raw_segments = []

        if HAS_CV2 and HAS_NUMPY and lsd is not None:
            img = cv2.imread(png_path, cv2.IMREAD_COLOR)
            if img is None:
                continue
            img_h, img_w = img.shape[:2]
            if img_h < 2 or img_w < 2:
                continue
            meta_h = int(grid_meta.get("height") or img_h)

            corners = np.array([
                img[0, 0],
                img[0, img_w - 1],
                img[img_h - 1, 0],
                img[img_h - 1, img_w - 1]
            ], dtype=np.int16)
            bg = np.median(corners, axis=0).astype(np.int16)

            diff = np.abs(img.astype(np.int16) - bg.reshape((1, 1, 3)))
            max_diff = np.max(diff, axis=2)
            fg_mask = np.zeros((img_h, img_w), dtype=np.uint8)
            fg_mask[max_diff > 22] = 255

            for mx0, mx1, my0, my1 in norm_masks:
                c0 = max(0, int(math.floor((mx0 - origin_x) * px_per_ft)))
                c1 = min(img_w, int(math.ceil((mx1 - origin_x) * px_per_ft)))
                if y_top_down:
                    r0 = max(0, int(math.floor(meta_h - (my1 - origin_y) * px_per_ft)))
                    r1 = min(img_h, int(math.ceil(meta_h - (my0 - origin_y) * px_per_ft)))
                else:
                    r0 = max(0, int(math.floor((my0 - origin_y) * px_per_ft)))
                    r1 = min(img_h, int(math.ceil((my1 - origin_y) * px_per_ft)))
                if r1 > r0 and c1 > c0:
                    fg_mask[r0:r1, c0:c1] = 0

            if np.count_nonzero(fg_mask) < 10:
                per_milestone_overlays[elev_key] = {"segments": [], "paired": []}
                milestone_slice_entries.append({
                    "z_mid": z_mid,
                    "domain": "Walls & Partitions",
                    "point_count": 0
                })
                continue

            pad = 4
            padded = np.zeros((img_h + 2 * pad, img_w + 2 * pad), dtype=np.uint8)
            padded[pad:pad + img_h, pad:pad + img_w] = fg_mask
            p_h, p_w = padded.shape

            y_starts = []
            cy = 0
            while cy < p_h:
                y_starts.append(cy)
                if cy + t_px >= p_h:
                    break
                cy += step_px

            x_starts = []
            cx = 0
            while cx < p_w:
                x_starts.append(cx)
                if cx + t_px >= p_w:
                    break
                cx += step_px

            for ty0 in y_starts:
                ty1 = min(p_h, ty0 + t_px)
                for tx0 in x_starts:
                    tx1 = min(p_w, tx0 + t_px)
                    tile = padded[ty0:ty1, tx0:tx1]
                    if np.count_nonzero(tile) < 10:
                        continue

                    closed = cv2.morphologyEx(tile, cv2.MORPH_CLOSE, kernel_5)
                    detected = lsd.detect(closed)
                    lines = detected[0] if detected is not None else None
                    if lines is None:
                        continue

                    for raw_line in lines:
                        pts = raw_line.flatten()
                        if len(pts) < 4:
                            continue
                        lx1, ly1, lx2, ly2 = float(pts[0]), float(pts[1]), float(pts[2]), float(pts[3])
                        gx1 = tx0 + lx1 - pad
                        gy1 = ty0 + ly1 - pad
                        gx2 = tx0 + lx2 - pad
                        gy2 = ty0 + ly2 - pad

                        sx = origin_x + gx1 * inv_ppf
                        ex = origin_x + gx2 * inv_ppf
                        if y_top_down:
                            sy = origin_y + (meta_h - gy1) * inv_ppf
                            ey = origin_y + (meta_h - gy2) * inv_ppf
                        else:
                            sy = origin_y + gy1 * inv_ppf
                            ey = origin_y + gy2 * inv_ppf

                        seg_len = math.hypot(ex - sx, ey - sy)
                        if seg_len < 0.25:
                            continue

                        sx, sy, ex, ey, dx, dy, seg_len = _snap_segment_endpoints_orthogonal(
                            sx, sy, ex, ey, tol_deg=4.0
                        )
                        nx, ny = -dy, dx
                        raw_segments.append({
                            "start": [round(sx, 4), round(sy, 4)],
                            "end": [round(ex, 4), round(ey, 4)],
                            "dir": [round(dx, 4), round(dy, 4)],
                            "normal": [round(nx, 4), round(ny, 4)],
                            "length_ft": round(seg_len, 4),
                            "weight": round(seg_len * 100.0, 2),
                            "z_mid": round(z_mid, 4),
                            "domain": "Walls & Partitions"
                        })
        else:
            # Pure-Python stdlib fallback
            w, h, flat_grid = _read_png_grayscale(png_path)
            if w < 2 or h < 2:
                continue
            meta_h = int(grid_meta.get("height") or h)
            c_vals = sorted([flat_grid[0], flat_grid[w - 1], flat_grid[(h - 1) * w], flat_grid[h * w - 1]])
            bg_gray = 0.5 * (c_vals[1] + c_vals[2])
            active_cells = {}
            for r in range(h):
                wy = (origin_y + (meta_h - r) * inv_ppf) if y_top_down else (origin_y + r * inv_ppf)
                row_off = r * w
                target_r = (h - 1 - r) if y_top_down else r
                target_off = target_r * w
                for c in range(w):
                    val = flat_grid[row_off + c]
                    if abs(val - bg_gray) <= 22:
                        continue
                    wx = origin_x + c * inv_ppf
                    masked = False
                    for mx0, mx1, my0, my1 in norm_masks:
                        if mx0 <= wx <= mx1 and my0 <= wy <= my1:
                            masked = True
                            break
                    if not masked:
                        active_cells[target_off + c] = 255
            if active_cells:
                raw_segments = _extract_slice_segments_stdlib(
                    {"active_cells": active_cells, "z_mid": z_mid, "domain": "Walls & Partitions"},
                    {"origin_x": origin_x, "origin_y": origin_y, "px_per_ft": px_per_ft, "width": w, "height": h},
                    min_length_ft=0.25
                )

        merged_segs = _merge_colinear_slice_segments(
            raw_segments,
            perp_tol_ft=0.35,
            gap_tol_ft=gap_tol_f,
            angle_tol_deg=4.0,
            min_length_ft=min_len_f
        )

        paired_segs = pair_dual_face_segments(
            merged_segs,
            domain="Walls & Partitions",
            angle_tol_deg=3.0
        )

        all_paired_slices.append(paired_segs)
        milestone_slice_entries.append({
            "z_mid": z_mid,
            "domain": "Walls & Partitions",
            "point_count": max(20, len(merged_segs) * 10) if merged_segs else 0
        })

        per_milestone_overlays[elev_key] = {
            "segments": [
                {
                    "start": [seg["start"][0], seg["start"][1]],
                    "end": [seg["end"][0], seg["end"][1]],
                    "length_ft": seg.get("length_ft", 0.0)
                }
                for seg in merged_segs
            ],
            "paired": [
                {
                    "start": [p_seg["start"][0], p_seg["start"][1]],
                    "end": [p_seg["end"][0], p_seg["end"][1]],
                    "thickness_in": round(float(p_seg.get("thickness_ft", 0.5)) * 12.0, 2),
                    "is_paired": bool(p_seg.get("is_paired", False))
                }
                for p_seg in paired_segs
            ]
        }

    if not all_paired_slices:
        return {
            "averaged_lines": [],
            "openings": [],
            "per_milestone_overlays": per_milestone_overlays
        }

    eff_datum = datum
    if eff_datum is None and milestone_slice_entries:
        z_vals = [m["z_mid"] for m in milestone_slice_entries]
        eff_datum = {
            "z_floor": z_floor,
            "z_ceiling": max(z_floor + 10.0, max(z_vals) + 1.0)
        }

    averaged_lines = average_stacked_lines(
        all_paired_slices,
        [],
        datum=eff_datum,
        perp_tol_in=3.0
    )

    classified_lines, openings = classify_openings_from_z_profile(
        averaged_lines,
        datum=eff_datum,
        slice_manifest=milestone_slice_entries
    )

    kept_indices = {}
    filtered_lines = []
    for old_idx, ln in enumerate(classified_lines):
        pers = float(ln.get("persistence_pct", 0.0) or 0.0)
        length_ft = float(ln.get("length_ft", 0.0) or 0.0)
        is_paired = bool(ln.get("is_paired", False))
        if pers >= 30.0 and (length_ft >= 3.0 or is_paired):
            kept_indices[old_idx] = len(filtered_lines)
            filtered_lines.append(ln)

    filtered_openings = []
    for op in openings:
        old_hi = op.get("host_wall_index")
        if old_hi in kept_indices:
            op_copy = dict(op)
            op_copy["host_wall_index"] = kept_indices[old_hi]
            filtered_openings.append(op_copy)

    return {
        "averaged_lines": filtered_lines,
        "openings": filtered_openings,
        "per_milestone_overlays": per_milestone_overlays
    }
