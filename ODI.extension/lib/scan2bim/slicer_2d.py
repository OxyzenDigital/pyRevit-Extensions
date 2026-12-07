# -*- coding: utf-8 -*-
"""
Scan-to-BIM 2D 1-Inch PNG Slice & Line-Averaging Engine (Module A).
=============================================================================
High-precision 2D horizontal orthographic raster slicing engine for point clouds.
Produces 1-inch vertical elevation bands as 8-bit grayscale PNG rasters and
normalized point density grids for architectural line-averaging, wall edge
detection, and MEP duct cross-sections.

Compatibility:
- Pure Python standard library (struct + zlib) with ZERO required third-party deps.
- Fully compatible with Python 3.x AND IronPython 2.7 (pyRevit runtime).
- No f-strings, no type annotations, no pathlib.
- Optional NumPy / OpenCV acceleration when running under modern CPython.

Author: Oxyzen Digital
"""
from __future__ import division, print_function

import math
import os
import struct
import tempfile
import zlib

# Optional acceleration libraries
try:
    import numpy as np
    HAS_NUMPY = True
except Exception:
    np = None
    HAS_NUMPY = False

try:
    import cv2
    HAS_CV2 = True
except Exception:
    cv2 = None
    HAS_CV2 = False

try:
    from concurrent.futures import ThreadPoolExecutor
except Exception:
    ThreadPoolExecutor = None


# =============================================================================
# 1. PRECISION UNIT HELPERS & CONSTANTS
# =============================================================================

INCH_TO_FT = 1.0 / 12.0
FT_TO_INCH = 12.0
BAND_1_INCH_FT = 1.0 / 12.0  # 0.08333333333333333 ft

# Standard nominal architectural wall assemblies in inches
NOMINAL_WALL_THICKNESSES_IN = [3.5, 4.875, 6.0, 8.0, 10.0, 12.0, 14.0]


def inches_to_feet(inches):
    """Converts inches to decimal feet."""
    return float(inches) * INCH_TO_FT


def feet_to_inches(feet):
    """Converts decimal feet to inches."""
    return float(feet) * FT_TO_INCH


def snap_thickness_to_nominal_in(thickness_ft, tolerance_in=0.85):
    """
    Snaps measured wall thickness (in feet) to the nearest standard nominal
    assembly thickness in inches when within tolerance (default 0.85").

    Nominal assemblies (inches): [3.5, 4.875, 6.0, 8.0, 10.0, 12.0, 14.0]

    Returns:
        tuple: (nominal_in, nominal_ft)
    """
    thick_in = float(thickness_ft) * FT_TO_INCH
    best_nom = None
    best_diff = 999999.0

    for nom in NOMINAL_WALL_THICKNESSES_IN:
        diff = abs(thick_in - nom)
        if diff < best_diff:
            best_diff = diff
            best_nom = nom

    if best_nom is not None and best_diff <= tolerance_in:
        return (float(best_nom), float(best_nom) * INCH_TO_FT)
    else:
        return (round(thick_in, 3), float(thickness_ft))


# =============================================================================
# 2. DATUM DETECTION (Z-HISTOGRAM & STORY ELEVATIONS)
# =============================================================================

def _extract_xyz(point):
    """Extracts (x, y, z) tuple from list, tuple, dict, or object."""
    if isinstance(point, (list, tuple)):
        return float(point[0]), float(point[1]), float(point[2])
    elif isinstance(point, dict):
        x = point.get("x", point.get("X", 0.0))
        y = point.get("y", point.get("Y", 0.0))
        z = point.get("z", point.get("Z", 0.0))
        return float(x), float(y), float(z)
    elif hasattr(point, "x") and hasattr(point, "y") and hasattr(point, "z"):
        return float(point.x), float(point.y), float(point.z)
    else:
        return float(point[0]), float(point[1]), float(point[2])


def _extract_xyz_array_numpy(points):
    """Converts a point list into an (N, 3) float64 NumPy array, or returns None."""
    if not HAS_NUMPY:
        return None
    if isinstance(points, np.ndarray):
        if len(points) == 0:
            return None
        return points[:, :3] if (points.ndim == 2 and points.shape[1] >= 3) else points
    if points is None or len(points) == 0:
        return None
    try:
        if isinstance(points[0], (list, tuple)):
            arr = np.asarray(points, dtype=np.float64)
            if arr.ndim == 2 and arr.shape[1] >= 3:
                return arr[:, :3]
            return np.array([(float(p[0]), float(p[1]), float(p[2])) for p in points], dtype=np.float64)
        return np.array([_extract_xyz(p) for p in points], dtype=np.float64)
    except Exception:
        return None


def _rasterize_flat_indices_numpy(flat_valid, width, height):
    """Rasterizes valid flat pixel indices onto a 1D uint8 NumPy array normalized at p98."""
    grid_size = int(width) * int(height)
    img_u8 = np.zeros(grid_size, dtype=np.uint8)
    if len(flat_valid) == 0:
        return img_u8, 1.0

    uniq_idx, uniq_counts = np.unique(flat_valid, return_counts=True)
    n_nz = len(uniq_counts)
    if n_nz > 0:
        sorted_c = np.sort(uniq_counts)
        p98_idx = int(math.ceil(0.98 * n_nz)) - 1
        if p98_idx < 0:
            p98_idx = 0
        elif p98_idx >= n_nz:
            p98_idx = n_nz - 1
        p98 = float(sorted_c[p98_idx])
    else:
        p98 = 1.0
    if p98 < 1.0:
        p98 = 1.0

    inv_p98 = 255.0 / p98
    vals = np.minimum(255, np.rint(uniq_counts * inv_p98)).astype(np.uint8)
    img_u8[uniq_idx] = vals
    return img_u8, p98


def detect_datum_elevations(points, bin_w=0.15):
    """
    Computes a 1D Z-axis point density histogram over points, smooths the
    distribution using a 3-tap filter [0.25, 0.50, 0.25], detects dominant peaks,
    and establishes story datums:
      - z_floor: lowest dominant peak (or min_z)
      - z_ceiling: highest dominant peak >= z_floor + 6.5 ft (or z_floor + 10.0 fallback)
      - z_deck: highest point elevation (or z_ceiling + 2.0)
      - story_height: z_ceiling - z_floor

    Args:
        points (list): List of points [x, y, z, ...].
        bin_w (float): Bin width in feet for histogram (default 0.15 ft ~ 1.8 in).

    Returns:
        dict: {"z_floor": float, "z_ceiling": float, "z_deck": float,
               "story_height": float, "peaks": [float, ...]}
    """
    if points is None or len(points) == 0:
        return {
            "z_floor": 0.0,
            "z_ceiling": 10.0,
            "z_deck": 12.0,
            "story_height": 10.0,
            "peaks": []
        }

    z_arr = None
    if HAS_NUMPY:
        try:
            if isinstance(points[0], (list, tuple)):
                z_arr = np.fromiter((float(p[2]) for p in points), dtype=np.float64, count=len(points))
            else:
                z_arr = np.fromiter((_extract_xyz(p)[2] for p in points), dtype=np.float64, count=len(points))
        except Exception:
            z_arr = None

    if z_arr is not None:
        min_z = float(z_arr.min())
        max_z = float(z_arr.max())
        if (max_z - min_z) < 0.10:
            return {
                "z_floor": round(min_z, 4),
                "z_ceiling": round(min_z + 10.0, 4),
                "z_deck": round(max_z, 4),
                "story_height": 10.0,
                "peaks": [round(min_z, 4)]
            }

        num_bins = int(math.ceil((max_z - min_z) / bin_w)) + 1
        b_idx = np.rint((z_arr - min_z) / bin_w).astype(np.int32)
        valid = (b_idx >= 0) & (b_idx < num_bins)
        bins = np.bincount(b_idx[valid], minlength=num_bins).astype(np.float64)

        smoothed = bins.copy()
        if num_bins >= 3:
            smoothed[1:-1] = 0.25 * bins[:-2] + 0.50 * bins[1:-1] + 0.25 * bins[2:]

        max_count = float(smoothed.max()) if num_bins > 0 else 0.0
        min_support = max(2, int(max_count * 0.12))

        peaks_raw = []
        for i in range(num_bins):
            pv = smoothed[i - 1] if i > 0 else 0.0
            nv = smoothed[i + 1] if i < num_bins - 1 else 0.0
            val = smoothed[i]
            if val >= pv and val >= nv and val >= min_support:
                peaks_raw.append(min_z + i * bin_w)

        refined_peaks = []
        for pz in peaks_raw:
            inliers = z_arr[np.abs(z_arr - pz) <= 0.30]
            if len(inliers) > 0:
                refined_peaks.append(float(inliers.mean()))
            else:
                refined_peaks.append(pz)
    else:
        z_vals = [float(p[2]) if isinstance(p, (list, tuple)) else _extract_xyz(p)[2] for p in points]
        min_z = min(z_vals)
        max_z = max(z_vals)

        if (max_z - min_z) < 0.10:
            return {
                "z_floor": round(min_z, 4),
                "z_ceiling": round(min_z + 10.0, 4),
                "z_deck": round(max_z, 4),
                "story_height": 10.0,
                "peaks": [round(min_z, 4)]
            }

        num_bins = int(math.ceil((max_z - min_z) / bin_w)) + 1
        bins = [0] * num_bins
        for z in z_vals:
            b = int(round((z - min_z) / bin_w))
            if 0 <= b < num_bins:
                bins[b] += 1

        # 3-tap smoothing filter: [0.25, 0.50, 0.25]
        smoothed = list(bins)
        for i in range(1, num_bins - 1):
            smoothed[i] = 0.25 * bins[i - 1] + 0.50 * bins[i] + 0.25 * bins[i + 1]

        max_count = max(smoothed) if smoothed else 0
        # Minimum support threshold to qualify as a dominant peak
        min_support = max(2, int(max_count * 0.12))

        peaks_raw = []
        for i in range(num_bins):
            pv = smoothed[i - 1] if i > 0 else 0
            nv = smoothed[i + 1] if i < num_bins - 1 else 0
            val = smoothed[i]
            if val >= pv and val >= nv and val >= min_support:
                peak_z = min_z + i * bin_w
                peaks_raw.append(peak_z)

        # Refine peak elevations using inliers within +-0.30 ft
        refined_peaks = []
        for pz in peaks_raw:
            inliers = [z for z in z_vals if abs(z - pz) <= 0.30]
            if inliers:
                refined_peaks.append(sum(inliers) / float(len(inliers)))
            else:
                refined_peaks.append(pz)

    refined_peaks.sort()

    # Deduplicate peaks within 0.40 ft of each other
    merged_peaks = []
    for p in refined_peaks:
        if not merged_peaks:
            merged_peaks.append(p)
        else:
            if abs(p - merged_peaks[-1]) >= 0.40:
                merged_peaks.append(p)
            else:
                # Merge into existing peak
                merged_peaks[-1] = 0.5 * (merged_peaks[-1] + p)

    # Establish z_floor (lowest dominant peak or min_z)
    if merged_peaks:
        z_floor = merged_peaks[0]
    else:
        z_floor = min_z

    # Establish z_ceiling (highest dominant peak >= z_floor + 6.5 ft)
    ceiling_candidates = [p for p in merged_peaks if (p - z_floor) >= 6.5]
    if ceiling_candidates:
        z_ceiling = max(ceiling_candidates)
    else:
        z_ceiling = z_floor + 10.0

    z_deck = max(max_z, z_ceiling)
    story_height = z_ceiling - z_floor

    return {
        "z_floor": round(z_floor, 4),
        "z_ceiling": round(z_ceiling, 4),
        "z_deck": round(z_deck, 4),
        "story_height": round(story_height, 4),
        "peaks": [round(p, 4) for p in merged_peaks]
    }


# =============================================================================
# 3. PURE-PYTHON 8-BIT GRAYSCALE PNG ENCODER & DECODER
# =============================================================================

def encode_grayscale_png_bytes(width, height, grid_bytes):
    """
    Encodes raw 8-bit grayscale pixel buffer (length = width * height) into valid PNG bytes.
    Color type 0 = 8-bit Grayscale.
    Zero external dependencies required (uses stdlib struct + zlib).
    Fully compatible with Python 3.x and IronPython 2.7.

    Args:
        width (int): Image width in pixels.
        height (int): Image height in pixels.
        grid_bytes (bytearray or bytes or list of int): Pixel intensities 0..255.

    Returns:
        bytes: Standard binary PNG file stream.
    """
    if HAS_NUMPY and isinstance(grid_bytes, np.ndarray):
        grid_bytes = grid_bytes.tobytes()
    elif isinstance(grid_bytes, list):
        grid_bytes = bytearray(grid_bytes)
    elif not isinstance(grid_bytes, (bytearray, bytes)):
        grid_bytes = bytearray(grid_bytes)

    try:
        raw_b = bytes(grid_bytes)
    except Exception:
        raw_b = str(grid_bytes)

    zero_b = b"\x00"
    scanline_list = [
        zero_b + raw_b[y * width : (y + 1) * width]
        for y in range(height)
    ]
    raw_scanlines = b"".join(scanline_list)

    # Compress raster scanline data (IDAT) using level 0 (stored deflate, zero CPU compression overhead)
    compressed_idat = zlib.compress(raw_scanlines, 0)

    png = bytearray(b"\x89PNG\r\n\x1a\n")

    # 1. IHDR Chunk: width, height, bit_depth=8, color_type=0 (Grayscale), comp=0, filter=0, interlace=0
    ihdr_data = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)
    png.extend(struct.pack(">I", 13))
    png.extend(b"IHDR")
    png.extend(ihdr_data)
    ihdr_crc = zlib.crc32(b"IHDR" + ihdr_data) & 0xFFFFFFFF
    png.extend(struct.pack(">I", ihdr_crc))

    # 2. IDAT Chunk: compressed raster data
    png.extend(struct.pack(">I", len(compressed_idat)))
    png.extend(b"IDAT")
    png.extend(compressed_idat)
    idat_crc = zlib.crc32(b"IDAT" + compressed_idat) & 0xFFFFFFFF
    png.extend(struct.pack(">I", idat_crc))

    # 3. IEND Chunk: trailer
    png.extend(struct.pack(">I", 0))
    png.extend(b"IEND")
    iend_crc = zlib.crc32(b"IEND") & 0xFFFFFFFF
    png.extend(struct.pack(">I", iend_crc))

    return bytes(png)


def _dilate_2x2_pure_python(width, height, norm_grid, active_cells=None):
    """
    Applies a fast pure-Python 2x2 dilation over non-zero active cells so sparse
    wall outlines render continuously at low pixels-per-foot resolutions.
    """
    if HAS_NUMPY and isinstance(norm_grid, np.ndarray):
        out_grid = bytearray(norm_grid.tobytes())
    else:
        out_grid = bytearray(norm_grid)
    if active_cells is None:
        active_items = [(idx, v) for idx, v in enumerate(out_grid) if v > 0]
    else:
        active_items = active_cells.items()

    w = int(width)
    h = int(height)
    for flat_idx, v in active_items:
        if v <= 0:
            continue
        r = flat_idx // w
        c = flat_idx - r * w
        c_ok = (c + 1) < w
        r_ok = (r + 1) < h
        if c_ok:
            n_idx = flat_idx + 1
            if v > out_grid[n_idx]:
                out_grid[n_idx] = v
        if r_ok:
            n_idx = flat_idx + w
            if v > out_grid[n_idx]:
                out_grid[n_idx] = v
            if c_ok:
                n_idx2 = n_idx + 1
                if v > out_grid[n_idx2]:
                    out_grid[n_idx2] = v
    return out_grid


def _active_cells_to_dense_grid(active_cells, width, height):
    """Materializes a sparse {flat_idx: val} dict into a dense 1D uint8 array or bytearray."""
    grid_size = int(width) * int(height)
    if HAS_NUMPY:
        img = np.zeros(grid_size, dtype=np.uint8)
        if active_cells:
            idxs = np.fromiter(active_cells.keys(), dtype=np.int64, count=len(active_cells))
            vals = np.fromiter(active_cells.values(), dtype=np.uint8, count=len(active_cells))
            valid = (idxs >= 0) & (idxs < grid_size)
            if np.any(valid):
                img[idxs[valid]] = vals[valid]
        return img

    grid = bytearray(grid_size)
    if active_cells:
        for flat_idx, val in active_cells.items():
            if 0 <= flat_idx < grid_size:
                grid[flat_idx] = val
    return grid


def _write_png_job(job):
    """Encodes and writes a single grayscale PNG slice to disk."""
    png_path, width, height, norm_grid = job[:4]
    px_per_ft = float(job[4]) if len(job) >= 5 else 999.0
    active_cells = job[5] if len(job) >= 6 else None
    grid_meta = job[6] if len(job) >= 7 else None

    if norm_grid is None and active_cells is not None:
        norm_grid = _active_cells_to_dense_grid(active_cells, width, height)

    if HAS_CV2 and HAS_NUMPY:
        try:
            if isinstance(norm_grid, np.ndarray):
                img_np = norm_grid if norm_grid.ndim == 2 else norm_grid.reshape((height, width))
            else:
                img_np = np.frombuffer(norm_grid, dtype=np.uint8).reshape((height, width))
            if px_per_ft < 16.0:
                kernel = np.ones((2, 2), dtype=np.uint8)
                img_np = cv2.dilate(img_np, kernel, iterations=1)
            ok, encoded_buf = cv2.imencode(".png", img_np, [cv2.IMWRITE_PNG_COMPRESSION, 1])
            if ok and encoded_buf is not None:
                with open(png_path, "wb") as f:
                    f.write(encoded_buf)
                return
        except Exception:
            pass

    out_grid = norm_grid
    is_large_building = False
    if px_per_ft > 0.0:
        if (float(width) / px_per_ft) > 40.0 or (float(height) / px_per_ft) > 40.0:
            is_large_building = True
    if not is_large_building and isinstance(grid_meta, dict):
        gm_px = float(grid_meta.get("px_per_ft", px_per_ft) or px_per_ft)
        if gm_px > 0.0:
            gm_w = float(grid_meta.get("width", width)) / gm_px
            gm_h = float(grid_meta.get("height", height)) / gm_px
            if gm_w > 40.0 or gm_h > 40.0:
                is_large_building = True

    if px_per_ft < 16.0 or is_large_building:
        out_grid = _dilate_2x2_pure_python(width, height, norm_grid, active_cells=active_cells)

    png_bytes = encode_grayscale_png_bytes(width, height, out_grid)
    with open(png_path, "wb") as f:
        f.write(png_bytes)


def _flush_png_jobs(png_jobs):
    """Writes queued PNG encoding jobs concurrently when ThreadPoolExecutor is available."""
    if not png_jobs:
        return
    if ThreadPoolExecutor is not None and len(png_jobs) > 16:
        try:
            with ThreadPoolExecutor(max_workers=6) as executor:
                list(executor.map(_write_png_job, png_jobs))
            return
        except Exception:
            pass
    for job in png_jobs:
        _write_png_job(job)


def read_grayscale_png_bytes(png_bytes):
    """
    Decodes an 8-bit grayscale PNG byte buffer into (width, height, raw_bytes).
    Validates PNG signature and decompresses IDAT chunks in pure Python.
    Works in both Python 3.x and IronPython 2.7.

    Args:
        png_bytes (bytes): Binary PNG stream.

    Returns:
        tuple: (width, height, bytearray of pixels)
    """
    if not png_bytes or len(png_bytes) < 8:
        raise ValueError("Invalid PNG data: too short")

    sig = png_bytes[:8]
    expected_sig = b"\x89PNG\r\n\x1a\n"
    if sig != expected_sig:
        raise ValueError("Invalid PNG signature")

    pos = 8
    width = 0
    height = 0
    bit_depth = 8
    color_type = 0
    idat_chunks = []

    total_len = len(png_bytes)
    while pos + 8 <= total_len:
        chunk_len = struct.unpack(">I", png_bytes[pos:pos+4])[0]
        pos += 4
        chunk_type = png_bytes[pos:pos+4]
        pos += 4
        chunk_data = png_bytes[pos:pos+chunk_len]
        pos += chunk_len
        pos += 4  # skip 4-byte CRC

        if chunk_type == b"IHDR":
            width, height, bit_depth, color_type = struct.unpack(">IIBB", chunk_data[:10])
        elif chunk_type == b"IDAT":
            idat_chunks.append(chunk_data)
        elif chunk_type == b"IEND":
            break

    if not idat_chunks or width == 0 or height == 0:
        raise ValueError("Corrupt or incomplete PNG data")

    all_idat = b"".join(idat_chunks)
    decompressed = zlib.decompress(all_idat)

    if isinstance(decompressed, (bytes, bytearray)):
        dec_bytes = bytearray(decompressed)
    else:
        dec_bytes = bytearray(str(decompressed))

    row_len = width
    scanline_len = 1 + row_len
    raw_pixels = bytearray()

    for y in range(height):
        row_start = y * scanline_len
        filter_type = dec_bytes[row_start]
        row_content = dec_bytes[row_start + 1 : row_start + scanline_len]

        if filter_type == 0:  # None
            raw_pixels.extend(row_content)
        elif filter_type == 1:  # Sub
            filtered_row = bytearray(row_content)
            for x in range(1, len(filtered_row)):
                filtered_row[x] = (filtered_row[x] + filtered_row[x - 1]) & 0xFF
            raw_pixels.extend(filtered_row)
        else:
            raw_pixels.extend(row_content)

    return width, height, raw_pixels


# =============================================================================
# 4. MULTI-DOMAIN ELEVATION TAGGING
# =============================================================================

def classify_slice_domain(z_mid, datum):
    """
    Classifies a horizontal slice elevation into functional BIM domains:
      - "Floor / Slab": |z_mid - z_floor| <= 0.45 ft
      - "Ceilings & Soffits": |z_mid - z_ceiling| <= 0.50 ft
      - "MEP Ducts & Plenum": z_mid > z_ceiling + 0.50 ft
      - "Walls & Partitions": z_floor + 0.45 < z_mid < z_ceiling - 0.50 ft

    Also evaluates reference flags:
      - is_ref_cut_4ft: |(z_mid - z_floor) - 4.0| <= 0.15 ft (Standard 4ft Plan-Cut)
      - is_door_header_7ft: |(z_mid - z_floor) - 7.0| <= 0.15 ft (Standard 7ft Header)

    Args:
        z_mid (float): Elevation of slice centerline in feet.
        datum (dict): Datum dictionary with 'z_floor' and 'z_ceiling'.

    Returns:
        tuple: (domain_tag, is_ref_cut_4ft, is_door_header_7ft)
    """
    z_floor = datum.get("z_floor", 0.0)
    z_ceil = datum.get("z_ceiling", z_floor + 10.0)

    if abs(z_mid - z_floor) <= 0.45:
        domain_tag = "Floor / Slab"
    elif abs(z_mid - z_ceil) <= 0.50:
        domain_tag = "Ceilings & Soffits"
    elif z_mid > (z_ceil + 0.50):
        domain_tag = "MEP Ducts & Plenum"
    else:
        domain_tag = "Walls & Partitions"

    rel_z = z_mid - z_floor
    is_ref_cut_4ft = (abs(rel_z - 4.0) <= 0.15)
    is_door_header_7ft = (abs(rel_z - 7.0) <= 0.15)

    return domain_tag, is_ref_cut_4ft, is_door_header_7ft


# =============================================================================
# 5. COORDINATE TRANSFORMATION HELPERS
# =============================================================================

def world_to_pixel_2d(x, y, grid_meta):
    """
    Transforms world XY coordinates (feet) to image grid pixel (col, row).

    Args:
        x (float): World X in feet.
        y (float): World Y in feet.
        grid_meta (dict): Dictionary with origin_x, origin_y, px_per_ft.

    Returns:
        tuple: (col, row)
    """
    origin_x = grid_meta["origin_x"]
    origin_y = grid_meta["origin_y"]
    px_per_ft = grid_meta["px_per_ft"]

    col = int(math.floor((x - origin_x) * px_per_ft))
    row = int(math.floor((y - origin_y) * px_per_ft))
    return col, row


def pixel_to_world_2d(col, row, grid_meta):
    """
    Transforms image grid pixel (col, row) to world XY center coordinates (feet).

    Args:
        col (int): Image column (X).
        row (int): Image row (Y).
        grid_meta (dict): Dictionary with origin_x, origin_y, px_per_ft.

    Returns:
        tuple: (world_x, world_y)
    """
    origin_x = grid_meta["origin_x"]
    origin_y = grid_meta["origin_y"]
    px_per_ft = grid_meta["px_per_ft"]

    wx = origin_x + (float(col) + 0.5) / float(px_per_ft)
    wy = origin_y + (float(row) + 0.5) / float(px_per_ft)
    return wx, wy


# =============================================================================
# 6. 1-INCH BAND SLICING & ORTHOGRAPHIC PNG EXPORT
# =============================================================================

def _compute_tile_ranges(min_c, max_c, tile_size, stride):
    """Computes overlapping 1D tile [c0, c1] intervals covering [min_c, max_c]."""
    ranges = []
    c0 = float(min_c)
    max_val = float(max_c)
    t_sz = max(1.0, float(tile_size))
    step = max(1.0, float(stride))
    while True:
        c1 = min(max_val, c0 + t_sz)
        ranges.append((c0, c1))
        if c1 >= (max_val - 1e-6):
            break
        c0 += step
    return ranges


def _rasterize_flat_indices_to_active_cells_numpy(flat_valid):
    """Rasterizes valid flat pixel indices into a sparse {flat_idx: val} dict and p98."""
    if len(flat_valid) == 0:
        return {}, 1.0

    uniq_idx, uniq_counts = np.unique(flat_valid, return_counts=True)
    n_nz = len(uniq_counts)
    if n_nz > 0:
        sorted_c = np.sort(uniq_counts)
        p98_idx = int(math.ceil(0.98 * n_nz)) - 1
        if p98_idx < 0:
            p98_idx = 0
        elif p98_idx >= n_nz:
            p98_idx = n_nz - 1
        p98 = float(sorted_c[p98_idx])
    else:
        p98 = 1.0
    if p98 < 1.0:
        p98 = 1.0

    inv_p98 = 255.0 / p98
    vals = np.minimum(255, np.rint(uniq_counts * inv_p98)).astype(np.uint8)
    nz_mask = vals > 0
    if not np.any(nz_mask):
        return {}, p98
    active_cells = dict(zip(uniq_idx[nz_mask].tolist(), vals[nz_mask].tolist()))
    return active_cells, p98


def _rasterize_points_to_active_cells_numpy(px, py, origin_x, origin_y, px_per_ft, width, height):
    """Rasterizes (px, py) NumPy arrays into sparse {flat_idx: val} active_cells and p98."""
    if len(px) == 0 or width <= 0 or height <= 0:
        return {}, 1.0
    cols = np.floor((px - origin_x) * px_per_ft).astype(np.int32)
    rows = np.floor((py - origin_y) * px_per_ft).astype(np.int32)
    valid = (cols >= 0) & (cols < width) & (rows >= 0) & (rows < height)
    if not np.any(valid):
        return {}, 1.0
    flat_valid = rows[valid] * int(width) + cols[valid]
    return _rasterize_flat_indices_to_active_cells_numpy(flat_valid)


def _rasterize_points_to_active_cells_python(pts_xy, origin_x, origin_y, px_per_ft, width, height):
    """Pure-Python sparse rasterizer returning ({flat_idx: val}, p98)."""
    grid_counts = {}
    grid_counts_get = grid_counts.get
    floor = math.floor
    w = int(width)
    h = int(height)
    for pt in pts_xy:
        col = int(floor((pt[0] - origin_x) * px_per_ft))
        row = int(floor((pt[1] - origin_y) * px_per_ft))
        if 0 <= col < w and 0 <= row < h:
            flat_idx = row * w + col
            grid_counts[flat_idx] = grid_counts_get(flat_idx, 0) + 1

    nz_counts = list(grid_counts.values())
    if nz_counts:
        nz_counts.sort()
        p98_idx = int(math.ceil(0.98 * len(nz_counts))) - 1
        p98_idx = max(0, min(p98_idx, len(nz_counts) - 1))
        p98 = float(nz_counts[p98_idx])
    else:
        p98 = 1.0
    if p98 < 1.0:
        p98 = 1.0

    inv_p98 = 255.0 / p98
    active_cells = {}
    for flat_idx, c in grid_counts.items():
        val = int(c * inv_p98 + 0.5)
        if val > 255:
            val = 255
        if val > 0:
            active_cells[flat_idx] = val
    return active_cells, p98


def _select_milestone_slices(slices_out, z_start, z_end, export_milestone_step_ft, milestone_elevs_ft=None):
    """
    Selects non-empty slices nearest each milestone elevation above z_floor
    (either explicit milestone_elevs_ft e.g. [2.0, 4.0, 6.0, 8.0] or fixed step_ft up to z_max).
    """
    if not slices_out:
        return []

    clean_elevs = []
    if milestone_elevs_ft:
        for mv in milestone_elevs_ft:
            try:
                fv = float(mv)
                if fv >= 0.0:
                    clean_elevs.append(fv)
            except (ValueError, TypeError):
                continue

    if clean_elevs:
        selected = []
        seen_indices = set()
        max_slice_z = max(float(s.get("z_mid", z_start)) for s in slices_out)
        tol = 0.5
        for elev in sorted(set(clean_elevs)):
            target_z = float(z_start) + float(elev)
            if target_z > max_slice_z + 0.5:
                continue
            best_s = None
            best_dist = 1e30
            for s in slices_out:
                dist = abs(float(s.get("z_mid", 0.0)) - target_z)
                if dist < best_dist:
                    best_dist = dist
                    best_s = s
            if best_s is not None and best_dist <= tol:
                s_idx = best_s.get("slice_index")
                if s_idx not in seen_indices:
                    seen_indices.add(s_idx)
                    selected.append(best_s)
        if not selected and slices_out:
            selected.append(slices_out[len(slices_out) // 2])
        return selected

    if export_milestone_step_ft is None or float(export_milestone_step_ft) <= 0.0:
        return list(slices_out)

    step_m = float(export_milestone_step_ft)
    max_slice_z = max(float(s.get("z_mid", z_start)) for s in slices_out)
    z_limit = max(float(z_end), max_slice_z) + 0.25
    tol = min(0.5 * step_m, 0.5)

    selected = []
    seen_indices = set()
    k = 1
    while True:
        target_z = float(z_start) + k * step_m
        if target_z > z_limit:
            break
        best_s = None
        best_dist = 1e30
        for s in slices_out:
            dist = abs(float(s.get("z_mid", 0.0)) - target_z)
            if dist < best_dist:
                best_dist = dist
                best_s = s
        if best_s is not None and best_dist <= tol:
            s_idx = best_s.get("slice_index")
            if s_idx not in seen_indices:
                seen_indices.add(s_idx)
                selected.append(best_s)
        k += 1

    if not selected and slices_out:
        selected.append(slices_out[len(slices_out) // 2])
    return selected


def generate_1inch_slices(points, bounds=None, datum=None, output_dir=None,
                          px_per_inch=4.0, max_grid_dim=None, export_pngs=True,
                          export_milestone_step_ft=2.0,
                          tile_size_ft=40.0, overlap_ft=2.0, tile_px_per_ft=24.0,
                          milestone_elevs_ft=None, cap_z_to_milestones=True):
    """
    Slices point cloud along the vertical Z-axis in 1-inch elevation bands,
    accumulates point density on a shared 2D orthographic pixel grid (sparse active_cells),
    clamps outliers at the 98th percentile, normalizes to 0..255 grayscale,
    partitions large buildings (span_x > 50 or span_y > 50 ft) into overlapping
    high-res 40x40 ft spatial tiles (0.5 in/px = 24 px/ft), and optionally exports
    8-bit grayscale PNG rasters (by default at 2-ft milestones above z_floor).

    Args:
        points (list): List of points [x, y, z, ...].
        bounds (list, optional): [min_x, max_x, min_y, max_y] or [min_x, max_x, min_y, max_y, min_z, max_z].
        datum (dict, optional): Story elevations from detect_datum_elevations().
        output_dir (str, optional): Target directory for slice PNG files.
        px_per_inch (float): Resolution (default 4.0 px/inch = 0.25 in/pixel).
        max_grid_dim (int, optional): Maximum overview grid dimension in pixels (default 512).
        export_pngs (bool): Whether to write PNG files to disk.
        export_milestone_step_ft (float or None): Milestone Z step in ft (default 2.0 -> 2', 4', 6', ...; None exports all).
        tile_size_ft (float): Spatial tile size in ft when span > 50 ft (default 40.0).
        overlap_ft (float): Overlap between adjacent tiles in ft (default 2.0).
        tile_px_per_ft (float): Pixel density inside spatial tiles (default 24.0 = 0.5 in/px).

    Returns:
        dict: {
            "session_dir": str,
            "datum": dict,
            "grid_meta": {"origin_x": float, "origin_y": float, "px_per_ft": float, "width": int, "height": int},
            "slices": [...]
        }
    """
    # 1. Output directory setup
    if export_pngs:
        if output_dir is None:
            session_dir = tempfile.mkdtemp(prefix="scan2bim_slices_")
        else:
            session_dir = output_dir
            if not os.path.exists(session_dir):
                os.makedirs(session_dir)
    else:
        session_dir = output_dir or ""

    # 2. Datum detection
    if datum is None:
        datum = detect_datum_elevations(points)

    if points is None or len(points) == 0:
        return {
            "session_dir": session_dir,
            "datum": datum,
            "grid_meta": {
                "origin_x": 0.0,
                "origin_y": 0.0,
                "px_per_ft": float(px_per_inch) * FT_TO_INCH,
                "width": 1,
                "height": 1
            },
            "slices": []
        }

    # 3. Compute shared XY world bounding box with 0.5 ft margin
    pts_arr = _extract_xyz_array_numpy(points)
    if bounds is not None and len(bounds) >= 4:
        min_x = float(bounds[0]) - 0.5
        max_x = float(bounds[1]) + 0.5
        min_y = float(bounds[2]) - 0.5
        max_y = float(bounds[3]) + 0.5
    elif pts_arr is not None:
        min_x = float(pts_arr[:, 0].min()) - 0.5
        max_x = float(pts_arr[:, 0].max()) + 0.5
        min_y = float(pts_arr[:, 1].min()) - 0.5
        max_y = float(pts_arr[:, 1].max()) + 0.5
    else:
        min_x = 1e30
        max_x = -1e30
        min_y = 1e30
        max_y = -1e30
        for p in points:
            if isinstance(p, (list, tuple)):
                px, py = float(p[0]), float(p[1])
            else:
                px, py, _ = _extract_xyz(p)
            if px < min_x:
                min_x = px
            if px > max_x:
                max_x = px
            if py < min_y:
                min_y = py
            if py > max_y:
                max_y = py
        min_x -= 0.5
        max_x += 0.5
        min_y -= 0.5
        max_y += 0.5

    span_x = max(0.1, max_x - min_x)
    span_y = max(0.1, max_y - min_y)

    # 4. Compute pixel resolution and clamp overview grid to max_grid_dim=512
    if max_grid_dim is None:
        max_grid_dim = 512
    else:
        max_grid_dim = int(max_grid_dim)

    px_per_ft = float(px_per_inch) * FT_TO_INCH  # e.g., 4.0 * 12.0 = 48.0 px/ft
    max_span = max(span_x, span_y)
    if (max_span * px_per_ft) > float(max_grid_dim):
        px_per_ft = float(max_grid_dim) / max(max_span, 1.0)

    width = max(1, int(math.ceil(span_x * px_per_ft)))
    height = max(1, int(math.ceil(span_y * px_per_ft)))

    if width > max_grid_dim or height > max_grid_dim:
        scale = float(max_grid_dim) / float(max(width, height))
        px_per_ft = px_per_ft * scale
        width = max(1, int(math.ceil(span_x * px_per_ft)))
        height = max(1, int(math.ceil(span_y * px_per_ft)))

    grid_meta = {
        "origin_x": round(min_x, 4),
        "origin_y": round(min_y, 4),
        "px_per_ft": round(px_per_ft, 4),
        "width": width,
        "height": height
    }

    # Spatial Tile Grid setup when building span exceeds 50.0 ft
    is_tiled = (span_x > 50.0) or (span_y > 50.0)
    tile_sz = float(tile_size_ft)
    tile_ov = float(overlap_ft)
    tile_ppf = float(tile_px_per_ft)
    tile_stride = max(1.0, tile_sz - tile_ov)
    x_tile_ranges = _compute_tile_ranges(min_x, max_x, tile_sz, tile_stride) if is_tiled else []
    y_tile_ranges = _compute_tile_ranges(min_y, max_y, tile_sz, tile_stride) if is_tiled else []

    # 5. Slicing elevation range: [z_floor, z_deck] in 1-inch increments (capped if milestone_elevs_ft set)
    z_start = datum["z_floor"]
    z_end = datum.get("z_deck", datum.get("z_ceiling", z_start + 10.0))
    if z_end <= (z_start + 0.1):
        z_end = z_start + 10.0

    clean_milestones = None
    if milestone_elevs_ft:
        parsed_ms = []
        for mv in milestone_elevs_ft:
            try:
                fv = float(mv)
                if fv >= 0.0:
                    parsed_ms.append(fv)
            except (ValueError, TypeError):
                continue
        if parsed_ms:
            clean_milestones = sorted(set(parsed_ms))

    z_max_cap = None
    if clean_milestones and cap_z_to_milestones:
        z_max_cap = z_start + max(clean_milestones) + 1.0
        if z_end > z_max_cap:
            z_end = max(z_start + 0.15, z_max_cap)

    total_span_z = z_end - z_start
    band_step = BAND_1_INCH_FT  # 1/12 ft

    # Smooth scaling if total bands exceed 240
    if (total_span_z / band_step) > 240.0:
        band_step = total_span_z / 240.0

    num_bands = int(math.ceil(total_span_z / band_step))
    if num_bands < 1:
        num_bands = 1

    z_end_tol = z_end + 1e-5
    inv_band_step = 1.0 / band_step
    slices_out = []
    slice_idx = 0

    if pts_arr is not None:
        # 6-10. Vectorized NumPy bucketing, sparse active_cells, and optional spatial tiles
        pz = pts_arr[:, 2]
        z_mask = (pz >= z_start) & (pz <= z_end_tol)
        if np.any(z_mask):
            px_z = pts_arr[z_mask, 0]
            py_z = pts_arr[z_mask, 1]
            pz_z = pz[z_mask]
            b_all = ((pz_z - z_start) * inv_band_step).astype(np.int32)
            np.clip(b_all, 0, num_bands - 1, out=b_all)
            cols_all = np.floor((px_z - min_x) * px_per_ft).astype(np.int32)
            rows_all = np.floor((py_z - min_y) * px_per_ft).astype(np.int32)
            in_bounds = (cols_all >= 0) & (cols_all < width) & (rows_all >= 0) & (rows_all < height)
            flat_all = np.where(in_bounds, rows_all * width + cols_all, -1)

            order = np.argsort(b_all, kind="mergesort")
            b_sorted = b_all[order]
            flat_sorted = flat_all[order]
            px_sorted = px_z[order] if is_tiled else None
            py_sorted = py_z[order] if is_tiled else None
            band_counts = np.bincount(b_sorted, minlength=num_bands)

            offset = 0
            for b_idx in range(num_bands):
                cnt = int(band_counts[b_idx])
                band_flat = flat_sorted[offset : offset + cnt]
                if is_tiled:
                    px_b = px_sorted[offset : offset + cnt]
                    py_b = py_sorted[offset : offset + cnt]
                offset += cnt
                if cnt < 4:
                    continue

                z0 = z_start + b_idx * band_step
                z1 = z0 + band_step
                z_mid = 0.5 * (z0 + z1)
                domain_tag, is_ref_cut_4ft, is_door_header_7ft = classify_slice_domain(z_mid, datum)

                valid_flat = band_flat[band_flat >= 0]
                active_cells, p98 = _rasterize_flat_indices_to_active_cells_numpy(valid_flat)

                slice_entry = {
                    "slice_index": slice_idx,
                    "slice_id": "S1I_{0:03d}".format(slice_idx + 1),
                    "band_index": b_idx,
                    "z_min": round(z0, 4),
                    "z_max": round(z1, 4),
                    "z_mid": round(z_mid, 4),
                    "domain": domain_tag,
                    "is_ref_cut_4ft": is_ref_cut_4ft,
                    "is_door_header_7ft": is_door_header_7ft,
                    "point_count": cnt,
                    "png_path": None,
                    "grid": None,
                    "active_cells": active_cells,
                    "p98": round(p98, 2)
                }

                if is_tiled:
                    tiles_list = []
                    s_min_x = float(px_b.min())
                    s_max_x = float(px_b.max())
                    s_min_y = float(py_b.min())
                    s_max_y = float(py_b.max())
                    for tx_min, tx_max in x_tile_ranges:
                        if tx_max < s_min_x or tx_min > s_max_x:
                            continue
                        x_mask = (px_b >= tx_min) & (px_b <= tx_max)
                        if not np.any(x_mask):
                            continue
                        px_tx = px_b[x_mask]
                        py_tx = py_b[x_mask]
                        t_w = max(1, int(math.ceil((tx_max - tx_min) * tile_ppf)))
                        for ty_min, ty_max in y_tile_ranges:
                            if ty_max < s_min_y or ty_min > s_max_y:
                                continue
                            y_mask = (py_tx >= ty_min) & (py_tx <= ty_max)
                            t_cnt = int(np.count_nonzero(y_mask))
                            if t_cnt <= 0:
                                continue
                            t_h = max(1, int(math.ceil((ty_max - ty_min) * tile_ppf)))
                            t_active, _ = _rasterize_points_to_active_cells_numpy(
                                px_tx[y_mask], py_tx[y_mask],
                                tx_min, ty_min, tile_ppf, t_w, t_h
                            )
                            if t_active:
                                tiles_list.append({
                                    "grid_meta": {
                                        "origin_x": round(tx_min, 4),
                                        "origin_y": round(ty_min, 4),
                                        "px_per_ft": round(tile_ppf, 4),
                                        "width": t_w,
                                        "height": t_h
                                    },
                                    "active_cells": t_active,
                                    "point_count": t_cnt
                                })
                    slice_entry["tiles"] = tiles_list

                slices_out.append(slice_entry)
                slice_idx += 1
    else:
        # 6. Pure-Python fallback: Bucket points into vertical bands in a single O(N) pass
        band_buckets = [[] for _ in range(num_bands)]
        for p in points:
            if isinstance(p, (list, tuple)):
                xyz = (float(p[0]), float(p[1]), float(p[2]))
            else:
                xyz = _extract_xyz(p)
            pz = xyz[2]
            if z_start <= pz <= z_end_tol:
                b_idx = int((pz - z_start) * inv_band_step)
                if b_idx >= num_bands:
                    b_idx = num_bands - 1
                if b_idx >= 0:
                    band_buckets[b_idx].append(xyz)

        # 7. Process each non-empty slice
        for b_idx in range(num_bands):
            slice_pts = band_buckets[b_idx]
            if len(slice_pts) < 4:
                continue

            z0 = z_start + b_idx * band_step
            z1 = z0 + band_step
            z_mid = 0.5 * (z0 + z1)

            domain_tag, is_ref_cut_4ft, is_door_header_7ft = classify_slice_domain(z_mid, datum)

            active_cells, p98 = _rasterize_points_to_active_cells_python(
                slice_pts, min_x, min_y, px_per_ft, width, height
            )

            slice_entry = {
                "slice_index": slice_idx,
                "slice_id": "S1I_{0:03d}".format(slice_idx + 1),
                "band_index": b_idx,
                "z_min": round(z0, 4),
                "z_max": round(z1, 4),
                "z_mid": round(z_mid, 4),
                "domain": domain_tag,
                "is_ref_cut_4ft": is_ref_cut_4ft,
                "is_door_header_7ft": is_door_header_7ft,
                "point_count": len(slice_pts),
                "png_path": None,
                "grid": None,
                "active_cells": active_cells,
                "p98": round(p98, 2)
            }

            if is_tiled:
                tile_buckets = {}
                nx_t = len(x_tile_ranges)
                ny_t = len(y_tile_ranges)
                for pt in slice_pts:
                    px_v, py_v = pt[0], pt[1]
                    tx0 = max(0, int(math.ceil((px_v - min_x - tile_sz) / tile_stride)))
                    tx1 = min(nx_t - 1, int(math.floor((px_v - min_x) / tile_stride)))
                    ty0 = max(0, int(math.ceil((py_v - min_y - tile_sz) / tile_stride)))
                    ty1 = min(ny_t - 1, int(math.floor((py_v - min_y) / tile_stride)))
                    for tx in range(tx0, tx1 + 1):
                        tx_min, tx_max = x_tile_ranges[tx]
                        if not (tx_min <= px_v <= tx_max):
                            continue
                        for ty in range(ty0, ty1 + 1):
                            ty_min, ty_max = y_tile_ranges[ty]
                            if not (ty_min <= py_v <= ty_max):
                                continue
                            key = (tx, ty)
                            if key not in tile_buckets:
                                tile_buckets[key] = []
                            tile_buckets[key].append(pt)

                tiles_list = []
                for (tx, ty), t_pts in tile_buckets.items():
                    tx_min, tx_max = x_tile_ranges[tx]
                    ty_min, ty_max = y_tile_ranges[ty]
                    t_w = max(1, int(math.ceil((tx_max - tx_min) * tile_ppf)))
                    t_h = max(1, int(math.ceil((ty_max - ty_min) * tile_ppf)))
                    t_active, _ = _rasterize_points_to_active_cells_python(
                        t_pts, tx_min, ty_min, tile_ppf, t_w, t_h
                    )
                    if t_active:
                        tiles_list.append({
                            "grid_meta": {
                                "origin_x": round(tx_min, 4),
                                "origin_y": round(ty_min, 4),
                                "px_per_ft": round(tile_ppf, 4),
                                "width": t_w,
                                "height": t_h
                            },
                            "active_cells": t_active,
                            "point_count": len(t_pts)
                        })
                slice_entry["tiles"] = tiles_list

            slices_out.append(slice_entry)
            slice_idx += 1

    # 11. Milestone PNG Export (write PNG files ONLY for milestone slices when step/list is set)
    png_jobs = []
    if export_pngs and slices_out:
        target_slices = _select_milestone_slices(
            slices_out, z_start, z_end, export_milestone_step_ft,
            milestone_elevs_ft=clean_milestones
        )
        for s_entry in target_slices:
            if s_entry.get("point_count", 0) <= 0:
                continue
            png_filename = "slice_{0:03d}.png".format(s_entry["slice_index"])
            png_path = os.path.join(session_dir, png_filename)
            s_entry["png_path"] = png_path
            png_jobs.append((
                png_path, width, height, None, px_per_ft,
                s_entry.get("active_cells"), grid_meta
            ))

    if png_jobs:
        _flush_png_jobs(png_jobs)

    return {
        "session_dir": session_dir,
        "datum": datum,
        "grid_meta": grid_meta,
        "z_max_cap": round(z_max_cap, 4) if z_max_cap is not None else None,
        "slices": slices_out
    }


# =============================================================================
# 7. VERTICAL AXIS SLICES (X & Y MEZZANINE / MEP CROSS-SECTIONS)
# =============================================================================

def _rasterize_uv_grid(uv_points, min_u, min_v, px_per_ft, width, height):
    """
    Accumulates 2D (u, v) points onto a width x height grid, normalizes at p98 to 0..255,
    and returns (norm_grid, active_cells, p98).
    """
    grid_size = width * height
    norm_grid = None
    active_cells = None
    p98 = 1.0

    has_pts = (len(uv_points) > 0) if uv_points is not None else False
    if HAS_NUMPY and has_pts:
        try:
            pts_arr = uv_points if isinstance(uv_points, np.ndarray) else np.asarray(uv_points, dtype=np.float64)
            cols = np.floor((pts_arr[:, 0] - min_u) * px_per_ft).astype(np.int32)
            rows = np.floor((pts_arr[:, 1] - min_v) * px_per_ft).astype(np.int32)
            valid = (cols >= 0) & (cols < width) & (rows >= 0) & (rows < height)
            cols_v = cols[valid]
            rows_v = rows[valid]
            flat_idx = rows_v * width + cols_v
            norm_grid, p98 = _rasterize_flat_indices_numpy(flat_idx, width, height)
        except Exception:
            norm_grid = None

    if norm_grid is None:
        grid_counts = {}
        grid_counts_get = grid_counts.get
        floor = math.floor
        for u_val, v_val in uv_points:
            col = int(floor((u_val - min_u) * px_per_ft))
            row = int(floor((v_val - min_v) * px_per_ft))
            if 0 <= col < width and 0 <= row < height:
                flat_idx = row * width + col
                grid_counts[flat_idx] = grid_counts_get(flat_idx, 0) + 1

        nz_counts = list(grid_counts.values())
        if nz_counts:
            nz_counts.sort()
            p98_idx = int(math.ceil(0.98 * len(nz_counts))) - 1
            p98_idx = max(0, min(p98_idx, len(nz_counts) - 1))
            p98 = float(nz_counts[p98_idx])
        if p98 < 1.0:
            p98 = 1.0

        inv_p98 = 255.0 / p98
        norm_grid = bytearray(grid_size)
        active_cells = {}
        for flat_idx, c in grid_counts.items():
            val = int(c * inv_p98 + 0.5)
            if val > 255:
                val = 255
            norm_grid[flat_idx] = val
            if val > 0:
                active_cells[flat_idx] = val

    return norm_grid, active_cells, p98


def generate_vertical_axis_slices(points, datum=None, axis="X",
                                  band_width_ft=0.5, max_slices=16,
                                  output_dir=None, px_per_inch=4.0,
                                  max_grid_dim=None, export_pngs=False):
    """
    Slices point cloud along a dominant building axis (X or Y) into vertical
    elevation cross-sections (u, Z) to expose walls, floor/ceiling slabs,
    MEP duct soffits, duct crowns, and beam/soffit clear heights.

    Args:
        points (list): List of points [x, y, z, ...].
        datum (dict, optional): Datum dictionary from detect_datum_elevations().
        axis (str): Slicing axis, either 'X' (slices along X, view Y-Z) or 'Y' (slices along Y, view X-Z).
        band_width_ft (float): Cross-section band thickness (default 0.5 ft = 6").
        max_slices (int): Maximum number of vertical cross-sections (default 16).
        output_dir (str, optional): Target directory for vertical slice PNG files.
        px_per_inch (float): Resolution (default 4.0 px/inch).
        max_grid_dim (int, optional): Maximum grid dimension in pixels (default 512 with numpy/cv2, 256 fallback).
        export_pngs (bool): Whether to write grayscale PNG files to output_dir (default False).

    Returns:
        list of dict: Cross-section slices with 2D (u, Z) projections, grid_meta, and optional png_path.
    """
    if points is None or len(points) == 0:
        return []

    if datum is None:
        datum = detect_datum_elevations(points)

    axis_norm = str(axis or "X").strip().lower()
    if axis_norm not in ("x", "y"):
        axis_norm = "x"

    slice_axis_idx = 0 if axis_norm == "x" else 1
    u_axis_idx = 1 if axis_norm == "x" else 0
    u_name = "y" if axis_norm == "x" else "x"
    u_label = "Y" if axis_norm == "x" else "X"
    v_label = "Z"

    if export_pngs and output_dir:
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

    pts_arr = _extract_xyz_array_numpy(points)
    if pts_arr is not None:
        c_arr = pts_arr[:, slice_axis_idx]
        u_arr = pts_arr[:, u_axis_idx]
        z_arr = pts_arr[:, 2]
        min_c = float(c_arr.min())
        max_c = float(c_arr.max())
        min_u = float(u_arr.min())
        max_u = float(u_arr.max())
        min_v = float(z_arr.min())
        max_v = float(z_arr.max())
    else:
        xyz_pts = []
        min_c = 1e30
        max_c = -1e30
        min_u = 1e30
        max_u = -1e30
        min_v = 1e30
        max_v = -1e30
        for p in points:
            if isinstance(p, (list, tuple)):
                xyz = (float(p[0]), float(p[1]), float(p[2]))
            else:
                xyz = _extract_xyz(p)
            xyz_pts.append(xyz)
            cv = xyz[slice_axis_idx]
            uv = xyz[u_axis_idx]
            zv = xyz[2]
            if cv < min_c:
                min_c = cv
            if cv > max_c:
                max_c = cv
            if uv < min_u:
                min_u = uv
            if uv > max_u:
                max_u = uv
            if zv < min_v:
                min_v = zv
            if zv > max_v:
                max_v = zv

    span = max_c - min_c
    if span < 0.05:
        return []

    # Shared (u, Z) bounding box with 0.5 ft margin
    min_u -= 0.5
    max_u += 0.5
    min_v -= 0.5
    max_v += 0.5

    span_u = max(0.1, max_u - min_u)
    span_v = max(0.1, max_v - min_v)

    if max_grid_dim is None:
        max_grid_dim = 512 if (HAS_CV2 or HAS_NUMPY) else 256
    else:
        max_grid_dim = int(max_grid_dim)

    px_per_ft = float(px_per_inch) * FT_TO_INCH
    max_span = max(span_u, span_v)
    if (max_span * px_per_ft) > float(max_grid_dim):
        px_per_ft = float(max_grid_dim) / max(max_span, 1.0)

    width = max(1, int(math.ceil(span_u * px_per_ft)))
    height = max(1, int(math.ceil(span_v * px_per_ft)))
    if width > max_grid_dim or height > max_grid_dim:
        scale = float(max_grid_dim) / float(max(width, height))
        px_per_ft = px_per_ft * scale
        width = max(1, int(math.ceil(span_u * px_per_ft)))
        height = max(1, int(math.ceil(span_v * px_per_ft)))

    grid_meta = {
        "origin_u": round(min_u, 4),
        "origin_v": round(min_v, 4),
        "px_per_ft": round(px_per_ft, 4),
        "width": width,
        "height": height,
        "u_label": u_label,
        "v_label": v_label
    }

    # Calculate step between vertical slices
    bw = max(0.02, float(band_width_ft))
    if (span / bw) <= max_slices:
        step = bw
        num_slices = int(math.ceil(span / step))
    else:
        step = span / float(max_slices)
        num_slices = max_slices

    half_bw = 0.5 * bw
    vert_slices = []
    png_jobs = []
    z_ceiling = datum.get("z_ceiling", 10.0)
    z_plenum_thresh = z_ceiling + 0.30

    if pts_arr is not None:
        cols_all = np.floor((u_arr - min_u) * px_per_ft).astype(np.int32)
        rows_all = np.floor((z_arr - min_v) * px_per_ft).astype(np.int32)
        in_bounds = (cols_all >= 0) & (cols_all < width) & (rows_all >= 0) & (rows_all < height)
        flat_all = np.where(in_bounds, rows_all * width + cols_all, -1)

        for i in range(num_slices):
            c_mid = min_c + (i + 0.5) * step
            c0 = c_mid - half_bw
            c1 = c_mid + half_bw
            mask = (c_arr >= c0) & (c_arr <= c1)
            cnt = int(np.count_nonzero(mask))
            if cnt < 4:
                continue

            u_band = u_arr[mask]
            z_band = z_arr[mask]
            plenum_cnt = int(np.count_nonzero(z_band > z_plenum_thresh))
            u_min_b = float(u_band.min())
            u_max_b = float(u_band.max())
            z_min_b = float(z_band.min())
            z_max_b = float(z_band.max())

            band_flat = flat_all[mask]
            valid_flat = band_flat[band_flat >= 0]
            active_cells, p98 = _rasterize_flat_indices_to_active_cells_numpy(valid_flat)

            v_idx = len(vert_slices)
            png_path = None
            if export_pngs and output_dir and cnt > 0:
                png_filename = "vert_{0}_{1:03d}.png".format(axis_norm, v_idx)
                png_path = os.path.join(output_dir, png_filename)
                png_jobs.append((png_path, width, height, None, px_per_ft, active_cells, grid_meta))

            vert_slices.append({
                "slice_index": v_idx,
                "slice_id": "VERT_{0}_{1:03d}".format(axis_norm.upper(), v_idx + 1),
                "axis": axis_norm,
                "coord_min": round(c0, 4),
                "coord_max": round(c1, 4),
                "coord_mid": round(c_mid, 4),
                "u_axis": u_name,
                "point_count": cnt,
                "plenum_point_count": plenum_cnt,
                "points_2d": [],
                "u_min": round(u_min_b, 4),
                "u_max": round(u_max_b, 4),
                "z_min": round(z_min_b, 4),
                "z_max": round(z_max_b, 4),
                "grid_meta": dict(grid_meta),
                "png_path": png_path,
                "grid": None,
                "active_cells": active_cells,
                "p98": round(p98, 2),
                "datum": datum
            })
    else:
        # Bucket points into vertical slices in O(N)
        band_buckets = [[] for _ in range(num_slices)]
        for xyz in xyz_pts:
            c_val = xyz[slice_axis_idx]
            i_min = int(math.floor((c_val - min_c - half_bw) / step))
            i_max = int(math.floor((c_val - min_c + half_bw) / step))
            if i_min < 0:
                i_min = 0
            if i_max >= num_slices:
                i_max = num_slices - 1
            for i in range(i_min, i_max + 1):
                c_mid = min_c + (i + 0.5) * step
                if (c_mid - half_bw) <= c_val <= (c_mid + half_bw):
                    band_buckets[i].append(xyz)

        for i in range(num_slices):
            band_pts = band_buckets[i]
            if len(band_pts) < 4:
                continue

            c_mid = min_c + (i + 0.5) * step
            c0 = c_mid - half_bw
            c1 = c_mid + half_bw

            # Extract 2D projected coordinates: u vs Z
            pts_2d = [(p[u_axis_idx], p[2]) for p in band_pts]

            # Audit points in plenum zone (above ceiling)
            plenum_cnt = 0
            z_min_b = band_pts[0][2]
            z_max_b = z_min_b
            u_min_b = band_pts[0][u_axis_idx]
            u_max_b = u_min_b
            for p in band_pts:
                u_v = p[u_axis_idx]
                z_v = p[2]
                if u_v < u_min_b:
                    u_min_b = u_v
                elif u_v > u_max_b:
                    u_max_b = u_v
                if z_v < z_min_b:
                    z_min_b = z_v
                elif z_v > z_max_b:
                    z_max_b = z_v
                if z_v > z_plenum_thresh:
                    plenum_cnt += 1

            norm_grid, active_cells, p98 = _rasterize_uv_grid(
                pts_2d, min_u, min_v, px_per_ft, width, height
            )

            v_idx = len(vert_slices)
            png_path = None
            if export_pngs and output_dir and len(band_pts) > 0:
                png_filename = "vert_{0}_{1:03d}.png".format(axis_norm, v_idx)
                png_path = os.path.join(output_dir, png_filename)
                png_jobs.append((png_path, width, height, norm_grid, px_per_ft, active_cells, grid_meta))

            slice_dict = {
                "slice_index": v_idx,
                "slice_id": "VERT_{0}_{1:03d}".format(axis_norm.upper(), v_idx + 1),
                "axis": axis_norm,
                "coord_min": round(c0, 4),
                "coord_max": round(c1, 4),
                "coord_mid": round(c_mid, 4),
                "u_axis": u_name,
                "point_count": len(band_pts),
                "plenum_point_count": plenum_cnt,
                "points_2d": pts_2d,
                "u_min": round(u_min_b, 4),
                "u_max": round(u_max_b, 4),
                "z_min": round(z_min_b, 4),
                "z_max": round(z_max_b, 4),
                "grid_meta": dict(grid_meta),
                "png_path": png_path,
                "grid": norm_grid,
                "active_cells": active_cells,
                "p98": round(p98, 2),
                "datum": datum
            }
            vert_slices.append(slice_dict)

    if png_jobs:
        _flush_png_jobs(png_jobs)

    return vert_slices


# =============================================================================
# 8. QUERY & ACCESSOR UTILITIES
# =============================================================================

def find_reference_slices(slices):
    """
    Extracts the standard architectural reference slices:
      - 4ft Plan Cut slice (is_ref_cut_4ft == True)
      - 7ft Door Header slice (is_door_header_7ft == True)

    Returns:
        dict: {"ref_cut_4ft": slice_dict or None, "door_header_7ft": slice_dict or None}
    """
    ref_4ft = None
    header_7ft = None

    for s in slices:
        if s.get("is_ref_cut_4ft") and ref_4ft is None:
            ref_4ft = s
        if s.get("is_door_header_7ft") and header_7ft is None:
            header_7ft = s
        if ref_4ft is not None and header_7ft is not None:
            break

    return {
        "ref_cut_4ft": ref_4ft,
        "door_header_7ft": header_7ft
    }


def get_slice_by_id(slices, slice_id):
    """Retrieves a slice dictionary by its slice_id string."""
    for s in slices:
        if s.get("slice_id") == slice_id:
            return s
    return None
