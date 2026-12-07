# -*- coding: utf-8 -*-
"""
AI Vision Advisor for Scan-to-BIM.
Renders orthographic 2D floorplan top-down raster images in pure Python (zlib + struct)
with zero external dependencies (Pillow not required), and interfaces with local Ollama
or Claude Vision endpoints to audit detected BIM elements.
"""

import math
import os
import sys
import json
import zlib
import struct
import base64
try:
    import urllib.request as urlreq
    import urllib.error as urlerr
except ImportError:
    import urllib2 as urlreq
    urlerr = urlreq


# =============================================================================
# PURE-PYTHON RASTER PNG ENCODER (zlib + struct)
# =============================================================================

def encode_png_rgb(width, height, rgb_buffer):
    """
    Encodes raw 24-bit RGB pixel buffer (length = width * height * 3) into valid PNG bytes.
    Zero external dependencies required.
    """
    raw_scanlines = bytearray()
    row_bytes = width * 3
    for y in range(height):
        # 0 = No filter byte for this scanline
        raw_scanlines.append(0)
        start_idx = y * row_bytes
        raw_scanlines.extend(rgb_buffer[start_idx : start_idx + row_bytes])

    compressed_idat = zlib.compress(bytes(raw_scanlines), level=6)

    png = bytearray(b"\x89PNG\r\n\x1a\n")

    # 1. IHDR Chunk: width, height, bit_depth=8, color_type=2 (RGB), comp=0, filter=0, interlace=0
    ihdr_data = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    png.extend(struct.pack(">I", 13))
    png.extend(b"IHDR")
    png.extend(ihdr_data)
    png.extend(struct.pack(">I", zlib.crc32(b"IHDR" + ihdr_data) & 0xFFFFFFFF))

    # 2. IDAT Chunk: compressed raster data
    png.extend(struct.pack(">I", len(compressed_idat)))
    png.extend(b"IDAT")
    png.extend(compressed_idat)
    png.extend(struct.pack(">I", zlib.crc32(b"IDAT" + compressed_idat) & 0xFFFFFFFF))

    # 3. IEND Chunk: trailer
    png.extend(struct.pack(">I", 0))
    png.extend(b"IEND")
    png.extend(struct.pack(">I", zlib.crc32(b"IEND") & 0xFFFFFFFF))

    return bytes(png)


def render_floorplan_png_bytes(points, detected_dict, width=512, height=512):
    """
    Renders top-down orthographic raster floorplan view of the point cloud and detected walls.
    If point_cloud_audit is present in detected_dict, renders noise samples in Red (239, 68, 68),
    inlier samples in Emerald Green (16, 185, 129), and fitted walls in Amber (245, 158, 11) with
    white endpoint dots.
    Otherwise renders raw point cloud scatter in cyan with amber walls.
    Returns raw PNG bytes starting with b'\\x89PNG'.
    """
    # Background: dark slate (RGB: 26, 32, 44)
    buffer = bytearray([26, 32, 44] * (width * height))

    audit = (detected_dict or {}).get("point_cloud_audit")
    has_audit = bool(audit and (audit.get("inlier_sample") or audit.get("noise_sample")))

    # Gather points for bounding box
    coord_pts = []
    if has_audit:
        for p in audit.get("inlier_sample", []):
            coord_pts.append((p[0], p[1]))
        for p in audit.get("noise_sample", []):
            coord_pts.append((p[0], p[1]))
    if points:
        for p in points:
            coord_pts.append((p[0], p[1]))

    if not coord_pts:
        return encode_png_rgb(width, height, buffer)

    min_x = min(p[0] for p in coord_pts)
    max_x = max(p[0] for p in coord_pts)
    min_y = min(p[1] for p in coord_pts)
    max_y = max(p[1] for p in coord_pts)

    span_x = max_x - min_x
    span_y = max_y - min_y
    if span_x < 1.0:
        span_x = 1.0
    if span_y < 1.0:
        span_y = 1.0

    margin = 32
    draw_w = width - 2 * margin
    draw_h = height - 2 * margin
    scale = min(draw_w / span_x, draw_h / span_y)

    cx = (min_x + max_x) / 2.0
    cy = (min_y + max_y) / 2.0
    img_cx = width / 2.0
    img_cy = height / 2.0

    def world_to_pixel(wx, wy):
        # Invert Y for screen raster coordinates
        px = int(round(img_cx + (wx - cx) * scale))
        py = int(round(img_cy - (wy - cy) * scale))
        return px, py

    def set_pixel(px, py, r, g, b):
        if 0 <= px < width and 0 <= py < height:
            idx = (py * width + px) * 3
            buffer[idx] = r
            buffer[idx + 1] = g
            buffer[idx + 2] = b

    if has_audit:
        # 1a. Draw noise sample points as 2x2 Red / Coral (239, 68, 68) pixels
        for p in audit.get("noise_sample", []):
            px, py = world_to_pixel(p[0], p[1])
            set_pixel(px, py, 239, 68, 68)
            set_pixel(px + 1, py, 239, 68, 68)
            set_pixel(px, py + 1, 239, 68, 68)
            set_pixel(px + 1, py + 1, 239, 68, 68)

        # 1b. Draw inlier sample points as 2x2 Emerald Green (16, 185, 129) pixels
        for p in audit.get("inlier_sample", []):
            px, py = world_to_pixel(p[0], p[1])
            set_pixel(px, py, 16, 185, 129)
            set_pixel(px + 1, py, 16, 185, 129)
            set_pixel(px, py + 1, 16, 185, 129)
            set_pixel(px + 1, py + 1, 16, 185, 129)

    else:
        # 1. Scatter point cloud points (cyan / slate blue tint)
        for p in (points or []):
            px, py = world_to_pixel(p[0], p[1])
            r = p[3] if len(p) > 3 and p[3] != 128 else 96
            g = p[4] if len(p) > 4 and p[4] != 128 else 165
            b = p[5] if len(p) > 5 and p[5] != 128 else 250
            set_pixel(px, py, r, g, b)

    # 2. Draw detected walls (amber / gold lines with 3px thickness)
    walls = (detected_dict or {}).get("walls", [])
    for w in walls:
        sp = w.get("start_point", [0, 0, 0])
        ep = w.get("end_point", [0, 0, 0])
        x0, y0 = world_to_pixel(sp[0], sp[1])
        x1, y1 = world_to_pixel(ep[0], ep[1])

        # Bresenham's line algorithm with 3-pixel thickness
        dx = abs(x1 - x0)
        dy = -abs(y1 - y0)
        sx = 1 if x0 < x1 else -1
        sy = 1 if y0 < y1 else -1
        err = dx + dy

        curr_x, curr_y = x0, y0
        while True:
            for ox in (-1, 0, 1):
                for oy in (-1, 0, 1):
                    set_pixel(curr_x + ox, curr_y + oy, 245, 158, 11)  # Amber
            if curr_x == x1 and curr_y == y1:
                break
            e2 = 2 * err
            if e2 >= dy:
                err += dy
                curr_x += sx
            if e2 <= dx:
                err += dx
                curr_y += sy

        # White endpoint dots
        if has_audit:
            for epx, epy in ((x0, y0), (x1, y1)):
                for ox in (-1, 0, 1):
                    for oy in (-1, 0, 1):
                        set_pixel(epx + ox, epy + oy, 255, 255, 255)

    return encode_png_rgb(width, height, buffer)


def render_floorplan_png_base64(points, detected_dict, width=512, height=512):
    """
    Renders top-down orthographic raster floorplan view of the point cloud and detected walls.
    Returns base64-encoded string of the PNG bytes.
    """
    png_bytes = render_floorplan_png_bytes(points, detected_dict, width, height)
    return base64.b64encode(png_bytes).decode("ascii")


# =============================================================================
# VISION ADVISOR LLM / VLM REFINEMENT
# =============================================================================

def refine_candidates(detected_dict, points, params):
    """
    Optionally queries a Vision Language Model (Ollama or Claude) with the floorplan image
    to identify missing wall segments or false positives.
    Fails gracefully offline returning the unmodified detected_dict.
    """
    vision_mode = str(params.get("vision_mode", "off")).lower()
    if vision_mode == "off":
        return detected_dict

    vision_model = str(params.get("vision_model", "llama3.2-vision"))

    try:
        b64_image = render_floorplan_png_base64(points, detected_dict, width=512, height=512)
    except Exception as ex:
        detected_dict["vision_status"] = "skipped: image render error - {}".format(str(ex))
        return detected_dict

    if vision_mode == "ollama":
        # Query local Ollama instance (http://localhost:11434/api/generate)
        url = "http://localhost:11434/api/generate"
        payload = {
            "model": vision_model,
            "prompt": (
                "You are an expert Scan-to-BIM auditor. Analyze this top-down floorplan rendering. "
                "Points are in blue/cyan, detected walls are in amber. "
                "Verify whether all perimeter walls form closed rooms and report any missing corners."
            ),
            "images": [b64_image],
            "stream": False
        }
        try:
            req_data = json.dumps(payload).encode("utf-8")
            req = urlreq.Request(
                url,
                data=req_data,
                headers={"Content-Type": "application/json"}
            )
            resp = urlreq.urlopen(req, timeout=2.5)
            try:
                status_code = getattr(resp, "status", None) or getattr(resp, "code", None) or (resp.getcode() if hasattr(resp, "getcode") else 200)
                if status_code == 200:
                    resp_json = json.loads(resp.read().decode("utf-8"))
                    advice = resp_json.get("response", "")
                    detected_dict["vision_status"] = "success"
                    detected_dict["vision_advice"] = advice
                else:
                    detected_dict["vision_status"] = "skipped: Ollama returned HTTP {}".format(status_code)
            finally:
                if hasattr(resp, "close"):
                    resp.close()
        except (urlerr.URLError, urlerr.HTTPError, OSError, Exception) as ex:
            detected_dict["vision_status"] = "skipped: Ollama offline or unreachable ({})".format(str(ex))
        except Exception as ex:
            detected_dict["vision_status"] = "skipped: Ollama request failed ({})".format(str(ex))

    elif vision_mode == "claude":
        # Query Anthropic Claude Vision API
        api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
        if not api_key:
            detected_dict["vision_status"] = "skipped: ANTHROPIC_API_KEY not set"
            return detected_dict

        url = "https://api.anthropic.com/v1/messages"
        payload = {
            "model": "claude-3-5-sonnet-20241022",
            "max_tokens": 1024,
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "image",
                            "source": {
                                "type": "base64",
                                "media_type": "image/png",
                                "data": b64_image
                            }
                        },
                        {
                            "type": "text",
                            "text": (
                                "You are an expert Scan-to-BIM auditor. Audit this floorplan. "
                                "Points are blue/cyan, detected walls are amber. "
                                "List any missing wall segments or geometry anomalies concisely."
                            )
                        }
                    ]
                }
            ]
        }
        try:
            req_data = json.dumps(payload).encode("utf-8")
            req = urlreq.Request(
                url,
                data=req_data,
                headers={
                    "Content-Type": "application/json",
                    "x-api-key": api_key,
                    "anthropic-version": "2023-06-01"
                }
            )
            resp = urlreq.urlopen(req, timeout=5.0)
            try:
                status_code = getattr(resp, "status", None) or getattr(resp, "code", None) or (resp.getcode() if hasattr(resp, "getcode") else 200)
                if status_code == 200:
                    resp_json = json.loads(resp.read().decode("utf-8"))
                    content_blocks = resp_json.get("content", [])
                    text_parts = [b.get("text", "") for b in content_blocks if b.get("type") == "text"]
                    detected_dict["vision_status"] = "success"
                    detected_dict["vision_advice"] = "\n".join(text_parts)
                else:
                    detected_dict["vision_status"] = "skipped: Claude API returned HTTP {}".format(status_code)
            finally:
                if hasattr(resp, "close"):
                    resp.close()
        except (urlerr.URLError, urlerr.HTTPError, OSError, Exception) as ex:
            detected_dict["vision_status"] = "skipped: Claude API failed ({})".format(str(ex))

    else:
        detected_dict["vision_status"] = "skipped: unknown vision_mode '{}'".format(vision_mode)

    return detected_dict
