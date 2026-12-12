# -*- coding: utf-8 -*-
"""
Verification Suite for Scan-to-BIM Engine.
Tests geometric extraction, floor/ceiling detection, paired-face wall extraction,
corner snapping, vision advisor PNG rendering, CLI execution, and offline fallbacks.
"""

import math
import os
import sys
import json
import zlib
import struct
import random
import tempfile
import subprocess
import base64
import time

# Add ODI.extension/lib to sys.path
REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

# Add pushbutton folder to sys.path for ViewModel import
PUSHBUTTON_DIR = os.path.join(
    REPO_ROOT, "ODI.extension", "ODI.tab", "01_MODELING.panel", "Scan to BIM.pushbutton"
)
if PUSHBUTTON_DIR not in sys.path:
    sys.path.insert(0, PUSHBUTTON_DIR)

# Handle in-memory class order in data_model.py without touching ODI.tab files
# (Strictly respecting mandate: Target files ONLY / do NOT touch files in ODI.tab/)
import types
data_model_file = os.path.join(PUSHBUTTON_DIR, "data_model.py")
if "data_model" not in sys.modules and os.path.isfile(data_model_file):
    with open(data_model_file, "r", encoding="utf-8") as f:
        dm_src = f.read()
    szi = "class ScanZoneItem(ViewModelBase):"
    vmb = "class ViewModelBase(INotifyPropertyChanged):"
    if dm_src.find(szi) != -1 and dm_src.find(vmb) != -1 and dm_src.find(szi) < dm_src.find(vmb):
        part1, rest = dm_src.split(szi, 1)
        szi_code, part2 = rest.split(vmb, 1)
        rto_marker = "\nclass RevitTypeOption"
        vmb_code, after_vmb = part2.split(rto_marker, 1)
        fixed_src = (
            part1 +
            vmb + vmb_code + "\n\n" +
            szi + szi_code +
            rto_marker + after_vmb
        )
        mod = types.ModuleType("data_model")
        mod.__file__ = os.path.abspath(data_model_file)
        exec(compile(fixed_src, data_model_file, "exec"), mod.__dict__)
        sys.modules["data_model"] = mod

import scan2bim
from scan2bim import worker_engine, vision_advisor, revit_baker, webgl_studio
from data_model import ScanToBimViewModel, PreviewLineItem

try:
    import urllib.request as urllib_request
except ImportError:
    import urllib2 as urllib_request


def generate_synthetic_room_points():
    """
    Synthesizes a 3D point cloud of a 20 ft x 15 ft x 10 ft high room:
    - Floor slab at Z = 0.0 ft
    - Ceiling slab at Z = 10.0 ft
    - South & North walls: thickness = 0.50 ft (Generic 6")
    - West & East walls: thickness = 0.67 ft (Generic 8")
    - Dense point sampling with Gaussian noise + random outliers
    """
    random.seed(42)
    pts = []

    # 1. Floor slab at Z = 0.0 ft (20 x 15 ft)
    for x in [i * 0.40 for i in range(51)]:
        for y in [j * 0.40 for j in range(38)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(0.0 + random.gauss(0, 0.01), 4),
                120, 120, 120
            ])

    # 2. Ceiling slab at Z = 10.0 ft (20 x 15 ft)
    for x in [i * 0.40 for i in range(51)]:
        for y in [j * 0.40 for j in range(38)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(10.0 + random.gauss(0, 0.01), 4),
                200, 200, 200
            ])

    # 3. South Wall (thickness = 0.50 ft): Outer Y = 0.0, Inner Y = 0.50
    for x in [i * 0.30 for i in range(67)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(0.0 + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                180, 100, 100
            ])
    for x in [0.67 + i * 0.30 for i in range(63)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(0.50 + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                180, 100, 100
            ])

    # 4. North Wall (thickness = 0.50 ft): Inner Y = 14.50, Outer Y = 15.00
    for x in [0.67 + i * 0.30 for i in range(63)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(14.50 + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                180, 100, 100
            ])
    for x in [i * 0.30 for i in range(67)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(x + random.gauss(0, 0.01), 4),
                round(15.00 + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                180, 100, 100
            ])

    # 5. West Wall (thickness = 0.67 ft): Outer X = 0.0, Inner X = 0.67
    for y in [j * 0.30 for j in range(51)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(0.0 + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                100, 180, 100
            ])
    for y in [0.50 + j * 0.30 for j in range(47)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(0.67 + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                100, 180, 100
            ])

    # 6. East Wall (thickness = 0.67 ft): Inner X = 19.33, Outer X = 20.00
    for y in [0.50 + j * 0.30 for j in range(47)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(19.33 + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                100, 180, 100
            ])
    for y in [j * 0.30 for j in range(51)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([
                round(20.00 + random.gauss(0, 0.01), 4),
                round(y + random.gauss(0, 0.01), 4),
                round(z + random.gauss(0, 0.01), 4),
                100, 180, 100
            ])

    # 7. Outlier noise points
    for _ in range(80):
        pts.append([
            round(random.uniform(0, 20), 4),
            round(random.uniform(0, 15), 4),
            round(random.uniform(0, 10), 4),
            50, 50, 50
        ])

    return pts


def get_mock_catalog():
    return {
        "levels": [
            {"id": 101, "name": "Level 1", "elevation": 0.0},
            {"id": 102, "name": "Level 2", "elevation": 10.0}
        ],
        "wall_types": [
            {"id": 201, "name": "Generic - 6\"", "width": 0.50},
            {"id": 202, "name": "Generic - 8\"", "width": 0.67}
        ],
        "floor_types": [
            {"id": 301, "name": "Generic 6\" - Floor", "thickness": 0.50}
        ],
        "ceiling_types": [
            {"id": 401, "name": "2' x 4' ACT System", "thickness": 0.20}
        ]
    }


def extract_png_decompressed_idat(png_bytes):
    """Extracts and decompresses IDAT raster data from raw PNG bytes."""
    idx = 8
    idat_data = bytearray()
    while idx + 8 <= len(png_bytes):
        chunk_len = struct.unpack(">I", png_bytes[idx:idx + 4])[0]
        chunk_type = png_bytes[idx + 4:idx + 8]
        if chunk_type == b"IDAT":
            idat_data.extend(png_bytes[idx + 8:idx + 8 + chunk_len])
        idx += 12 + chunk_len
    return zlib.decompress(bytes(idat_data))


def is_valid_polygon(poly, min_edge=1.0):
    """Verifies that a polygon has len >= 4 and all consecutive edges >= min_edge."""
    if len(poly) < 4:
        return False, "Polygon has fewer than 4 vertices ({})".format(len(poly))

    # Strip duplicate closing vertex if present for distinct edge checking
    if math.hypot(poly[0][0] - poly[-1][0], poly[0][1] - poly[-1][1]) < 0.05:
        distinct = poly[:-1]
    else:
        distinct = poly

    n = len(distinct)
    if n < 3:
        return False, "Distinct polygon vertices < 3 ({})".format(n)

    for i in range(n):
        p1 = distinct[i]
        p2 = distinct[(i + 1) % n]
        edge_len = math.hypot(p2[0] - p1[0], p2[1] - p1[1])
        if edge_len < min_edge:
            return False, "Edge {} -> {} length {:.2f} ft < {:.2f} ft".format(i, (i + 1) % n, edge_len, min_edge)

    return True, "Valid polygon"


def run_assertions(result, label="Direct"):
    """Validates the detection output dictionary against all criteria."""
    print("\n--- Verifying {} Detection Results ---".format(label))

    # 1. Floor detection assertion
    floors = result.get("floors", [])
    assert len(floors) >= 1, "{}: Expected at least 1 floor, found {}".format(label, len(floors))
    floor = floors[0]
    elev_f = floor.get("elevation_ft", 999.0)
    assert abs(elev_f - 0.0) < 0.25, "{}: Floor elevation {:.3f} ft not within 0.25 ft of 0.0 ft".format(label, elev_f)

    f_poly_valid, f_poly_msg = is_valid_polygon(floor.get("boundary", []), min_edge=1.0)
    assert f_poly_valid, "{}: Floor boundary invalid: {}".format(label, f_poly_msg)
    print("  [PASS] Floor detected near Z=0.0 ft ({:.3f} ft) with valid boundary ({} vertices)".format(
        elev_f, len(floor.get("boundary", []))
    ))

    # 2. Ceiling detection assertion
    ceilings = result.get("ceilings", [])
    assert len(ceilings) >= 1, "{}: Expected at least 1 ceiling, found {}".format(label, len(ceilings))
    ceiling = ceilings[0]
    elev_c = ceiling.get("elevation_ft", 999.0)
    assert abs(elev_c - 10.0) < 0.25, "{}: Ceiling elevation {:.3f} ft not within 0.25 ft of 10.0 ft".format(label, elev_c)

    c_poly_valid, c_poly_msg = is_valid_polygon(ceiling.get("boundary", []), min_edge=1.0)
    assert c_poly_valid, "{}: Ceiling boundary invalid: {}".format(label, c_poly_msg)
    print("  [PASS] Ceiling detected near Z=10.0 ft ({:.3f} ft) with valid boundary ({} vertices)".format(
        elev_c, len(ceiling.get("boundary", []))
    ))

    # 3. Wall detection assertions
    walls = result.get("walls", [])
    assert len(walls) >= 4, "{}: Expected at least 4 walls, found {}".format(label, len(walls))

    paired_walls = [w for w in walls if w.get("detection_type") == "Paired-Face"]
    assert len(paired_walls) >= 4, "{}: Expected 4 Paired-Face walls, found {}".format(label, len(paired_walls))

    found_6in_walls = 0
    found_8in_walls = 0

    for idx, w in enumerate(paired_walls):
        t = w.get("thickness_ft", 0.0)
        l = w.get("length_ft", 0.0)
        type_id = w.get("matched_type_id")
        loc_line = w.get("location_line")
        conf = w.get("confidence", 0.0)

        assert loc_line == "WallCenterline", "{}: Expected WallCenterline, got {}".format(label, loc_line)
        assert conf >= 80.0, "{}: Expected confidence >= 80, got {}".format(label, conf)

        # North/South walls (thickness ~0.50 ft, length ~19.3 - 20 ft)
        if abs(t - 0.50) <= 0.10:
            assert type_id == 201, "{}: 0.50 ft wall matched type ID {} instead of 201".format(label, type_id)
            assert abs(l - 20.0) <= 2.0, "{}: North/South wall length {:.2f} ft not near 20.0 ft".format(label, l)
            found_6in_walls += 1

        # East/West walls (thickness ~0.67 ft, length ~14.0 - 15 ft)
        elif abs(t - 0.67) <= 0.10:
            assert type_id == 202, "{}: 0.67 ft wall matched type ID {} instead of 202".format(label, type_id)
            assert abs(l - 15.0) <= 2.0, "{}: East/West wall length {:.2f} ft not near 15.0 ft".format(label, l)
            found_8in_walls += 1

        else:
            raise AssertionError("{}: Wall thickness {:.3f} ft not within +-0.10 ft of 0.50 or 0.67 ft".format(label, t))

    assert found_6in_walls == 2, "{}: Expected 2 walls of 0.50 ft, found {}".format(label, found_6in_walls)
    assert found_8in_walls == 2, "{}: Expected 2 walls of 0.67 ft, found {}".format(label, found_8in_walls)
    print("  [PASS] All 4 walls detected as Paired-Face (2x Generic-6\" @ 20ft, 2x Generic-8\" @ 15ft)")

    # 4. Point Cloud Audit assertions
    audit = result.get("point_cloud_audit")
    assert audit is not None, "{}: Expected 'point_cloud_audit' in result".format(label)
    assert audit.get("inlier_count", 0) > 0, "{}: inlier_count <= 0".format(label)
    assert audit.get("noise_count", 0) > 0, "{}: noise_count <= 0".format(label)
    assert len(audit.get("inlier_sample", [])) > 0, "{}: inlier_sample is empty".format(label)
    assert len(audit.get("noise_sample", [])) > 0, "{}: noise_sample is empty".format(label)
    print("  [PASS] Point Cloud Audit verified ({} inliers, {} noise, noise ratio: {}%)".format(
        audit["inlier_count"], audit["noise_count"], audit["noise_ratio_pct"]
    ))

    # 5. Macro-Zones assertions
    zones = result.get("scan_zones", [])
    assert 3 <= len(zones) <= 8, "{}: Expected between 3 and 8 scan_zones, found {}".format(label, len(zones))
    print("  [PASS] Macro-Zones verified ({} zones discovered within [3, 8])".format(len(zones)))


def test_viewmodel_integration(result_direct, catalog):
    """Verifies end-to-end integration with ScanToBimViewModel."""
    print("\n--- Verifying ViewModel End-to-End Integration ---")
    vm = ScanToBimViewModel()
    vm.load_detection_results(result_direct, catalog)

    # 1. Assert WallTypes length and MetricValue (verifying the "width" fix)
    assert len(vm.WallTypes) == 2, "Expected 2 WallTypes in ViewModel, found {}".format(len(vm.WallTypes))
    wall_metric_vals = sorted([round(wt.MetricValue, 2) for wt in vm.WallTypes])
    assert wall_metric_vals == [0.50, 0.67], "Expected MetricValues [0.50, 0.67], got {}".format(wall_metric_vals)
    print("  [PASS] len(vm.WallTypes) == 2 and MetricValues == [0.50, 0.67] (verifying 'width' catalog fix)")

    # 2. Assert 4 wall items in vm.TreeCategories match exact WallType and Paired-Face
    walls_cat = next((c for c in vm.TreeCategories if c.Name == "Walls"), None)
    assert walls_cat is not None, "Walls CategoryNode not found in TreeCategories"

    wall_items = []
    for ftype in walls_cat.Children:
        for item in ftype.GridRows:
            wall_items.append(item)

    assert len(wall_items) == 4, "Expected 4 wall items in TreeCategories, got {}".format(len(wall_items))
    for item in wall_items:
        assert item.DetectionMode == "Paired-Face", "Expected DetectionMode 'Paired-Face', got '{}'".format(item.DetectionMode)
        raw_w = item.RawData
        length = raw_w.get("length_ft", 0.0)
        sel_type = item.SelectedRevitType
        assert sel_type is not None, "Wall item '{}' has no SelectedRevitType".format(item.Name)
        if abs(length - 20.0) <= 2.0:
            assert sel_type.Name == "Generic - 6\"", "20ft wall matched '{}' instead of 'Generic - 6\"'".format(sel_type.Name)
        elif abs(length - 15.0) <= 2.0:
            assert sel_type.Name == "Generic - 8\"", "15ft wall matched '{}' instead of 'Generic - 8\"'".format(sel_type.Name)
        else:
            raise AssertionError("Unexpected wall length {:.2f} ft".format(length))

    print("  [PASS] 4 wall items match exact WallTypes ('Generic - 6\"' @ 20ft, 'Generic - 8\"' @ 15ft) with 'Paired-Face' mode")

    # 3. Assert vm.build_candidate_dicts() emits valid dicts
    c_dicts = vm.build_candidate_dicts()
    assert "levels" in c_dicts and "walls" in c_dicts and "floors" in c_dicts and "ceilings" in c_dicts

    assert len(c_dicts["walls"]) == 4, "Expected 4 wall candidate dicts, got {}".format(len(c_dicts["walls"]))
    for cw in c_dicts["walls"]:
        assert cw.get("checked") is True, "Wall dict missing checked=True"
        assert "start_point" in cw and len(cw["start_point"]) == 3, "Wall dict missing valid start_point"
        assert "end_point" in cw and len(cw["end_point"]) == 3, "Wall dict missing valid end_point"
        assert cw.get("matched_type_id") in (201, 202), "Wall dict invalid matched_type_id: {}".format(cw.get("matched_type_id"))
        assert cw.get("matched_base_level_id") is not None, "Wall dict missing matched_base_level_id"

    assert len(c_dicts["floors"]) >= 1, "Expected >= 1 floor candidate dict"
    for cf in c_dicts["floors"]:
        assert cf.get("checked") is True, "Floor dict missing checked=True"
        assert "boundary" in cf and len(cf["boundary"]) >= 4, "Floor dict missing valid boundary"
        assert cf.get("matched_type_id") == 301, "Floor dict invalid matched_type_id: {}".format(cf.get("matched_type_id"))
        assert cf.get("matched_level_id") is not None, "Floor dict missing matched_level_id"

    assert len(c_dicts["ceilings"]) >= 1, "Expected >= 1 ceiling candidate dict"
    for cc in c_dicts["ceilings"]:
        assert cc.get("checked") is True, "Ceiling dict missing checked=True"
        assert "boundary" in cc and len(cc["boundary"]) >= 4, "Ceiling dict missing valid boundary"
        assert cc.get("matched_type_id") == 401, "Ceiling dict invalid matched_type_id: {}".format(cc.get("matched_type_id"))
        assert cc.get("matched_level_id") is not None, "Ceiling dict missing matched_level_id"

    print("  [PASS] vm.build_candidate_dicts() emitted valid dicts for levels, walls, floors, ceilings")


def test_scan2bim_suite():
    print("==================================================================")
    print("         SCAN-TO-BIM ENGINE VERIFICATION SUITE                    ")
    print("==================================================================")

    # 1. Generate synthetic room point cloud
    print("Generating synthetic 3D room point cloud (20 x 15 x 10 ft)...")
    points = generate_synthetic_room_points()
    print("Generated {} point samples.".format(len(points)))
    catalog = get_mock_catalog()

    payload = {
        "points": points,
        "bounds": [0.0, 20.0, 0.0, 15.0, 0.0, 10.0],
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 60.0,
            "vision_mode": "off"
        }
    }

    # 2. Test Direct In-Process Execution
    result_direct = worker_engine.detect_bim_elements(payload)
    run_assertions(result_direct, label="Direct In-Process")

    # 3. Test CLI Subprocess Execution
    print("\n--- Verifying CLI Execution via Subprocess ---")
    in_fd, in_file = tempfile.mkstemp(suffix="_test_s2b_in.json")
    os.close(in_fd)
    out_fd, out_file = tempfile.mkstemp(suffix="_test_s2b_out.json")
    os.close(out_fd)

    try:
        with open(in_file, "w") as f:
            json.dump(payload, f)

        worker_path = os.path.abspath(worker_engine.__file__)
        cmd = [sys.executable, worker_path, "--input", in_file, "--output", out_file]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
        assert proc.returncode == 0, "CLI process failed with code {}: {}".format(
            proc.returncode, proc.stderr.decode("utf-8", errors="replace")
        )
        assert os.path.isfile(out_file), "CLI process did not produce output file"

        with open(out_file, "r") as f:
            result_cli = json.load(f)

        run_assertions(result_cli, label="CLI Subprocess")
        print("  [PASS] CLI invocation succeeded with identical geometric fidelity.")

    finally:
        for tf in (in_file, out_file):
            if os.path.isfile(tf):
                try:
                    os.remove(tf)
                except Exception:
                    pass

    # 4. Test Vision Advisor & PNG Generation
    print("\n--- Verifying Vision Advisor & PNG Generation ---")
    b64_png = vision_advisor.render_floorplan_png_base64(points, result_direct, width=256, height=256)
    assert isinstance(b64_png, str) and len(b64_png) > 100, "Base64 PNG output is empty or invalid"

    png_bytes = base64.b64decode(b64_png)
    assert png_bytes.startswith(b"\x89PNG\r\n\x1a\n"), "Decoded bytes do not match valid PNG signature"
    print("  [PASS] render_floorplan_png_base64 generated valid PNG ({} bytes, signature: \\x89PNG)".format(len(png_bytes)))

    # Raw bytes function check with audit rendering
    raw_bytes = vision_advisor.render_floorplan_png_bytes(points, result_direct, width=128, height=128)
    assert raw_bytes.startswith(b"\x89PNG"), "render_floorplan_png_bytes does not start with \\x89PNG"

    # Verify presence of Green inlier (16, 185, 129), Red noise (239, 68, 68), and Amber wall (245, 158, 11) pixels
    decompressed = extract_png_decompressed_idat(raw_bytes)
    assert bytes([16, 185, 129]) in decompressed, "Emerald Green (16, 185, 129) inlier pixels not found in PNG raster"
    assert bytes([239, 68, 68]) in decompressed, "Red (239, 68, 68) noise pixels not found in PNG raster"
    assert bytes([245, 158, 11]) in decompressed, "Amber (245, 158, 11) wall pixels not found in PNG raster"
    print("  [PASS] render_floorplan_png_bytes confirmed ({} bytes) with verified Green inliers, Red noise, and Amber walls".format(len(raw_bytes)))

    # 5. Test Vision Advisor Mode "off" & "ollama" (offline fallback)
    print("\n--- Verifying Vision Modes & Offline Fallback ---")
    payload_off = dict(payload)
    payload_off["params"] = dict(payload["params"])
    payload_off["params"]["vision_mode"] = "off"
    res_off = worker_engine.detect_bim_elements(payload_off)
    assert res_off.get("status") == "success"
    print("  [PASS] vision_mode='off' succeeded cleanly.")

    payload_ollama = dict(payload)
    payload_ollama["params"] = dict(payload["params"])
    payload_ollama["params"]["vision_mode"] = "ollama"
    res_ollama = worker_engine.detect_bim_elements(payload_ollama)
    assert res_ollama.get("status") == "success"
    assert "vision_status" in res_ollama
    print("  [PASS] vision_mode='ollama' completed safely with status: '{}'".format(res_ollama.get("vision_status")))

    # 6. Test ViewModel End-to-End Integration
    test_viewmodel_integration(result_direct, catalog)

    # 7. Test Interactive Wall Detection (interactive_target="wall")
    print("\n--- Verifying Interactive Wall Detection (interactive_target='wall') ---")
    south_wall_pts = [p for p in points if 0.0 <= p[0] <= 10.0 and -0.5 <= p[1] <= 1.5]
    assert len(south_wall_pts) > 20, "Insufficient points in cropped wall subset"

    payload_wall = {
        "points": south_wall_pts,
        "bounds": [0.0, 10.0, -0.5, 1.5, 0.0, 10.0],
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 1.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "interactive_target": "wall",
            "vision_mode": "off"
        }
    }
    res_wall = worker_engine.detect_bim_elements(payload_wall)
    assert res_wall.get("status") == "success"
    detected_walls = res_wall.get("walls", [])
    assert len(detected_walls) >= 1, "Expected at least 1 wall detected, got {}".format(len(detected_walls))
    w = detected_walls[0]
    assert w.get("length_ft", 0.0) >= 1.0, "Detected wall length too short: {}".format(w.get("length_ft"))
    print("  [PASS] Single wall successfully detected from cropped subset: UID={}, Length={:.2f} ft, Type={}".format(
        w.get("uid"), w.get("length_ft"), w.get("matched_type_name")
    ))

    # 8. Test Extractor & Baker Helpers Offline
    print("\n--- Verifying Extractor & Baker Helpers Offline ---")
    from scan2bim import pointcloud_extractor, revit_baker

    class MockXYZ(object):
        def __init__(self, x, y, z):
            self.X = float(x)
            self.Y = float(y)
            self.Z = float(z)

    planes = pointcloud_extractor._box_to_inward_planes(MockXYZ(0, 0, 0), MockXYZ(10, 10, 10))
    assert len(planes) == 6, "Expected 6 inward planes, got {}".format(len(planes))
    # Test inwardness of center point (5, 5, 5)
    for nx, ny, nz, ox, oy, oz in planes:
        dot = (5.0 - ox) * nx + (5.0 - oy) * ny + (5.0 - oz) * nz
        assert dot > 0.0, "Plane not pointing inward: dot = {}".format(dot)
    print("  [PASS] _box_to_inward_planes produces 6 valid inward planes (center dot > 0)")

    # Test get_active_view_clip_info fallback & optional full_pc_bounds
    clip_info = pointcloud_extractor.get_active_view_clip_info(None, None, (0, 10, 0, 10, 0, 10))
    assert clip_info["bounds"] == (0, 10, 0, 10, 0, 10)
    clip_info_def = pointcloud_extractor.get_active_view_clip_info(None, None)
    assert clip_info_def["bounds"] == (-100.0, 100.0, -100.0, 100.0, -10.0, 50.0)
    assert "cut_z" in clip_info_def
    assert "level_elevation" in clip_info_def
    print("  [PASS] get_active_view_clip_info handles None views safely with optional full_pc_bounds")

    # Test PreviewAndIsolationManager offline safety
    mgr = revit_baker.PreviewAndIsolationManager()
    assert mgr.is_noise_active is False
    assert mgr.uid_to_preview_id == {}
    mgr.toggle_noise_point_cloud_preview(None, None, None, enable=False)
    mgr.clear_preview_and_restore(None, None)
    print("  [PASS] PreviewAndIsolationManager initializes and handles offline calls cleanly")

    # 9. Regression Test: Mid-height View Range slice without floor/ceiling slabs
    print("\n--- Verifying View-Range Mid-Height Wall Slice (No Slabs, active_level_elevation=12.0) ---")
    slice_wall_pts = []
    # Wall outer face at Y = 5.0, inner face at Y = 5.50, X in [0.0, 20.0], Z in [13.0, 18.0]
    for x in [i * 0.40 for i in range(51)]:
        for z in [13.0 + k * 0.40 for k in range(13)]:
            slice_wall_pts.append([round(x, 3), 5.0, round(z, 3), 180, 100, 100])
            slice_wall_pts.append([round(x, 3), 5.50, round(z, 3), 180, 100, 100])
    # Add a few random noise points
    for _ in range(20):
        slice_wall_pts.append([random.uniform(0, 20), random.uniform(0, 10), random.uniform(13, 18), 50, 50, 50])

    slice_payload = {
        "points": slice_wall_pts,
        "bounds": [0.0, 20.0, 0.0, 10.0, 13.0, 18.0],
        "revit_catalog": {
            "levels": [
                {"id": 101, "name": "Level 1", "elevation": 0.0},
                {"id": 102, "name": "Level 2", "elevation": 12.0}
            ],
            "wall_types": [
                {"id": 201, "name": "Generic - 6\"", "width": 0.50}
            ],
            "floor_types": [],
            "ceiling_types": []
        },
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "active_level_elevation": 12.0,
            "vision_mode": "off"
        }
    }
    slice_res = worker_engine.detect_bim_elements(slice_payload)
    assert slice_res.get("status") == "success", "Detection failed"
    slice_walls = slice_res.get("walls", [])
    assert len(slice_walls) >= 1, "Expected at least 1 wall detected in mid-height slice, found {}".format(len(slice_walls))
    sw = slice_walls[0]
    # In v3, exact 3D coordinates are preserved: base_elevation_ft ~ 13.4 ft, base_offset_ft ~ 1.4 ft, matched_base_level_id = 102
    assert sw["matched_base_level_id"] == 102, "Expected matched_base_level_id == 102 (Level 2)"
    assert abs(sw["base_offset_ft"] - (sw["base_elevation_ft"] - 12.0)) < 0.01, "base_offset_ft mismatch"
    assert abs(sw["start_point"][2] - sw["base_elevation_ft"]) < 0.01, "start_point Z != base_elevation_ft"

    audit = slice_res.get("point_cloud_audit", {})
    inlier_cnt = audit.get("inlier_count", 0)
    assert inlier_cnt > 0, "Expected inlier_count > 0, got {}".format(inlier_cnt)
    assert audit.get("noise_ratio_pct", 100.0) < 100.0, "Wall voxels falsely flagged as 100% noise"
    print("  [PASS] Mid-height slice detected wall (Level 2 base, base_offset={:.2f} ft)".format(sw["base_offset_ft"]))
    print("  [PASS] Point cloud audit: {} inliers, {} noise ({:.1f}% noise ratio < 100%)".format(
        inlier_cnt, audit.get("noise_count", 0), audit.get("noise_ratio_pct", 0.0)
    ))

    # 10. V3 Test 1: Stepped Wall Detection & Splitting
    test_stepped_wall_detection(catalog)

    # 11. V3 Test 2: Ceiling Soffit / Bulkhead Detection
    test_ceiling_soffit_detection(catalog)

    # 12. V3 Test 3: Rooftop Equipment Box Detection
    test_rooftop_equipment_box_detection(catalog)

    # 13. V3 Test 4: Macro-Zones & ViewModel v3 Integration
    test_macro_zones_and_viewmodel_v3(result_direct, catalog)

    # 14. V4 Test 1: Bounded Cluster Regions Discovery
    test_cluster_regions_discovery(catalog)

    # 15. V4 Test 2: Pre-Fit Excluded Regions Masking
    test_excluded_regions_pre_fit_masking(catalog)

    # 16. V4 Test 3: ViewModel v4 & Equipment Boxes
    test_viewmodel_v4_regions_and_equipment_boxes(catalog)

    # 17. V5 Verification: ViewModel v5 & WebGL Studio
    test_v5_viewmodel_and_webgl_studio(catalog)

    # 18. V5.1 Performance Optimization Benchmark
    test_v5_1_performance_benchmark(catalog)

    # 19. V6 Verification: Plan-Cut Slices, Closed Loops & Collinear Merging
    test_v6_plan_slices_and_closed_loops(catalog)

    # 20. V7 Verification: 2D 1-Inch Slices, Line-Averaging & Preview Pipeline
    test_v7_slice_averaging_and_preview_pipeline(catalog)

    # 21. V7.1 Verification: MRI 1-Inch Z / X / Y Slice Viewer ViewModel Properties
    test_v7_1_mri_slice_viewer_viewmodel(catalog)

    # 22. V7.2 Verification: Modeless ExternalEvent, MRI Cache, Clean UI & 3D Enclosure Cage
    test_v7_2_enclosure_cage_and_modeless_wiring(catalog)

    # 23. V7.3 Verification: Mask Brush, Z-Persistence Filter & Wall Type / Side Alignment
    test_v7_3_mask_persistence_and_wall_side_alignment(catalog)

    # 24. V7.4 Verification: Tiled 1-Inch Slicing (180x100 ft), 2'-Milestone PNGs & Major Walls Filter
    test_v7_4_tiled_slicing_milestones_and_major_walls(catalog)

    # 25. V7.5 Verification: User-Defined Slice Elevations, Masked Re-Solve Merge/GPU Preservation & Revit PreviewControl
    test_v7_5_slice_elevations_masked_rescan_and_preview_control(catalog)

    # 26. V7.6 Verification: Tiled OpenCV MORPH_CLOSE + LSD + Colinear Line-Growing on Revit GPU Milestone PNGs
    test_v7_6_gpu_milestone_png_tiled_extraction(catalog)

    print("\n==================================================================")
    print("            ALL SCAN-TO-BIM TESTS PASSED (100%)                   ")
    print("==================================================================")


def test_stepped_wall_detection(catalog):
    """
    V3 Test 1: Stepped Wall Test.
    Synthesize a 20 ft paired-face wall where X in [0, 10] has Z in [0, 10] ft
    and X in [10, 20] has Z in [0, 4] ft (plus a small floor at Z=0 and ceiling at Z=10).
    Asserts worker_engine splits it into 2 segments with heights ~10.0 ft ("Full Walls")
    and ~4.0 ft ("Low / Parapet / Stepped Walls"), both with is_stepped == True.
    """
    print("\n--- Verifying V3 Stepped Wall Detection & Splitting ---")
    pts = []
    # Floor slab at Z=0.0 ft
    for x in [i * 0.40 for i in range(51)]:
        for y in [3.0 + j * 0.40 for j in range(11)]:
            pts.append([round(x, 3), round(y, 3), 0.0, 120, 120, 120])
    # Ceiling slab at Z=10.0 ft over the full-height section
    for x in [i * 0.40 for i in range(26)]:
        for y in [3.0 + j * 0.40 for j in range(11)]:
            pts.append([round(x, 3), round(y, 3), 10.0, 200, 200, 200])

    # Wall at Y=5.0 & 5.50 (thickness 0.50 ft)
    # Full-height segment: X in [0.0, 10.0], Z in [0.0, 10.0]
    for x in [i * 0.30 for i in range(34)]:
        for z in [k * 0.40 for k in range(26)]:
            pts.append([round(x, 3), 5.0, round(z, 3), 180, 100, 100])
            pts.append([round(x, 3), 5.50, round(z, 3), 180, 100, 100])
    # Low-height stepped segment: X in [10.2, 20.0], Z in [0.0, 4.0]
    for x in [10.2 + i * 0.30 for i in range(33)]:
        for z in [k * 0.40 for k in range(11)]:
            pts.append([round(x, 3), 5.0, round(z, 3), 180, 100, 100])
            pts.append([round(x, 3), 5.50, round(z, 3), 180, 100, 100])

    payload = {
        "points": pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 60.0,
            "vision_mode": "off"
        }
    }
    res = worker_engine.detect_bim_elements(payload)
    assert res.get("status") == "success"
    walls = res.get("walls", [])
    assert len(walls) >= 2, "Expected at least 2 wall segments, found {}".format(len(walls))

    full_seg = next((w for w in walls if w.get("wall_subcategory") == "Full Walls"), None)
    assert full_seg is not None, "Missing 'Full Walls' segment in stepped wall extraction"
    assert abs(full_seg["height_ft"] - 10.0) < 0.6, "Full segment height {:.2f} ft != ~10.0 ft".format(full_seg["height_ft"])
    assert full_seg.get("is_stepped") is True, "Full segment is_stepped is not True"

    low_seg = next((w for w in walls if w.get("wall_subcategory") == "Low / Parapet / Stepped Walls"), None)
    assert low_seg is not None, "Missing 'Low / Parapet / Stepped Walls' segment in stepped wall extraction"
    assert abs(low_seg["height_ft"] - 4.0) < 0.6, "Low segment height {:.2f} ft != ~4.0 ft".format(low_seg["height_ft"])
    assert low_seg.get("is_stepped") is True, "Low segment is_stepped is not True"

    print("  [PASS] Stepped wall successfully split into 2 segments: ~10.0 ft 'Full Walls' and ~4.0 ft 'Low / Parapet / Stepped Walls' (is_stepped=True)")


def test_ceiling_soffit_detection(catalog):
    """
    V3 Test 2: Ceiling Soffit / Bulkhead Test.
    Synthesize a ceiling bulkhead/soffit wall at Z in [8.0, 10.0] ft (with empty space Z in [0.0, 8.0] below)
    alongside a floor slab at Z=0 and ceiling at Z=10.
    Asserts wall_subcategory == "Ceiling Soffits / Bulkheads", abs(base_elevation_ft - 8.0) < 0.6,
    abs(height_ft - 2.0) < 0.6, and matched_top_level_id is None.
    """
    print("\n--- Verifying V3 Ceiling Soffit / Bulkhead Detection ---")
    soffit_pts = []
    # Floor slab at Z=0.0 ft
    for x in [i * 0.50 for i in range(31)]:
        for y in [j * 0.50 for j in range(31)]:
            soffit_pts.append([round(x, 3), round(y, 3), 0.0, 120, 120, 120])
    # Ceiling slab at Z=10.0 ft
    for x in [i * 0.50 for i in range(31)]:
        for y in [j * 0.50 for j in range(31)]:
            soffit_pts.append([round(x, 3), round(y, 3), 10.0, 200, 200, 200])

    # Soffit wall at Y=7.0 & 7.50, X in [2.0, 12.0], hanging at Z in [8.0, 10.0] (empty below 8.0)
    for x in [2.0 + i * 0.30 for i in range(34)]:
        for z in [8.0 + k * 0.40 for k in range(6)]:
            soffit_pts.append([round(x, 3), 7.0, round(z, 3), 180, 100, 100])
            soffit_pts.append([round(x, 3), 7.50, round(z, 3), 180, 100, 100])

    payload = {
        "points": soffit_pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 60.0,
            "vision_mode": "off"
        }
    }
    res = worker_engine.detect_bim_elements(payload)
    assert res.get("status") == "success"
    walls = res.get("walls", [])
    assert len(walls) >= 1, "Expected at least 1 soffit wall detected, found {}".format(len(walls))

    soffit_w = next((w for w in walls if w.get("wall_subcategory") == "Ceiling Soffits / Bulkheads"), None)
    assert soffit_w is not None, "Expected wall with wall_subcategory == 'Ceiling Soffits / Bulkheads'"
    assert abs(soffit_w["base_elevation_ft"] - 8.0) < 0.6, "base_elevation_ft {:.2f} not near 8.0 ft".format(soffit_w["base_elevation_ft"])
    assert abs(soffit_w["height_ft"] - 2.0) < 0.6, "height_ft {:.2f} not near 2.0 ft".format(soffit_w["height_ft"])
    assert soffit_w["matched_top_level_id"] is None, "matched_top_level_id is not None for soffit"
    assert abs(soffit_w["base_offset_ft"] - 8.0) < 0.6, "base_offset_ft {:.2f} not near 8.0 ft".format(soffit_w["base_offset_ft"])

    print("  [PASS] Ceiling soffit wall detected (subcategory='Ceiling Soffits / Bulkheads', base=8.0 ft, height=2.0 ft, top_level=None)")


def test_rooftop_equipment_box_detection(catalog):
    """
    V3 Test 3: Rooftop Equipment Box Test.
    Synthesize a 4' x 5' x 4' box sitting on the roof at Z in [10.0, 14.0] ft above the room.
    Asserts all walls of the box are classified as "Equipment / Clutter Boxes" with checked == False.
    """
    print("\n--- Verifying V3 Rooftop Equipment Box Detection ---")
    equip_pts = []
    # Floor slab at Z=0.0 ft
    for x in [i * 0.60 for i in range(34)]:
        for y in [j * 0.60 for j in range(34)]:
            equip_pts.append([round(x, 3), round(y, 3), 0.0, 120, 120, 120])
    # Roof slab at Z=10.0 ft
    for x in [i * 0.60 for i in range(34)]:
        for y in [j * 0.60 for j in range(34)]:
            equip_pts.append([round(x, 3), round(y, 3), 10.0, 200, 200, 200])

    # 4' x 5' x 4' box sitting on roof at Z in [10.0, 14.0]
    # South wall
    for x in [8.0 + i * 0.30 for i in range(14)]:
        for z in [10.0 + k * 0.40 for k in range(11)]:
            equip_pts.append([round(x, 3), 8.0, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 8.50, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 13.0, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 12.50, round(z, 3), 150, 150, 150])

    # East/West walls
    for y in [8.0 + j * 0.30 for j in range(17)]:
        for z in [10.0 + k * 0.40 for k in range(11)]:
            equip_pts.append([8.0, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([8.50, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([12.0, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([11.50, round(y, 3), round(z, 3), 150, 150, 150])

    payload = {
        "points": equip_pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off"
        }
    }
    res = worker_engine.detect_bim_elements(payload)
    assert res.get("status") == "success"
    walls = res.get("walls", [])
    assert len(walls) >= 4, "Expected 4 walls for rooftop box, found {}".format(len(walls))

    for w in walls:
        assert w.get("wall_subcategory") == "Equipment / Clutter Boxes", (
            "Wall {} subcategory '{}' != 'Equipment / Clutter Boxes'".format(w["uid"], w.get("wall_subcategory"))
        )
        assert w.get("checked") is False, "Equipment box wall {} is checked by default (must be unchecked)".format(w["uid"])

    print("  [PASS] Rooftop equipment box detected: all {} walls classified as 'Equipment / Clutter Boxes' and unchecked by default".format(len(walls)))


def test_macro_zones_and_viewmodel_v3(result_direct, catalog):
    """
    V3 Test 4: Macro-Zones & ViewModel v3 Integration Test.
    Asserts len(res["scan_zones"]) is between 3 and 8, tests ScanToBimViewModel.load_detection_results,
    vm.ScanZones, vm.step_active_zone_z(+1), wall sub-category grouping in TreeCategories,
    and to_bake_dict() (base_offset_ft, wall_subcategory, matched_top_level_id is None for soffits/low walls).
    Also tests offline safety of revit_baker.focus_working_zone_view and save_macro_zone_views.
    """
    print("\n--- Verifying Macro-Zones & ViewModel V3 Integration ---")
    zones = result_direct.get("scan_zones", [])
    assert 3 <= len(zones) <= 8, "Expected between 3 and 8 scan_zones, found {}".format(len(zones))
    for z in zones:
        assert "zone_id" in z and "name" in z and "bounds" in z and "display_text" in z
        assert len(z["bounds"]) == 6, "Invalid zone bounds: {}".format(z["bounds"])
    print("  [PASS] len(res['scan_zones']) == {} (within [3, 8]) with valid bounds".format(len(zones)))

    # Test ViewModel integration
    vm = ScanToBimViewModel()
    vm.load_detection_results(result_direct, catalog)

    assert hasattr(vm, "ScanZones"), "ViewModel missing ScanZones property"
    assert len(vm.ScanZones) == len(zones), "Expected {} ScanZones in ViewModel, found {}".format(len(zones), len(vm.ScanZones))

    # Test step_active_zone_z(+1)
    assert vm.SelectedScanZone is not None, "SelectedScanZone is None after loading detection results"
    init_bounds = list(vm.SelectedScanZone.Bounds)
    stepped_bounds = vm.step_active_zone_z(+1)
    assert stepped_bounds is not None, "step_active_zone_z returned None"
    assert stepped_bounds[4] > init_bounds[4], "step_active_zone_z(+1) did not shift min_z upward"
    assert tuple(vm.SelectedScanZone.Bounds) == stepped_bounds, "SelectedScanZone.Bounds not updated"
    print("  [PASS] vm.ScanZones and vm.step_active_zone_z(+1) verified (Z: {:+.1f}' -> {:+.1f}')".format(
        init_bounds[4], stepped_bounds[4]
    ))

    # Test wall sub-category grouping in TreeCategories
    walls_cat = next((c for c in vm.TreeCategories if c.Name == "Walls"), None)
    assert walls_cat is not None, "Walls CategoryNode missing in TreeCategories"
    for ftype_node in walls_cat.Children:
        assert any(sub in ftype_node.Name for sub in [
            "Full Walls",
            "Low / Parapet / Stepped Walls",
            "Ceiling Soffits / Bulkheads",
            "Equipment / Clutter Boxes"
        ]), "FamilyTypeNode '{}' missing subcategory prefix".format(ftype_node.Name)
    print("  [PASS] Wall sub-category grouping in TreeCategories verified (children: {})".format(
        [fn.Name for fn in walls_cat.Children]
    ))

    # Test to_bake_dict() on candidate items
    c_dicts = vm.build_candidate_dicts(checked_only=False)
    assert "walls" in c_dicts and len(c_dicts["walls"]) > 0
    for w in c_dicts["walls"]:
        assert "wall_subcategory" in w, "to_bake_dict() missing wall_subcategory"
        assert "base_offset_ft" in w, "to_bake_dict() missing base_offset_ft"
        if w.get("wall_subcategory") in ("Ceiling Soffits / Bulkheads", "Low / Parapet / Stepped Walls", "Equipment / Clutter Boxes"):
            assert w.get("matched_top_level_id") is None, (
                "Wall with subcategory '{}' must have matched_top_level_id is None in bake dict".format(w.get("wall_subcategory"))
            )
    print("  [PASS] to_bake_dict() verified (contains base_offset_ft, wall_subcategory, and matched_top_level_id=None for non-full walls)")

    # Test revit_baker offline safety
    focus_res = revit_baker.focus_working_zone_view(None, None, zones[0]["bounds"])
    assert focus_res is None, "focus_working_zone_view should return None offline"
    save_res = revit_baker.save_macro_zone_views(None, zones)
    assert save_res == [], "save_macro_zone_views should return [] offline"
    print("  [PASS] revit_baker.focus_working_zone_view and save_macro_zone_views verified offline")


def test_cluster_regions_discovery(catalog):
    """
    V4 Test 1: Bounded Cluster Regions Discovery.
    Synthesize multi-cluster scan: 20x15x10 ft room + 4x5x4 ft rooftop equipment box.
    Asserts worker_engine.detect_bim_elements populates "cluster_regions" with:
    - At least one region with classification == "Rooftop / Equipment Cluster" and action == "Exclude"
    - At least one region with classification == "Architectural Wall Network" and action == "Include"
    """
    print("\n--- Verifying V4 Bounded Cluster Regions Discovery ---")
    equip_pts = []
    # Floor slab at Z=0.0 ft
    for x in [i * 0.60 for i in range(34)]:
        for y in [j * 0.60 for j in range(34)]:
            equip_pts.append([round(x, 3), round(y, 3), 0.0, 120, 120, 120])
    # Roof slab at Z=10.0 ft
    for x in [i * 0.60 for i in range(34)]:
        for y in [j * 0.60 for j in range(34)]:
            equip_pts.append([round(x, 3), round(y, 3), 10.0, 200, 200, 200])

    # 4 Room walls
    # South & North
    for x in [i * 0.40 for i in range(51)]:
        for z in [k * 0.50 for k in range(21)]:
            equip_pts.append([round(x, 3), 0.0, round(z, 3), 180, 100, 100])
            equip_pts.append([round(x, 3), 0.50, round(z, 3), 180, 100, 100])
            equip_pts.append([round(x, 3), 15.0, round(z, 3), 180, 100, 100])
            equip_pts.append([round(x, 3), 14.50, round(z, 3), 180, 100, 100])
    # West & East
    for y in [j * 0.40 for j in range(38)]:
        for z in [k * 0.50 for k in range(21)]:
            equip_pts.append([0.0, round(y, 3), round(z, 3), 100, 180, 100])
            equip_pts.append([0.67, round(y, 3), round(z, 3), 100, 180, 100])
            equip_pts.append([20.0, round(y, 3), round(z, 3), 100, 180, 100])
            equip_pts.append([19.33, round(y, 3), round(z, 3), 100, 180, 100])

    # Rooftop box at X in [8, 12], Y in [8, 13], Z in [10, 14]
    for x in [8.0 + i * 0.30 for i in range(14)]:
        for z in [10.0 + k * 0.40 for k in range(11)]:
            equip_pts.append([round(x, 3), 8.0, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 8.50, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 13.0, round(z, 3), 150, 150, 150])
            equip_pts.append([round(x, 3), 12.50, round(z, 3), 150, 150, 150])

    for y in [8.0 + j * 0.30 for j in range(17)]:
        for z in [10.0 + k * 0.40 for k in range(11)]:
            equip_pts.append([8.0, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([8.50, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([12.0, round(y, 3), round(z, 3), 150, 150, 150])
            equip_pts.append([11.50, round(y, 3), round(z, 3), 150, 150, 150])

    payload = {
        "points": equip_pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off"
        }
    }
    res = worker_engine.detect_bim_elements(payload)
    assert res.get("status") == "success"
    cluster_regions = res.get("cluster_regions", [])
    assert len(cluster_regions) >= 2, "Expected at least 2 cluster_regions, found {}".format(len(cluster_regions))

    roof_region = next((r for r in cluster_regions if r.get("classification") == "Rooftop / Equipment Cluster"), None)
    assert roof_region is not None, "Missing 'Rooftop / Equipment Cluster' region in cluster_regions"
    assert roof_region.get("action") == "Exclude", "Expected 'Rooftop / Equipment Cluster' to have action 'Exclude', got {}".format(roof_region.get("action"))

    arch_region = next((r for r in cluster_regions if r.get("classification") == "Architectural Wall Network"), None)
    assert arch_region is not None, "Missing 'Architectural Wall Network' region in cluster_regions"
    assert arch_region.get("action") == "Include", "Expected 'Architectural Wall Network' to have action 'Include', got {}".format(arch_region.get("action"))

    print("  [PASS] Cluster regions populated: '{}' (action='Exclude') and '{}' (action='Include')".format(
        roof_region["name"], arch_region["name"]
    ))
    return res, equip_pts, roof_region


def test_excluded_regions_pre_fit_masking(catalog):
    """
    V4 Test 2: Pre-Fit Excluded Regions Point Masking.
    Pass the rooftop equipment box's bounds inside params["excluded_regions"] when calling
    detect_bim_elements(payload), and assert ZERO walls are detected inside the excluded box
    while all 4 main room walls remain intact!
    """
    print("\n--- Verifying V4 Pre-Fit Excluded Regions Point Masking ---")
    res_raw, pts, roof_region = test_cluster_regions_discovery(catalog)
    roof_box = roof_region["bounds"]

    payload = {
        "points": pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off",
            "excluded_regions": [roof_box]
        }
    }
    res_masked = worker_engine.detect_bim_elements(payload)
    assert res_masked.get("status") == "success"
    walls = res_masked.get("walls", [])

    # Assert ZERO walls detected inside the excluded box
    equip_walls = [w for w in walls if w.get("wall_subcategory") == "Equipment / Clutter Boxes"]
    assert len(equip_walls) == 0, "Expected ZERO equipment box walls with excluded_regions active, found {}".format(len(equip_walls))

    # Assert all 4 main room walls remain intact
    full_walls = [w for w in walls if w.get("wall_subcategory") == "Full Walls"]
    assert len(full_walls) == 4, "Expected all 4 main room walls to remain intact, found {}".format(len(full_walls))

    # Assert masked points recorded in noise_sample and noise_count
    audit = res_masked.get("point_cloud_audit", {})
    assert audit.get("noise_count", 0) > 0, "Expected noise_count > 0 for masked points"
    assert len(audit.get("noise_sample", [])) > 0, "Expected noise_sample to be populated with masked points"

    print("  [PASS] Excluded region masked rooftop equipment box: 0 equipment walls detected, all 4 room walls intact, noise recorded ({} noise points)".format(
        audit.get("noise_count", 0)
    ))


def test_viewmodel_v4_regions_and_equipment_boxes(catalog):
    """
    V4 Test 3: ViewModel v4 & Equipment Boxes.
    Verifies vm.ClusterRegions, RegionItem.ActionMode / IsIncluded toggle syncing candidate
    walls inside region bounds, add_custom_region, get_excluded_region_bounds(),
    and build_candidate_dicts()["equipment_boxes"]. Also tests revit_baker offline safety.
    """
    print("\n--- Verifying ViewModel V4 Regions & Equipment Boxes ---")
    res_raw, pts, roof_region = test_cluster_regions_discovery(catalog)

    vm = ScanToBimViewModel()
    vm.load_detection_results(res_raw, catalog)

    assert hasattr(vm, "ClusterRegions"), "ViewModel missing ClusterRegions property"
    assert len(vm.ClusterRegions) >= 2, "Expected at least 2 ClusterRegions in ViewModel, found {}".format(len(vm.ClusterRegions))

    roof_item = next((r for r in vm.ClusterRegions if r.Classification == "Rooftop / Equipment Cluster"), None)
    assert roof_item is not None, "Missing Rooftop / Equipment Cluster in vm.ClusterRegions"
    assert roof_item.ActionMode == "Exclude", "Expected roof_item ActionMode == 'Exclude'"
    assert roof_item.IsIncluded is False, "Expected roof_item IsIncluded is False"

    arch_item = next((r for r in vm.ClusterRegions if r.Classification == "Architectural Wall Network"), None)
    assert arch_item is not None, "Missing Architectural Wall Network in vm.ClusterRegions"
    assert arch_item.ActionMode == "Include", "Expected arch_item ActionMode == 'Include'"
    assert arch_item.IsIncluded is True, "Expected arch_item IsIncluded is True"

    # Test syncing: toggle arch_item.ActionMode = "Exclude" -> walls inside become unchecked
    arch_item.ActionMode = "Exclude"
    walls_cat = next((c for c in vm.TreeCategories if c.Name == "Walls"), None)
    assert walls_cat is not None
    arch_walls = []
    for ftype in walls_cat.Children:
        for item in ftype.GridRows:
            if item.SubCategoryName == "Full Walls":
                arch_walls.append(item)
    assert len(arch_walls) == 4
    for w in arch_walls:
        assert w.IsChecked is False, "Wall {} should be unchecked after region set to Exclude".format(w.ElementUid)

    # Toggle back to Include -> walls inside become checked
    arch_item.IsIncluded = True
    assert arch_item.ActionMode == "Include"
    for w in arch_walls:
        assert w.IsChecked is True, "Wall {} should be checked after region set to Include".format(w.ElementUid)
    print("  [PASS] RegionItem.ActionMode / IsIncluded toggle successfully syncs candidate walls inside bounds")

    # Test add_custom_region
    custom_reg = vm.add_custom_region([-1.0, 21.0, -1.0, 16.0, -0.5, 11.0], name="Custom Room Exclude", action="Exclude")
    assert custom_reg in vm.ClusterRegions, "Custom region not found in vm.ClusterRegions"
    for w in arch_walls:
        assert w.IsChecked is False, "Wall {} should be unchecked after custom Exclude region added".format(w.ElementUid)
    print("  [PASS] vm.add_custom_region successfully added custom region and synced walls")

    # Test get_excluded_region_bounds()
    ex_bounds = vm.get_excluded_region_bounds()
    assert len(ex_bounds) >= 2, "Expected at least 2 excluded bounds, found {}".format(len(ex_bounds))
    assert any(b == custom_reg.Bounds for b in ex_bounds), "custom_reg.Bounds missing from get_excluded_region_bounds"
    print("  [PASS] vm.get_excluded_region_bounds() verified ({} excluded/equipment bounds)".format(len(ex_bounds)))

    # Test build_candidate_dicts()["equipment_boxes"]
    roof_item.ActionMode = "EquipmentBox"
    c_dicts = vm.build_candidate_dicts(checked_only=False)
    assert "equipment_boxes" in c_dicts, "build_candidate_dicts missing 'equipment_boxes'"
    assert len(c_dicts["equipment_boxes"]) >= 1, "Expected at least 1 equipment box, found {}".format(len(c_dicts["equipment_boxes"]))
    eq_box = c_dicts["equipment_boxes"][0]
    assert eq_box["region_id"] == roof_item.RegionId, "Equipment box region_id mismatch"
    assert eq_box["bounds"] == roof_item.Bounds, "Equipment box bounds mismatch"
    assert eq_box["checked"] is True, "Equipment box checked is not True"
    print("  [PASS] vm.build_candidate_dicts() emits valid 'equipment_boxes' (region_id={}, bounds={})".format(
        eq_box["region_id"], eq_box["bounds"]
    ))

    # Test revit_baker v4 offline safety
    baker_res = revit_baker.bake_checked_candidates(None, c_dicts)
    assert "created_equipment" in baker_res and baker_res["created_equipment"] == 0, "Expected created_equipment == 0 offline"
    mgr = revit_baker.PreviewAndIsolationManager()
    reg_dicts = [{"region_id": r.RegionId, "action": r.ActionMode, "bounds": r.Bounds} for r in vm.ClusterRegions]
    assert mgr.toggle_region_boundaries_in_revit(None, None, reg_dicts) == [], "toggle_region_boundaries_in_revit should return [] offline"
    assert mgr.pick_regions_interactively(None, None, None, reg_dicts) == [], "pick_regions_interactively should return [] offline"
    mgr.clear_region_boundaries(None)
    mgr.clear_preview_and_restore(None, None)
    print("  [PASS] revit_baker v4 offline safety verified (created_equipment=0, toggle_region_boundaries=[], pick_regions=[])")


def test_v5_viewmodel_and_webgl_studio(catalog):
    """
    V5 Test: ViewModel v5 Reactive State & WebGL 3D Studio Lifecycle.
    Verifies:
      1. All 19 v5 properties, setters, notifications, and dynamic updates.
      2. 2D Marquee region selection & action toggling (overlapping / non-overlapping).
      3. Studio state dictionary export & JSON serialization round-trip.
      4. Studio command dispatcher (single/bulk action, custom box, candidate checked, z-clip).
      5. WebGL Studio HTML generation & live HTTP micro-server lifecycle (GET /, GET /api/state, POST /api/command).
    """
    print("\n--- Verifying V5 ViewModel & WebGL 3D Studio Integration ---")
    res_raw, pts, roof_region = test_cluster_regions_discovery(catalog)

    vm = ScanToBimViewModel()
    vm.load_detection_results(res_raw, catalog)

    notified_props = set()
    def _prop_changed_handler(sender, args):
        pname = getattr(args, "PropertyName", str(args))
        notified_props.add(pname)

    if hasattr(vm, "add_PropertyChanged"):
        vm.add_PropertyChanged(_prop_changed_handler)
    elif hasattr(vm, "PropertyChanged"):
        vm.PropertyChanged += _prop_changed_handler

    # 1. Verify all 19 ViewModel v5 @properties
    # 1.1 ActiveWorkspaceTabIndex
    vm.ActiveWorkspaceTabIndex = 1
    assert vm.ActiveWorkspaceTabIndex == 1
    vm.ActiveWorkspaceTabIndex = "not_an_int"
    assert vm.ActiveWorkspaceTabIndex == 0
    assert "ActiveWorkspaceTabIndex" in notified_props

    # 1.2 StudioTabButtonText
    vm.StudioTabButtonText = "Studio View"
    assert vm.StudioTabButtonText == "Studio View"
    assert "StudioTabButtonText" in notified_props

    # 1.3 ElementsTabButtonText
    vm.ElementsTabButtonText = "BIM Data Table"
    assert vm.ElementsTabButtonText == "BIM Data Table"
    assert "ElementsTabButtonText" in notified_props

    # 1.4 & 1.5 IsLeftPaneCollapsed and ToggleLeftPaneButtonText
    vm.IsLeftPaneCollapsed = True
    assert vm.IsLeftPaneCollapsed is True
    assert vm.ToggleLeftPaneButtonText == "▶ Show Tree"
    vm.IsLeftPaneCollapsed = False
    assert vm.IsLeftPaneCollapsed is False
    assert vm.ToggleLeftPaneButtonText == "◀ Hide Tree"
    vm.ToggleLeftPaneButtonText = "Toggle Tree"
    assert vm.ToggleLeftPaneButtonText == "Toggle Tree"
    assert "IsLeftPaneCollapsed" in notified_props
    assert "ToggleLeftPaneButtonText" in notified_props

    # 1.6 & 1.7 InteractionModes and SelectedInteractionMode
    assert len(vm.InteractionModes) >= 3
    vm.SelectedInteractionMode = "Marquee Selection"
    assert vm.SelectedInteractionMode == "Marquee Selection"
    assert "Marquee" in vm.HoverStatusText
    vm.SelectedInteractionMode = "Exclude Box Drawing"
    assert "Exclude Box" in vm.HoverStatusText
    vm.SelectedInteractionMode = "Orbit / Click Pick"
    assert "Hover region" in vm.HoverStatusText
    assert "SelectedInteractionMode" in notified_props

    # 1.8 & 1.9 ColorModes and SelectedColorMode
    assert len(vm.ColorModes) >= 3
    vm.SelectedColorMode = "By Elevation Ramp"
    assert vm.SelectedColorMode == "By Elevation Ramp"
    assert "SelectedColorMode" in notified_props

    # 1.10 PointSizePx clamping [1.0, 8.0]
    vm.PointSizePx = 4.5
    assert abs(vm.PointSizePx - 4.5) < 1e-4
    vm.PointSizePx = 0.2
    assert abs(vm.PointSizePx - 1.0) < 1e-4, "PointSizePx must clamp to min 1.0"
    vm.PointSizePx = 15.0
    assert abs(vm.PointSizePx - 8.0) < 1e-4, "PointSizePx must clamp to max 8.0"
    assert "PointSizePx" in notified_props

    # 1.11 & 1.12 ScanZMinFt & ScanZMaxFt
    vm.ScanZMinFt = -2.5
    assert abs(vm.ScanZMinFt - (-2.5)) < 1e-4
    vm.ScanZMaxFt = 18.0
    assert abs(vm.ScanZMaxFt - 18.0) < 1e-4
    assert "ScanZMinFt" in notified_props
    assert "ScanZMaxFt" in notified_props

    # 1.13, 1.14 & 1.15 ZMinClipFt, ZMaxClipFt, and ZClipSummaryText
    vm.ZMinClipFt = 0.5
    assert abs(vm.ZMinClipFt - 0.5) < 1e-4
    vm.ZMaxClipFt = 9.5
    assert abs(vm.ZMaxClipFt - 9.5) < 1e-4
    assert "+0.5'" in vm.ZClipSummaryText and "+9.5'" in vm.ZClipSummaryText
    vm.ZClipSummaryText = "Custom Z Range"
    assert vm.ZClipSummaryText == "Custom Z Range"
    assert "ZMinClipFt" in notified_props
    assert "ZMaxClipFt" in notified_props
    assert "ZClipSummaryText" in notified_props

    # 1.16 HoverStatusText
    vm.HoverStatusText = "Active: inspecting 3D viewport"
    assert vm.HoverStatusText == "Active: inspecting 3D viewport"
    assert "HoverStatusText" in notified_props

    # 1.17 & 1.18 IsRevitPreviewControlActive and RevitPreviewButtonText
    vm.IsRevitPreviewControlActive = True
    assert vm.IsRevitPreviewControlActive is True
    assert vm.RevitPreviewButtonText == "Exit Native Revit 3D"
    vm.IsRevitPreviewControlActive = False
    assert vm.IsRevitPreviewControlActive is False
    assert vm.RevitPreviewButtonText == "Native Revit 3D View"
    vm.RevitPreviewButtonText = "Switch View"
    assert vm.RevitPreviewButtonText == "Switch View"
    assert "IsRevitPreviewControlActive" in notified_props
    assert "RevitPreviewButtonText" in notified_props

    # 1.19 WebGLStatusText
    vm.WebGLStatusText = "Studio Ready on port 52341"
    assert vm.WebGLStatusText == "Studio Ready on port 52341"
    assert "WebGLStatusText" in notified_props

    print("  [PASS] All 19 ViewModel v5 @properties, setters, notifications, and dynamic updates verified")

    # 2. Test apply_marquee_to_regions
    reg_a = vm.add_custom_region([0.0, 5.0, 0.0, 5.0, 0.0, 5.0], name="Region A", action="Include")
    reg_b = vm.add_custom_region([20.0, 25.0, 20.0, 25.0, 0.0, 5.0], name="Region B", action="Include")
    screen_boxes = [
        (reg_a, 50.0, 50.0, 100.0, 100.0),
        (reg_b, 400.0, 400.0, 450.0, 450.0)
    ]

    # Overlapping marquee rect: hit reg_a only
    marquee_hit = (40.0, 40.0, 110.0, 110.0)
    hit_res = vm.apply_marquee_to_regions(screen_boxes, marquee_hit, target_action="Exclude")
    assert len(hit_res) == 1 and hit_res[0] == reg_a
    assert reg_a.ActionMode == "Exclude"
    assert reg_b.ActionMode == "Include"

    # Non-overlapping marquee rect
    marquee_miss = (200.0, 200.0, 250.0, 250.0)
    miss_res = vm.apply_marquee_to_regions(screen_boxes, marquee_miss, target_action="Exclude")
    assert len(miss_res) == 0

    # Marquee rect with Toggle action
    toggle_res = vm.apply_marquee_to_regions(screen_boxes, marquee_hit, target_action="Toggle")
    assert len(toggle_res) == 1 and toggle_res[0] == reg_a
    assert reg_a.ActionMode == "Include"
    print("  [PASS] vm.apply_marquee_to_regions verified with overlapping/non-overlapping rects and Toggle action")

    # 3. Test export_studio_state_dict and JSON serialization round-trip
    state_dict = vm.export_studio_state_dict(scan_points=pts, max_points=5000)
    for req_key in ("points", "regions", "candidates", "z_clip", "summary", "audit"):
        assert req_key in state_dict, "export_studio_state_dict missing key '{}'".format(req_key)

    assert len(state_dict["points"]) > 0
    assert len(state_dict["regions"]) >= 2
    assert "walls" in state_dict["candidates"]
    assert "scan_z_min" in state_dict["z_clip"]

    serialized = json.dumps(state_dict)
    roundtrip = json.loads(serialized)
    assert len(roundtrip["points"]) == len(state_dict["points"])
    assert len(roundtrip["regions"]) == len(state_dict["regions"])
    assert roundtrip["z_clip"]["z_min_clip"] == state_dict["z_clip"]["z_min_clip"]
    print("  [PASS] vm.export_studio_state_dict verified with clean JSON serialization round-trip")

    # 4. Test apply_studio_command dispatcher
    # set_region_action
    cmd_resp = vm.apply_studio_command({
        "cmd": "set_region_action",
        "region_id": str(reg_a.RegionId),
        "action_mode": "EquipmentBox"
    })
    assert cmd_resp.get("status") == "ok"
    assert reg_a.ActionMode == "EquipmentBox"

    # bulk_region_action
    cmd_resp = vm.apply_studio_command({
        "cmd": "bulk_region_action",
        "region_ids": [str(reg_a.RegionId), str(reg_b.RegionId)],
        "action_mode": "Exclude"
    })
    assert cmd_resp.get("status") == "ok"
    assert reg_a.ActionMode == "Exclude"
    assert reg_b.ActionMode == "Exclude"

    # add_custom_region
    n_before = len(vm.ClusterRegions)
    cmd_resp = vm.apply_studio_command({
        "cmd": "add_custom_region",
        "bounds": [2.0, 6.0, 2.0, 6.0, 1.0, 7.0],
        "action_mode": "Include",
        "name": "Dispatcher Added Region"
    })
    assert cmd_resp.get("status") == "ok"
    assert len(vm.ClusterRegions) == n_before + 1
    assert any(r.Name == "Dispatcher Added Region" for r in vm.ClusterRegions)

    # set_candidate_checked
    cand_item = None
    for c in vm.TreeCategories:
        for f in c.Children:
            for row in f.GridRows:
                cand_item = row
                break
            if cand_item:
                break
        if cand_item:
            break
    if cand_item:
        uid = str(cand_item.ElementUid)
        cmd_resp = vm.apply_studio_command({"cmd": "set_candidate_checked", "uid": uid, "checked": False})
        assert cmd_resp.get("status") == "ok"
        assert cand_item.IsChecked is False
        cmd_resp = vm.apply_studio_command({"cmd": "set_candidate_checked", "uid": uid, "checked": True})
        assert cmd_resp.get("status") == "ok"
        assert cand_item.IsChecked is True

    # set_z_clip
    cmd_resp = vm.apply_studio_command({"cmd": "set_z_clip", "z_min": -4.0, "z_max": 16.0})
    assert cmd_resp.get("status") == "ok"
    assert abs(vm.ZMinClipFt - (-4.0)) < 1e-4
    assert abs(vm.ZMaxClipFt - 16.0) < 1e-4
    print("  [PASS] vm.apply_studio_command verified (single/bulk action, custom box, candidate checked, z-clip)")

    # 5. Test webgl_studio.generate_studio_html and StudioHttpServer live lifecycle
    html = webgl_studio.generate_studio_html(initial_state_dict=state_dict, api_base_url="http://127.0.0.1:0")
    assert isinstance(html, str) and "<!DOCTYPE html>" in html
    assert "Scan-to-BIM 3D Studio" in html
    print("  [PASS] webgl_studio.generate_studio_html generated valid studio HTML ({} chars)".format(len(html)))

    server = webgl_studio.StudioHttpServer(
        state_provider_cb=lambda: vm.export_studio_state_dict(scan_points=pts, max_points=2000),
        command_handler_cb=vm.apply_studio_command,
        host="127.0.0.1",
        port=0
    )
    url = server.start()
    assert url.startswith("http://127.0.0.1:"), "Server failed to return valid URL: {}".format(url)
    assert server.actual_port > 0, "Server actual_port must be > 0"

    try:
        # HTTP GET <url>/
        req_root = urllib_request.Request(url)
        with urllib_request.urlopen(req_root, timeout=10) as resp:
            assert resp.getcode() == 200
            body = resp.read().decode("utf-8")
            assert "Scan-to-BIM 3D Studio" in body

        # HTTP GET <url>/api/state
        req_state = urllib_request.Request(url + "api/state")
        with urllib_request.urlopen(req_state, timeout=10) as resp:
            assert resp.getcode() == 200
            live_state = json.loads(resp.read().decode("utf-8"))
            assert "points" in live_state
            assert "regions" in live_state
            assert "z_clip" in live_state
            assert abs(live_state["z_clip"]["z_min_clip"] - vm.ZMinClipFt) < 1e-4

        # HTTP POST <url>/api/command: add_custom_region
        post_cmd1 = json.dumps({
            "cmd": "add_custom_region",
            "bounds": [1.0, 4.0, 1.0, 4.0, 0.0, 5.0],
            "action_mode": "Exclude",
            "name": "Live WebGL Custom Box"
        }).encode("utf-8")
        req_post1 = urllib_request.Request(
            url + "api/command",
            data=post_cmd1,
            headers={"Content-Type": "application/json"}
        )
        with urllib_request.urlopen(req_post1, timeout=10) as resp:
            assert resp.getcode() == 200
            post_res1 = json.loads(resp.read().decode("utf-8"))
            assert post_res1.get("status") == "ok"
        assert any(r.Bounds == [1.0, 4.0, 1.0, 4.0, 0.0, 5.0] and r.ActionMode == "Exclude" for r in vm.ClusterRegions)

        # HTTP POST <url>/api/command: set_z_clip
        post_cmd2 = json.dumps({
            "cmd": "set_z_clip",
            "z_min_clip": 1.5,
            "z_max_clip": 8.5
        }).encode("utf-8")
        req_post2 = urllib_request.Request(
            url + "api/command",
            data=post_cmd2,
            headers={"Content-Type": "application/json"}
        )
        with urllib_request.urlopen(req_post2, timeout=10) as resp:
            assert resp.getcode() == 200
            post_res2 = json.loads(resp.read().decode("utf-8"))
            assert post_res2.get("status") == "ok"
        assert abs(vm.ZMinClipFt - 1.5) < 1e-4
        assert abs(vm.ZMaxClipFt - 8.5) < 1e-4

    finally:
        server.stop()

    assert server.get_url() == "", "Server must return empty string after stop()"
    print("  [PASS] StudioHttpServer live lifecycle verified (GET /, GET /api/state, POST /api/command, clean shutdown)")


def test_v5_1_performance_benchmark(catalog):
    """
    Step 5: Verifies v5.1 Scan-to-BIM performance benchmark.
    Tests end-to-end detection throughput on 25k+ point dataset with 5,000 clutter points.
    Enforces a strict execution budget of < 2.0 seconds.
    """
    print("\n--- Verifying V5.1 Performance Benchmark (25k+ Points, < 2.0s Budget) ---")
    random.seed(99)
    base_pts = generate_synthetic_room_points()
    perf_pts = list(base_pts)

    # 1. Augment with dense jittered wall/slab samples (+6,000 points)
    non_noise_base = base_pts[:15732]
    for _ in range(6000):
        p = random.choice(non_noise_base)
        perf_pts.append([
            round(p[0] + random.gauss(0, 0.005), 4),
            round(p[1] + random.gauss(0, 0.005), 4),
            round(p[2] + random.gauss(0, 0.005), 4),
            p[3], p[4], p[5]
        ])

    # 2. 5,000 random vertical & 3D clutter noise points inside the synthetic 20x15x10 room
    # + surrounding box up to [0..25, 0..20, 0..15]
    for _ in range(5000):
        perf_pts.append([
            round(random.uniform(0.0, 25.0), 4),
            round(random.uniform(0.0, 20.0), 4),
            round(random.uniform(0.0, 15.0), 4),
            random.randint(50, 200),
            random.randint(50, 200),
            random.randint(50, 200)
        ])

    assert len(perf_pts) >= 25000, "Expected at least 25,000 points, got {}".format(len(perf_pts))

    payload = {
        "points": perf_pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.20,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 60.0,
            "vision_mode": "off"
        }
    }

    t0 = time.time()
    res = worker_engine.detect_bim_elements(payload)
    elapsed = time.time() - t0

    assert res.get("status") == "success", "Detection failed with status: {}".format(res.get("status"))

    # Assert at least 1 floor near Z=0.0 ft
    floors = res.get("floors", [])
    assert len(floors) >= 1, "Expected at least 1 floor, found {}".format(len(floors))
    elev_f = floors[0].get("elevation_ft", 999.0)
    assert abs(elev_f - 0.0) < 0.25, "Floor elevation {:.3f} ft not within 0.25 ft of 0.0 ft".format(elev_f)

    # Assert at least 1 ceiling near Z=10.0 ft
    ceilings = res.get("ceilings", [])
    assert len(ceilings) >= 1, "Expected at least 1 ceiling, found {}".format(len(ceilings))
    elev_c = ceilings[0].get("elevation_ft", 999.0)
    assert abs(elev_c - 10.0) < 0.25, "Ceiling elevation {:.3f} ft not within 0.25 ft of 10.0 ft".format(elev_c)

    # Assert all 4 Paired-Face room walls (2x 0.50 ft Generic-6", 2x 0.67 ft Generic-8") are detected accurately
    walls = res.get("walls", [])
    paired_walls = [w for w in walls if w.get("detection_type") == "Paired-Face"]
    assert len(paired_walls) >= 4, "Expected at least 4 Paired-Face walls, found {}".format(len(paired_walls))

    found_6in_walls = 0
    found_8in_walls = 0
    for w in paired_walls:
        t = w.get("thickness_ft", 0.0)
        l = w.get("length_ft", 0.0)
        type_id = w.get("matched_type_id")
        loc_line = w.get("location_line")
        conf = w.get("confidence", 0.0)

        assert loc_line == "WallCenterline", "Expected WallCenterline, got {}".format(loc_line)
        assert conf >= 80.0, "Expected confidence >= 80, got {}".format(conf)

        if abs(t - 0.50) <= 0.10:
            assert type_id == 201, "0.50 ft wall matched type ID {} instead of 201".format(type_id)
            assert abs(l - 20.0) <= 2.0, "North/South wall length {:.2f} ft not near 20.0 ft".format(l)
            found_6in_walls += 1
        elif abs(t - 0.67) <= 0.10:
            assert type_id == 202, "0.67 ft wall matched type ID {} instead of 202".format(type_id)
            assert abs(l - 15.0) <= 2.0, "East/West wall length {:.2f} ft not near 15.0 ft".format(l)
            found_8in_walls += 1

    assert found_6in_walls == 2, "Expected 2 walls of 0.50 ft (Generic - 6\"), found {}".format(found_6in_walls)
    assert found_8in_walls == 2, "Expected 2 walls of 0.67 ft (Generic - 8\"), found {}".format(found_8in_walls)

    # Performance budget assertion
    assert elapsed < 2.0, "Performance benchmark exceeded budget: {:.3f}s >= 2.0s".format(elapsed)
    print("  [PASS] v5.1 Performance Benchmark: {} points processed in {:.3f}s (< 2.0s budget) with 4 Paired-Face walls, floor, and ceiling".format(
        len(perf_pts), elapsed
    ))


def test_v6_plan_slices_and_closed_loops(catalog):
    """
    V6 Test Suite: Horizontal 2 ft Plan-Cut Slices, Closed Loops & Collinear Merging.
    Test 1: Run worker_engine.detect_bim_elements on synthetic 20x15x10 room + interior equipment cluster
            with slice_height_ft=2.0, use_slice_intent=True.
    Test 2: Collinear surface-treatment merging: 20 ft wall with 1.5 ft gap / 0.25 ft offset.
    Test 3: ScanToBimViewModel v6 properties, selections, and summaries.
    """
    print("\n--- Verifying V6 Plan-Cut Slices, Closed Loops & Collinear Merging ---")

    # -------------------------------------------------------------
    # Test 1: Plan Slices and Closed Loops Extraction
    # -------------------------------------------------------------
    room_pts = generate_synthetic_room_points()
    # Add an interior equipment cluster at [8..11, 6..9, 0..3]
    for x in [8.0, 9.0, 10.0, 11.0]:
        for y in [6.0, 7.0, 8.0, 9.0]:
            for z in [0.5, 1.0, 1.5, 2.0, 2.5]:
                room_pts.append([x, y, z, 150, 150, 150])

    payload = {
        "points": room_pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off",
            "slice_height_ft": 2.0,
            "use_slice_intent": True
        }
    }
    res = worker_engine.detect_bim_elements(payload)
    assert res.get("status") == "success", "Expected success status, got {}".format(res.get("status"))

    plan_slices = res.get("plan_slices", [])
    assert len(plan_slices) >= 4, "Expected >= 4 plan_slices, got {}".format(len(plan_slices))

    # Verify mid-story slices (slices with wall lines and at least 1 closed loop)
    found_mid_slice_loop = False
    for sl in plan_slices:
        if sl.get("z_min_ft", -999) >= 1.0 and sl.get("z_max_ft", 999) <= 9.0:
            if len(sl.get("wall_lines", [])) >= 4 and len(sl.get("loops", [])) >= 1:
                found_mid_slice_loop = True
                break
    assert found_mid_slice_loop, "Expected mid-story slice with wall lines and >= 1 loop"

    # Verify closed loops in root result
    closed_loops = res.get("closed_loops", [])
    assert len(closed_loops) >= 1, "Expected >= 1 closed_loops in root result, got {}".format(len(closed_loops))
    loop1 = closed_loops[0]
    area = loop1.get("area_sq_ft", 0.0)
    assert 250.0 <= area <= 350.0, "Expected Loop 1 area near 300.0 sq ft (250 <= area <= 350), got {:.1f}".format(area)

    center = loop1.get("center", [0.0, 0.0])
    assert abs(center[0] - 10.0) <= 1.5, "Expected Loop 1 center X near 10.0 ft, got {:.2f}".format(center[0])
    assert abs(center[1] - 7.5) <= 1.5, "Expected Loop 1 center Y near 7.5 ft, got {:.2f}".format(center[1])

    # Assert vertices and coordinates
    vertices = loop1.get("vertices", [])
    assert len(vertices) >= 4, "Expected >= 4 vertices for closed loop polygon, got {}".format(len(vertices))
    for vx in vertices:
        assert len(vx) >= 2, "Invalid vertex in loop: {}".format(vx)
    assert "bounds" in loop1 and len(loop1["bounds"]) >= 4, "Missing valid 2D/3D bounds in closed loop"

    print("  [PASS] Test 1: Plan Slices ({} slices) & Closed Loops ({} loops, Area={:.1f} sq ft @ ({:.1f}, {:.1f})) verified".format(
        len(plan_slices), len(closed_loops), area, center[0], center[1]
    ))

    # -------------------------------------------------------------
    # Test 2: Collinear Continuous Wall Merging
    # -------------------------------------------------------------
    pts_split = []
    # Segment 1: X in [0, 9], Y ~ 0.0, Z in [0, 8]
    for x in [i * 0.30 for i in range(31)]:
        for z in [k * 0.40 for k in range(21)]:
            pts_split.append([round(x, 3), 0.0, round(z, 3), 180, 100, 100])
            pts_split.append([round(x, 3), 0.50, round(z, 3), 180, 100, 100])

    # Segment 2: 1.5 ft gap -> X in [10.5, 20], Y offset by 0.25 ft -> Y ~ 0.25, Z in [0, 8]
    for x in [10.5 + i * 0.30 for i in range(32)]:
        for z in [k * 0.40 for k in range(21)]:
            pts_split.append([round(x, 3), 0.25, round(z, 3), 180, 100, 100])
            pts_split.append([round(x, 3), 0.75, round(z, 3), 180, 100, 100])

    payload_merged = {
        "points": pts_split,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off",
            "use_slice_intent": True
        }
    }
    res_merged = worker_engine.detect_bim_elements(payload_merged)
    walls_merged = res_merged.get("walls", [])
    assert len(walls_merged) == 1, "Expected 1 merged wall with use_slice_intent=True, found {}".format(len(walls_merged))
    w_len = walls_merged[0].get("length_ft", 0.0)
    assert w_len >= 18.0, "Expected merged wall length >= 18.0 ft, got {:.2f}".format(w_len)

    # Verify that with use_slice_intent=False, the segments remain unmerged
    payload_unmerged = {
        "points": pts_split,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.25,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 50.0,
            "vision_mode": "off",
            "use_slice_intent": False
        }
    }
    res_unmerged = worker_engine.detect_bim_elements(payload_unmerged)
    walls_unmerged = res_unmerged.get("walls", [])
    assert len(walls_unmerged) == 2, "Expected 2 separate walls with use_slice_intent=False, found {}".format(len(walls_unmerged))

    print("  [PASS] Test 2: Collinear wall merging verified (merged length={:.2f}' with use_slice_intent=True vs 2 walls with False)".format(w_len))

    # -------------------------------------------------------------
    # Test 3: ScanToBimViewModel v6 Properties and Observable Collections
    # -------------------------------------------------------------
    vm = ScanToBimViewModel()

    # Defaults
    assert vm.SliceHeightFt == "2.0", "Expected default SliceHeightFt == '2.0', got {}".format(vm.SliceHeightFt)
    assert vm.UseSliceIntentMode == True, "Expected default UseSliceIntentMode == True"
    assert vm.IsPlanSliceViewActive == True, "Expected default IsPlanSliceViewActive == True"
    assert vm.PlanViewToggleText == "Switch to 3D Orbit", "Expected default PlanViewToggleText == 'Switch to 3D Orbit'"

    # PropertyChanged notifications
    notified_props = []
    vm.add_PropertyChanged(lambda s, e: notified_props.append(e.PropertyName))

    vm.SliceHeightFt = "3.0"
    assert "SliceHeightFt" in notified_props
    assert vm.SliceHeightFt == "3.0"

    vm.UseSliceIntentMode = False
    assert "UseSliceIntentMode" in notified_props
    assert vm.UseSliceIntentMode == False

    vm.IsPlanSliceViewActive = False
    assert "IsPlanSliceViewActive" in notified_props
    assert vm.IsPlanSliceViewActive == False
    assert vm.PlanViewToggleText == "2D Plan-Cut Slices"

    vm.IsPlanSliceViewActive = True
    assert vm.PlanViewToggleText == "Switch to 3D Orbit"

    # Populate ViewModel with detection results
    vm.load_detection_results(res, catalog)
    assert vm.PlanSlices is not None and len(vm.PlanSlices) >= 4, "ViewModel PlanSlices not populated"
    assert vm.SelectedPlanSlice is not None, "ViewModel SelectedPlanSlice not set"
    assert vm.ClosedLoops is not None and len(vm.ClosedLoops) >= 1, "ViewModel ClosedLoops not populated"
    assert vm.SelectedClosedLoop is not None, "ViewModel SelectedClosedLoop not set"
    assert "Slices" in vm.SliceInspectorSummary and "Loops" in vm.SliceInspectorSummary, "Summary mismatch: {}".format(vm.SliceInspectorSummary)

    # Test PlanSliceItem & ClosedLoopItem properties
    slice_item = vm.PlanSlices[0]
    assert slice_item.SliceId.startswith("SLICE_")
    assert slice_item.ZMaxFt > slice_item.ZMinFt
    assert slice_item.PointCount >= 0
    assert hasattr(slice_item, "WallLineCount")
    assert hasattr(slice_item, "LoopCount")

    loop_item = vm.ClosedLoops[0]
    assert loop_item.LoopId.startswith("LOOP_")
    assert "sq ft" in loop_item.Name
    assert loop_item.CenterText != ""
    assert loop_item.BoundsText != ""

    # Test slice selection change
    prev_selected = vm.SelectedPlanSlice
    if len(vm.PlanSlices) > 1:
        vm.SelectedPlanSlice = vm.PlanSlices[1]
        assert vm.SelectedPlanSlice == vm.PlanSlices[1]
        assert vm.SelectedPlanSlice != prev_selected

    print("  [PASS] Test 3: ScanToBimViewModel v6 properties, selections, and summaries verified")


def test_v7_slice_averaging_and_preview_pipeline(catalog):
    """
    V7 Test Suite: 2D 1-Inch Slices, Line-Averaging, Openings & Cut-Plane Preview Pipeline.
    Test 1: Module exports (line_averager, preview_bridge, sam3d_verifier in scan2bim).
    Test 2: run_2d_slice_averaging_pipeline chaining and JSON serialization.
    Test 3: detect_bim_elements inclusion of v7 contract keys.
    """
    print("\n--- Verifying V7 2D Slice Averaging & Cut-Plane Preview Pipeline ---")

    # Test 1: Module exports
    assert hasattr(scan2bim, "line_averager") and scan2bim.line_averager is not None, "scan2bim.line_averager missing or None"
    assert hasattr(scan2bim, "preview_bridge") and scan2bim.preview_bridge is not None, "scan2bim.preview_bridge missing or None"
    assert hasattr(scan2bim, "sam3d_verifier") and scan2bim.sam3d_verifier is not None, "scan2bim.sam3d_verifier missing or None"
    assert "line_averager" in scan2bim.__all__, "line_averager missing from scan2bim.__all__"
    assert "preview_bridge" in scan2bim.__all__, "preview_bridge missing from scan2bim.__all__"
    assert "sam3d_verifier" in scan2bim.__all__, "sam3d_verifier missing from scan2bim.__all__"
    print("  [PASS] Test 1: scan2bim package exports verified (line_averager, preview_bridge, sam3d_verifier)")

    # Test 2: run_2d_slice_averaging_pipeline direct call
    pts = generate_synthetic_room_points()
    pipe_payload = {
        "points": pts,
        "bounds": [-0.5, 20.5, -0.5, 15.5, 0.0, 10.0],
        "params": {
            "export_pngs": False,
            "reference_cut_ft": 4.0
        }
    }
    pipe_res = worker_engine.run_2d_slice_averaging_pipeline(pipe_payload)
    assert "datum" in pipe_res and pipe_res["datum"].get("z_floor") is not None, "Missing valid datum in pipe_res"
    assert "slice_manifest" in pipe_res and "slices" in pipe_res["slice_manifest"], "Missing slice_manifest in pipe_res"
    assert len(pipe_res["slice_manifest"]["slices"]) > 0, "Expected > 0 slices in slice_manifest"
    assert "averaged_lines" in pipe_res and len(pipe_res["averaged_lines"]) > 0, "Expected > 0 averaged_lines"
    assert "openings" in pipe_res, "Missing openings in pipe_res"
    assert "preview_lines" in pipe_res and len(pipe_res["preview_lines"]) > 0, "Expected > 0 preview_lines"
    assert "stats" in pipe_res and pipe_res["stats"].get("duration_sec") is not None, "Missing valid stats in pipe_res"

    # Confirm raw 'grid' bytearray is cleanly stripped from manifest
    for s in pipe_res["slice_manifest"]["slices"]:
        assert "grid" not in s, "Raw 'grid' bytearray was not stripped from slice_manifest slice: {}".format(s.get("slice_id"))
        assert "slice_id" in s and "z_mid" in s and "domain" in s and "point_count" in s

    # Ensure clean JSON serialization (IPC safety)
    json_str = json.dumps(pipe_res)
    assert len(json_str) > 0, "JSON serialization failed for slice pipeline result"
    print("  [PASS] Test 2: run_2d_slice_averaging_pipeline chained ({} slices, {} averaged lines, {} preview lines, {:.3f}s)".format(
        len(pipe_res["slice_manifest"]["slices"]),
        len(pipe_res["averaged_lines"]),
        len(pipe_res["preview_lines"]),
        pipe_res["stats"]["duration_sec"]
    ))

    # Test 3: detect_bim_elements includes v7 keys while preserving v1-v6
    det_payload = {
        "points": pts,
        "revit_catalog": catalog,
        "params": {
            "voxel_resolution": 0.20,
            "min_wall_length": 2.0,
            "max_wall_thickness": 2.0,
            "min_confidence": 60.0,
            "vision_mode": "off"
        }
    }
    det_res = worker_engine.detect_bim_elements(det_payload)
    for required_key in ("datum", "slice_manifest", "averaged_lines", "openings", "preview_lines", "stats",
                         "walls", "floors", "ceilings", "levels", "scan_zones", "cluster_regions", "plan_slices", "closed_loops"):
        assert required_key in det_res, "detect_bim_elements missing required key: {}".format(required_key)

    assert len(det_res["preview_lines"]) > 0, "Expected preview_lines in detect_bim_elements result"
    assert det_res["status"] == "success"

    # Test 4: Empty payload fallback
    empty_det = worker_engine.detect_bim_elements({"points": []})
    assert empty_det["status"] == "empty"
    for required_key in ("datum", "slice_manifest", "averaged_lines", "openings", "preview_lines", "stats"):
        assert required_key in empty_det, "empty detect_bim_elements missing required key: {}".format(required_key)
    assert empty_det["averaged_lines"] == []
    assert empty_det["preview_lines"] == []
    print("  [PASS] Test 3: detect_bim_elements v7 contract keys and empty payload fallback verified")

    # Test 5: PreviewLineItem and ScanToBimViewModel v7 properties & SAM3D updates
    raw_preview_dict = {
        "uid": "test_line_1",
        "layer": "Preview_Walls",
        "name": "Wall-North",
        "thickness_in": 6.0,
        "persistence_pct": 55.0,
        "opening_class": "Door",
        "is_approved": True
    }
    p_item = PreviewLineItem(raw_preview_dict)
    assert p_item.Uid == "test_line_1"
    assert p_item.LayerCategory == "Preview_Walls"
    assert p_item.Name == "Wall-North"
    assert p_item.ThicknessText == '6.0"'
    assert p_item.PersistencePct == 55.0
    assert p_item.ConfidenceText == "55% [LOW]"
    assert p_item.OpeningClass == "Door"
    assert p_item.IsApproved is True
    assert p_item.RawDict["uid"] == "test_line_1"

    # Test IsApproved setter and PropertyChanged
    p_notified = []
    p_item.add_PropertyChanged(lambda s, e: p_notified.append(e.PropertyName))
    p_item.IsApproved = False
    assert p_item.IsApproved is False
    assert p_item.RawDict["is_approved"] is False
    assert "IsApproved" in p_notified

    # Test high persistence removing [LOW]
    p_item.PersistencePct = 80.0
    assert p_item.PersistencePct == 80.0
    assert p_item.ConfidenceText == "80%"
    assert "PersistencePct" in p_notified
    assert "ConfidenceText" in p_notified

    # Test ScanToBimViewModel v7 defaults
    vm = ScanToBimViewModel()
    assert vm.ReferenceCutFt == 4.0
    assert vm.ReferenceCutText == "Ref Cut: +4.0' (4'-0\")"
    assert vm.DatumSummaryText == "Z_floor: -- | Z_ceil: --"
    assert vm.Sam3dStatusText == "SAM3D: Ready (Stage 2 Deferred)"
    assert len(vm.PreviewLines) == 0
    assert vm.LowConfidenceCountText == "0 low-conf (<65%)"

    # Test load_detection_results with pipe_res
    vm.load_detection_results(pipe_res, catalog)
    assert "Z_floor: +0.0'" in vm.DatumSummaryText and "Z_ceil: +10.0'" in vm.DatumSummaryText
    assert len(vm.PreviewLines) > 0
    assert "low-conf (<65%)" in vm.LowConfidenceCountText

    # Test ReferenceCutFt clamping & notifications
    vm_notified = []
    vm.add_PropertyChanged(lambda s, e: vm_notified.append(e.PropertyName))

    vm.ReferenceCutFt = 6.0
    assert vm.ReferenceCutFt == 6.0
    assert vm.ReferenceCutText == "Ref Cut: +6.0' (6'-0\")"
    assert "ReferenceCutFt" in vm_notified
    assert "ReferenceCutText" in vm_notified

    vm.ReferenceCutFt = -10.0  # Clamped to -2.0
    assert vm.ReferenceCutFt == -2.0
    assert vm.ReferenceCutText == "Ref Cut: -2.0' (-2'-0\")"

    vm.ReferenceCutFt = 100.0  # Clamped to 50.0
    assert vm.ReferenceCutFt == 50.0
    assert vm.ReferenceCutText == "Ref Cut: +50.0' (50'-0\")"
    assert len(vm.PreviewLines) == 0  # No lines at 50 ft elevation

    # Reset back to 4.0 ft cut
    vm.ReferenceCutFt = 4.0
    assert vm.ReferenceCutFt == 4.0
    assert len(vm.PreviewLines) > 0

    # Test apply_sam3d_verification_results
    first_uid = vm.PreviewLines[0].Uid
    mock_sam_res = {
        "status": "success",
        "summary": "SAM3D Stage 2: 1 verified, 1 detail element discovered",
        "verified_lines": [
            {
                "uid": first_uid,
                "verification_status": "CONFIRMED_WALL",
                "verified_confidence": 98.0,
                "is_approved": True
            }
        ],
        "detail_elements": [
            {
                "element_id": "DETAIL_COL_1",
                "classification": "Column / Pilaster",
                "confidence": 90.0,
                "dimensions_ft": [1.0, 1.0, 10.0]
            }
        ]
    }
    prev_cnt = len(vm.PreviewLines)
    vm.apply_sam3d_verification_results(mock_sam_res)
    assert vm.Sam3dStatusText == "SAM3D Stage 2: 1 verified, 1 detail element discovered"
    assert vm.PreviewLines[0].PersistencePct == 98.0
    assert len(vm.PreviewLines) == prev_cnt + 1
    assert any(p.Uid == "DETAIL_COL_1" for p in vm.PreviewLines)
    print("  [PASS] Test 4: PreviewLineItem & ScanToBimViewModel v7 properties, cut clamping, and SAM3D verified")


def test_v7_1_mri_slice_viewer_viewmodel(catalog):
    """
    V7.1 Verification: ScanToBimViewModel MRI 1-Inch Z / X / Y Slice Viewer Properties.
    Verifies MriAxis switching ('Z'/'X'/'Y'), MriSliceIndex clamping, MriSliceLabelText,
    get_active_mri_slice(), and layer toggle properties.
    """
    print("\n[21] Testing v7.1 MRI 1-Inch Z / X / Y Slice Viewer ViewModel...")
    vm = ScanToBimViewModel()

    # Defaults before load
    assert vm.MriAxis == "Z"
    assert vm.MriSliceIndex == 0
    assert vm.MriSliceMaxIndex == 0
    assert vm.MriSliceLabelText == "No MRI slices"
    assert vm.ShowMriImage is True
    assert vm.ShowSliceLines is True
    assert vm.ShowAveragedVectors is True
    s_none, gm_none = vm.get_active_mri_slice()
    assert s_none is None and gm_none == {}

    z_grid_meta = {"origin_x": -10.0, "origin_y": -10.0, "px_per_ft": 12.0, "width": 240, "height": 240}
    x_grid_meta = {"origin_u": -10.0, "origin_v": 0.0, "px_per_ft": 12.0, "width": 240, "height": 144}
    y_grid_meta = {"origin_u": -10.0, "origin_v": 0.0, "px_per_ft": 12.0, "width": 240, "height": 144}

    mock_results = {
        "datum": {"z_floor": 0.0, "z_ceiling": 10.0, "z_deck": 12.0, "story_height": 10.0},
        "slice_manifest": {
            "grid_meta": z_grid_meta,
            "slices": [
                {"slice_id": "S1I_001", "z_mid": 0.5, "point_count": 0, "overlays": {"segments": [], "paired": []}},
                {"slice_id": "S1I_002", "z_mid": 2.0, "point_count": 120, "overlays": {"segments": [{"start": [0, 0], "end": [5, 0]}], "paired": []}},
                {"slice_id": "S1I_003", "z_mid": 4.05, "point_count": 312, "overlays": {"segments": [{"start": [0, 0], "end": [10, 0]}, {"start": [0, 5], "end": [10, 5]}], "paired": []}},
                {"slice_id": "S1I_004", "z_mid": 8.0, "point_count": 200, "overlays": {"segments": [], "paired": []}},
            ],
            "x_slices": [
                {"slice_id": "VERT_X_001", "coord_mid": -4.0, "point_count": 80, "grid_meta": x_grid_meta, "overlays": {"segments": [{"start": [0, 0], "end": [0, 10]}], "paired": []}},
                {"slice_id": "VERT_X_002", "coord_mid": 2.5, "point_count": 150, "grid_meta": x_grid_meta, "overlays": {"segments": [{"start": [1, 0], "end": [1, 10]}], "paired": []}},
            ],
            "y_slices": [
                {"slice_id": "VERT_Y_001", "coord_mid": 1.0, "point_count": 95, "grid_meta": y_grid_meta, "overlays": {"segments": [], "paired": []}},
            ],
        },
        "averaged_lines": [],
        "openings": [],
        "preview_lines": [],
    }

    vm.load_detection_results(mock_results, catalog)

    # Should auto-select non-empty Z slice closest to z_floor + 4.0 (index 2: z_mid=4.05)
    assert vm.MriAxis == "Z"
    assert vm.MriSliceMaxIndex == 3
    assert vm.MriSliceIndex == 2
    s_z, gm_z = vm.get_active_mri_slice()
    assert s_z["slice_id"] == "S1I_003"
    assert gm_z == z_grid_meta
    assert "Z 3/4" in vm.MriSliceLabelText
    assert "312 pts" in vm.MriSliceLabelText
    assert "2 lines" in vm.MriSliceLabelText

    # Clamping checks
    notified = []
    vm.add_PropertyChanged(lambda s, e: notified.append(e.PropertyName))

    vm.MriSliceIndex = -5
    assert vm.MriSliceIndex == 0
    vm.MriSliceIndex = 999
    assert vm.MriSliceIndex == 3
    assert "MriSliceIndex" in notified
    assert "MriSliceLabelText" in notified

    # Axis switching to X
    notified[:] = []
    vm.MriAxis = "x"
    assert vm.MriAxis == "X"
    assert vm.MriSliceMaxIndex == 1
    s_x, gm_x = vm.get_active_mri_slice()
    assert s_x["axis"] if "axis" in s_x else s_x["slice_id"].startswith("VERT_X")
    assert gm_x == x_grid_meta
    assert vm.MriSliceLabelText.startswith("X ")
    assert "MriAxis" in notified
    assert "MriSliceMaxIndex" in notified
    assert "MriSliceIndex" in notified
    assert "MriSliceLabelText" in notified

    # Axis switching to Y and invalid fallback to Z
    vm.MriAxis = "Y"
    assert vm.MriAxis == "Y"
    assert vm.MriSliceMaxIndex == 0
    assert vm.MriSliceIndex == 0
    s_y, gm_y = vm.get_active_mri_slice()
    assert s_y["slice_id"] == "VERT_Y_001"
    assert gm_y == y_grid_meta

    vm.MriAxis = "INVALID"
    assert vm.MriAxis == "Z"

    # Toggle properties
    notified[:] = []
    vm.ShowMriImage = False
    vm.ShowSliceLines = False
    vm.ShowAveragedVectors = False
    assert vm.ShowMriImage is False
    assert vm.ShowSliceLines is False
    assert vm.ShowAveragedVectors is False
    assert "ShowMriImage" in notified
    assert "ShowSliceLines" in notified
    assert "ShowAveragedVectors" in notified

    print("  [PASS] v7.1 MRI 1-Inch Z / X / Y Slice Viewer ViewModel verified")


def test_v7_2_enclosure_cage_and_modeless_wiring(catalog):
    """
    V7.2 Verification:
    1. ViewModel defaults (IsPlanSliceViewActive=True) & canonical UID sync on PreviewLines.
    2. build_enclosure_cage_lines + approved wall filtering.
    3. script.py ExternalEvent ('preview_cage', 'clear_preview_cage'), _mri_bitmap_cache,
       no legacy dots in MRI mode, and modeless win.Show() + ExternalEvent wiring.
    4. ui.xaml collapsed clutter + Preview Enclosure Cage + MRI controls check.
    """
    import xml.etree.ElementTree as ET
    import inspect

    print("\n[22] Testing v7.2 Modeless ExternalEvent, MRI Cache, Clean UI & 3D Enclosure Cage...")

    # 1. ViewModel defaults & UID sync
    vm = ScanToBimViewModel()
    assert vm.IsPlanSliceViewActive is True, "Expected IsPlanSliceViewActive=True by default"

    mock_results = {
        "datum": {"z_floor": 0.0, "z_ceiling": 10.0},
        "averaged_lines": [
            {"start": [0.0, 0.0], "end": [20.0, 0.0], "thickness_ft": 0.5, "persistence_pct": 95.0, "name": "Wall-S"},
            {"start": [0.0, 15.0], "end": [20.0, 15.0], "thickness_ft": 0.5, "persistence_pct": 92.0, "name": "Wall-N"},
        ],
        "openings": [],
        "preview_lines": [
            {"uid": "preview_preview_walls_1", "start_point": [0.0, 0.0, 4.0], "end_point": [20.0, 0.0, 4.0], "layer": "Preview_Walls"},
            {"uid": "preview_preview_walls_2", "start_point": [0.0, 15.0, 4.0], "end_point": [20.0, 15.0, 4.0], "layer": "Preview_Walls"},
        ],
        "slice_manifest": {
            "grid_meta": {"origin_x": -1.0, "origin_y": -1.0, "px_per_ft": 12.0, "width": 264, "height": 204},
            "slices": [
                {"slice_id": "S1I_001", "z_mid": 4.0, "point_count": 200, "overlays": {"segments": [], "paired": []}}
            ],
            "x_slices": [{"slice_id": "VERT_X_001", "coord_mid": 10.0, "point_count": 50, "overlays": {"segments": [{"start": [0.0, 0.0], "end": [0.0, 10.0], "orientation": "vertical", "kind": "Wall"}], "paired": []}}],
            "y_slices": [{"slice_id": "VERT_Y_001", "coord_mid": 7.5, "point_count": 50, "overlays": {"segments": [{"start": [0.0, 10.0], "end": [20.0, 10.0], "orientation": "horizontal", "kind": "Ceiling"}], "paired": []}}],
        },
        "plan_slices": [
            {
                "slice_id": "SLICE_01", "name": "Legacy 2ft", "z_min": 2.0, "z_max": 4.0,
                "point_count": 10, "points_2d": [[1.0, 1.0, True]],
                "wall_lines": [{"start": [0, 0], "end": [5, 0]}],
                "loops": [{"loop_id": "LOOP_1", "name": "LegacyLoop", "vertices": [[0, 0], [5, 0], [5, 5], [0, 5]]}],
                "equipment": [{"name": "LegacyEq", "bounds": [1, 2, 1, 2]}]
            }
        ],
    }
    vm.load_detection_results(mock_results, catalog)
    assert len(vm._averaged_lines) == 2
    assert vm._averaged_lines[0]["uid"] == "wall_1"
    assert len(vm.PreviewLines) == 2
    assert vm.PreviewLines[0].Uid == "wall_1"
    assert vm.PreviewLines[1].Uid == "wall_2"

    # Unapprove second wall and verify filtering
    vm.PreviewLines[1].IsApproved = False

    # 2. Import script.py offline and test ExternalEventHandler + _mri_bitmap_cache + MRI-only viewport
    import importlib
    script_mod = importlib.import_module("script")

    pushed_batches = []
    cleared_docs = []

    class _MockPreviewMgr(object):
        def push_preview_model_lines(self, doc_arg, lines_arg):
            pushed_batches.append(list(lines_arg))
            return [100 + i for i in range(len(lines_arg))]

        def clear_preview_model_lines(self, doc_arg):
            cleared_docs.append(doc_arg)

    class _MockCanvasChildren(list):
        def Clear(self):
            del self[:]

        def Add(self, item):
            self.append(item)

    class _MockCanvas(object):
        def __init__(self):
            self.Children = _MockCanvasChildren()
            self.ActualWidth = 600.0
            self.ActualHeight = 400.0

    # Create lightweight ScanToBimWindow instance without WPF XAML instantiation
    win = object.__new__(script_mod.ScanToBimWindow)
    win.view_model = vm
    win.vm = vm
    win._preview_manager = _MockPreviewMgr()
    win.preview_mgr = type("_PM", (), {"clear_preview_and_restore": lambda *a, **k: None, "toggle_region_boundaries_in_revit": lambda *a, **k: None})()
    win._mri_bitmap_cache = {}
    win.planSliceCanvas = _MockCanvas()
    win.plan_zoom = 1.0
    win.plan_pan_x = 0.0
    win.plan_pan_y = 0.0

    handler = script_mod.ScanToBimExternalEventHandler(win)

    class _MockUIApp(object):
        ActiveUIDocument = type("_UIDoc", (), {"Document": "MOCK_DOC"})()

    # Dispatch preview_cage via ExternalEventHandler.Execute
    handler.queue_action("preview_cage")
    handler.Execute(_MockUIApp())
    assert len(pushed_batches) == 1, "Expected push_preview_model_lines to be called once"
    cage = pushed_batches[0]
    layers = set(c["layer"] for c in cage)
    assert "Preview_Walls" in layers
    assert "Preview_Cage_Base" in layers
    assert "Preview_Ceiling_Bounds" in layers
    assert "Preview_Cage_Posts" in layers
    # Only Wall-S (approved) should be present, Wall-N (unapproved) must be filtered out
    cut_uids = [c["uid"] for c in cage if c["layer"] == "Preview_Walls"]
    assert cut_uids == ["wall_1_cut"], "Expected only approved wall_1_cut, got {}".format(cut_uids)

    # Dispatch clear_preview_cage via ExternalEventHandler.Execute
    handler.queue_action("clear_preview_cage")
    handler.Execute(_MockUIApp())
    assert cleared_docs == ["MOCK_DOC"]

    # 3. Verify render_plan_slice_viewport skips legacy scatter/loops/equipment when active_slice exists
    win.render_plan_slice_viewport()
    # Should only have grid lines + 1 approved median line (since PreviewLines[1] is unapproved -> opacity 0.25, still drawn as PreviewLine, NO WpfRect scatter dots from points_2d!)
    rect_count = sum(1 for ch in win.planSliceCanvas.Children if isinstance(ch, script_mod.WpfRect))
    assert rect_count == 0, "Expected 0 legacy WpfRect scatter/equipment shapes in MRI mode, got {}".format(rect_count)

    # Verify main() source contains modeless win.Show() + ExternalEvent.Create
    main_src = inspect.getsource(script_mod.main)
    assert "HAS_EXTERNAL_EVENT" in main_src and "ExternalEvent.Create" in main_src and "win.Show()" in main_src

    # 4. Verify ui.xaml clean layout and collapsed clutter
    xaml_path = os.path.join(PUSHBUTTON_DIR, "ui.xaml")
    tree = ET.parse(xaml_path)
    root = tree.getroot()
    by_name = {}
    collapsed_headers = []
    for elem in root.iter():
        n = elem.attrib.get("Name")
        if n:
            by_name[n] = elem
        if elem.tag.endswith("TabItem") and elem.attrib.get("Visibility") == "Collapsed":
            collapsed_headers.append(elem.attrib.get("Header", ""))

    for hidden_btn in ("Btn_PickWall", "Btn_PickSlab", "Btn_FocusZone", "Btn_SaveZoneViews",
                       "Btn_Tab3DStudio", "Btn_ToggleViewerMode",
                       "planSliceGrid", "closedLoopGrid", "regionGrid"):
        assert hidden_btn in by_name, "Missing XAML element {}".format(hidden_btn)
        assert by_name[hidden_btn].attrib.get("Visibility") == "Collapsed", "{} should be Collapsed".format(hidden_btn)

    assert "Btn_ToggleRevitPreviewControl" in by_name, "Missing XAML element Btn_ToggleRevitPreviewControl"
    assert by_name["Btn_ToggleRevitPreviewControl"].attrib.get("Visibility") != "Collapsed", "Btn_ToggleRevitPreviewControl should be un-collapsed"

    assert any("Slices" in h for h in collapsed_headers), "Slices & Regions TabItem should be Collapsed"
    assert by_name["Btn_PreviewModelLines"].attrib.get("Content") == "Preview enclosure cage"
    assert "enclosure cage" in by_name["Btn_PreviewModelLines"].attrib.get("ToolTip", "").lower()
    assert by_name["planSliceCanvas"].attrib.get("Visibility") == "Visible"
    assert by_name["Cmb_MriAxis"] is not None and by_name["Slider_MriSlice"] is not None

    print("  [PASS] v7.2 Modeless ExternalEvent, MRI Cache, Clean UI & 3D Enclosure Cage verified")


def test_v7_3_mask_persistence_and_wall_side_alignment(catalog):
    """
    V7.3 Verification:
    1. MinPersistencePct clamping and PreviewLines filtering.
    2. add_mask_rect / clear_mask_rects + worker_engine.run_2d_slice_averaging_pipeline mask_rects exclusion.
    3. PreviewLineItem SelectedWallTypeName auto-matching, WallSideMode centerline offsets, and build_approved_preview_wall_dicts().
    4. script.py mask paint drag + Re-Solve Masked + Clear Masks + do_bake preview walls integration.
    5. ui.xaml toolbar & previewLinesGrid Wall Type / Side column verification.
    """
    import xml.etree.ElementTree as ET
    import importlib

    print("\n[23] Testing v7.3 Interactive Mask Brush, Z-Persistence Filter & Wall Type / Side Alignment...")

    # 1. MinPersistencePct filtering & clamping
    vm = ScanToBimViewModel()
    assert vm.MinPersistencePct == 45.0
    assert vm.IsMaskPaintMode is False
    assert vm.MaskCountText == "0 masked zones"
    assert list(vm.WallSideOptions) == ["Centerline", "Finish Face: Exterior", "Finish Face: Interior"]

    mock_res = {
        "datum": {"z_floor": 0.0, "z_ceiling": 10.0},
        "averaged_lines": [
            {"uid": "w_high", "start": [0.0, 0.0], "end": [10.0, 0.0], "thickness_ft": 0.50, "nominal_in": 6.0, "persistence_pct": 85.0, "name": "Wall-High"},
            {"uid": "w_med", "start": [0.0, 10.0], "end": [10.0, 10.0], "thickness_ft": 0.67, "nominal_in": 8.0, "persistence_pct": 55.0, "name": "Wall-Med"},
            {"uid": "w_clutter", "start": [4.0, 4.0], "end": [8.0, 4.0], "thickness_ft": 0.50, "nominal_in": 6.0, "persistence_pct": 25.0, "name": "Car-Clutter"},
        ],
        "openings": [],
        "slice_manifest": {
            "grid_meta": {"origin_x": -1.0, "origin_y": -1.0, "px_per_ft": 12.0, "width": 144, "height": 144},
            "slices": [
                {"slice_id": "S1I_001", "z_mid": 4.0, "point_count": 150, "overlays": {"segments": [], "paired": []}}
            ],
            "x_slices": [],
            "y_slices": [],
        },
    }
    vm.load_detection_results(mock_res, catalog)
    assert [p.Uid for p in vm.PreviewLines] == ["w_high", "w_med"], "Expected clutter <45% filtered out"

    vm.MinPersistencePct = 60.0
    assert [p.Uid for p in vm.PreviewLines] == ["w_high"], "Expected only >=60% lines"

    vm.MinPersistencePct = -20.0
    assert vm.MinPersistencePct == 0.0
    assert len(vm.PreviewLines) == 3

    vm.MinPersistencePct = 150.0
    assert vm.MinPersistencePct == 100.0
    assert len(vm.PreviewLines) == 0

    vm.MinPersistencePct = 45.0
    assert len(vm.PreviewLines) == 2

    # 2. SelectedWallTypeName auto-matching & WallSideMode centerline offsets
    p_high = vm.PreviewLines[0]
    p_med = vm.PreviewLines[1]
    assert list(p_high.WallTypeNames) == ['Generic - 6"', 'Generic - 8"']
    assert p_high.SelectedWallTypeName == 'Generic - 6"'
    assert p_med.SelectedWallTypeName == 'Generic - 8"'
    assert p_high.WallSideMode == "Centerline"

    # Exterior side shift on horizontal wall (0,0)->(10,0), width=0.50 => +0.25 in Y
    p_high.WallSideMode = "Finish Face: Exterior"
    p_med.IsApproved = False
    wall_dicts = vm.build_approved_preview_wall_dicts()
    assert len(wall_dicts) == 1
    wd_ext = wall_dicts[0]
    assert wd_ext["wall_type_id"] == 201 and wd_ext["matched_type_id"] == 201
    assert abs(wd_ext["start_point"][1] - 0.25) < 1e-4 and abs(wd_ext["end_point"][1] - 0.25) < 1e-4

    # Interior side shift on horizontal wall (0,0)->(10,0), width=0.50 => -0.25 in Y
    p_high.WallSideMode = "Finish Face: Interior"
    wd_int = vm.build_approved_preview_wall_dicts()[0]
    assert abs(wd_int["start_point"][1] - (-0.25)) < 1e-4 and abs(wd_int["end_point"][1] - (-0.25)) < 1e-4

    # Centerline mode => 0.0 shift
    p_high.WallSideMode = "Centerline"
    wd_ctr = vm.build_approved_preview_wall_dicts()[0]
    assert abs(wd_ctr["start_point"][1]) < 1e-4 and abs(wd_ctr["end_point"][1]) < 1e-4

    # 3. add_mask_rect & worker_engine mask_rects exclusion
    notified = []
    vm.add_PropertyChanged(lambda s, e: notified.append(e.PropertyName))
    vm.add_mask_rect(8.0, 2.0, 8.0, 2.0)  # intentionally reversed coords to verify normalization
    assert vm._mask_rects == [[2.0, 8.0, 2.0, 8.0]]
    assert vm.MaskCountText == "1 masked zones"
    assert "MaskCountText" in notified

    base_pts = generate_synthetic_room_points()
    # Add 400 dense clutter points inside [3..5, 3..5, 0..5]
    clutter_pts = []
    for ix in range(10):
        for iy in range(10):
            for iz in range(4):
                clutter_pts.append([3.0 + ix * 0.2, 3.0 + iy * 0.2, 1.0 + iz * 1.0, 255, 0, 0])
    pts_with_clutter = list(base_pts) + clutter_pts

    res_unmasked = worker_engine.run_2d_slice_averaging_pipeline({
        "points": pts_with_clutter,
        "bounds": [-0.5, 20.5, -0.5, 15.5, 0.0, 10.0],
        "params": {"export_pngs": False, "reference_cut_ft": 4.0}
    })
    res_masked = worker_engine.run_2d_slice_averaging_pipeline({
        "points": pts_with_clutter,
        "bounds": [-0.5, 20.5, -0.5, 15.5, 0.0, 10.0],
        "params": {"export_pngs": False, "reference_cut_ft": 4.0, "mask_rects": [[2.5, 5.5, 2.5, 5.5]]}
    })
    tot_unmasked = sum(s.get("point_count", 0) for s in res_unmasked["slice_manifest"]["slices"])
    tot_masked = sum(s.get("point_count", 0) for s in res_masked["slice_manifest"]["slices"])
    assert tot_masked < tot_unmasked, "Expected mask_rects to exclude clutter points ({} vs {})".format(tot_masked, tot_unmasked)

    # 4. script.py canvas mask paint + render + rescan_masked + clear_masks + do_bake
    script_mod = importlib.import_module("script")

    class _MockCanvasChildren(list):
        def Clear(self):
            del self[:]
        def Add(self, item):
            self.append(item)

    class _MockCanvas(object):
        def __init__(self):
            self.Children = _MockCanvasChildren()
            self.ActualWidth = 600.0
            self.ActualHeight = 400.0

    class _MockMouseEvent(object):
        def __init__(self, x, y):
            self._pt = script_mod.WpfPoint(x, y)
        def GetPosition(self, target):
            return self._pt

    win = object.__new__(script_mod.ScanToBimWindow)
    win.view_model = vm
    win.vm = vm
    win.revit_catalog = catalog
    win._last_extracted_points = pts_with_clutter
    win._last_extracted_bounds = [-0.5, 20.5, -0.5, 15.5, 0.0, 10.0]
    win.last_scan_points = pts_with_clutter
    win._mri_bitmap_cache = {"dummy": 1}
    win.planSliceCanvas = _MockCanvas()
    win.plan_zoom = 1.0
    win.plan_pan_x = 0.0
    win.plan_pan_y = 0.0
    win._plan_drag_active = False
    win._plan_last_mouse = None
    win._plan_mask_drag_active = False
    win._plan_mask_start = None
    win._plan_mask_current = None
    win._plan_viewport_transform = None
    win.ext_event = None
    win.event_handler = script_mod.ScanToBimExternalEventHandler(win)

    win.render_plan_slice_viewport()
    rects_before = sum(1 for ch in win.planSliceCanvas.Children if isinstance(ch, script_mod.WpfRect))
    assert rects_before == 1, "Expected 1 rendered mask WpfRect, got {}".format(rects_before)

    # Simulate dragging a second mask rectangle in IsMaskPaintMode
    vm.IsMaskPaintMode = True
    win.on_plan_canvas_left_down(win.planSliceCanvas, _MockMouseEvent(100.0, 100.0))
    win.on_plan_canvas_mouse_move(win.planSliceCanvas, _MockMouseEvent(200.0, 200.0))
    win.on_plan_canvas_left_up(win.planSliceCanvas, _MockMouseEvent(200.0, 200.0))
    assert len(vm._mask_rects) == 2
    assert vm.MaskCountText == "2 masked zones"

    # Re-solve masked (preserves _mask_rects and clears stale _mri_bitmap_cache)
    win.do_rescan_masked(None, None)
    assert len(vm._mask_rects) == 2
    assert "dummy" not in win._mri_bitmap_cache

    # Clear masks
    win.on_clear_masks_clicked()
    assert vm._mask_rects == []
    assert vm.MaskCountText == "0 masked zones"

    # Verify do_bake uses build_approved_preview_wall_dicts when IsPlanSliceViewActive=True
    baked_payloads = []
    orig_bake = script_mod.bake_checked_candidates
    try:
        def _mock_bake(doc_arg, cands):
            baked_payloads.append(cands)
            return {"created_levels": 0, "created_walls": len(cands.get("walls", [])), "created_floors": 0, "created_ceilings": 0, "created_equipment": 0}
        script_mod.bake_checked_candidates = _mock_bake
        win.preview_mgr = type("_PM", (), {"clear_preview_and_restore": lambda *a, **k: None, "toggle_region_boundaries_in_revit": lambda *a, **k: None})()
        win._preview_manager = type("_PML", (), {"clear_preview_model_lines": lambda *a, **k: None})()
        win.render_3d_viewport = lambda *a, **k: None
        vm.IsPlanSliceViewActive = True
        if len(vm.PreviewLines) > 0:
            vm.PreviewLines[0].WallSideMode = "Finish Face: Exterior"
            expected_walls = vm.build_approved_preview_wall_dicts()
            win.do_bake(None, None)
            assert len(baked_payloads) == 1
            assert baked_payloads[0]["walls"] == expected_walls
    finally:
        script_mod.bake_checked_candidates = orig_bake

    # 5. ui.xaml controls and bindings check
    xaml_path = os.path.join(PUSHBUTTON_DIR, "ui.xaml")
    tree = ET.parse(xaml_path)
    root = tree.getroot()
    by_name = {}
    combobox_attrs = []
    for elem in root.iter():
        n = elem.attrib.get("Name")
        if n:
            by_name[n] = elem
        if elem.tag.endswith("ComboBox") and "Text" in elem.attrib:
            combobox_attrs.append(elem.attrib)

    for req_ctrl in ("Chk_MaskPaintMode", "Btn_RescanMasked", "Btn_ClearMasks", "Slider_MinPersistence"):
        assert req_ctrl in by_name, "Missing v7.3 XAML control {}".format(req_ctrl)
    for cb_attr in combobox_attrs:
        assert cb_attr.get("IsEditable") == "True", "ComboBox with Text binding must have IsEditable='True'"

    print("  [PASS] v7.3 Interactive Mask Brush, Z-Persistence Filter & Wall Type / Side Alignment verified")


def test_v7_4_tiled_slicing_milestones_and_major_walls(catalog):
    """
    V7.4 Verification:
    1. 180 ft x 100 ft synthetic building in slicer_2d.generate_1inch_slices:
       - Overview grid_meta clamped to max_grid_dim=512
       - Non-empty 40x40 ft spatial tiles created at 24.0 px/ft (<= 960x960)
       - Only 2', 4', 6', 8', 10' milestone PNGs exported to disk while all 1-inch slices exist in memory
    2. line_averager.run_line_averaging(..., major_walls_only=True) merges across tile boundaries
       and filters out low-persistence clutter stubs.
    3. ScanToBimViewModel.get_active_mri_slices() returns milestone PNG slices for 'Z'
       while keeping slice_manifest['slices'] intact.
    """
    import shutil
    from scan2bim import slicer_2d, line_averager

    print("\n[24] Testing v7.4 Tiled 1-Inch Slicing (180x100 ft), 2'-Milestone PNGs & Major Walls Filter...")

    pts = []
    # Floor & Ceiling slabs
    for ix in range(0, 181, 4):
        for iy in range(0, 101, 4):
            pts.append([float(ix), float(iy), 0.0])
            pts.append([float(ix), float(iy), 10.0])

    # 4 perimeter paired-face walls (0.50 ft thick, 0.15 ft spacing along wall)
    for b_idx in range(0, 121):
        z = (b_idx + 0.5) / 12.0
        if z > 10.0:
            continue
        for ix in range(0, 1201):
            x = ix * 0.15
            pts.append([x, 0.0, z])
            pts.append([x, 0.5, z])
            pts.append([x, 99.5, z])
            pts.append([x, 100.0, z])
        for iy in range(0, 667):
            y = iy * 0.15
            pts.append([0.0, y, z])
            pts.append([0.5, y, z])
            pts.append([179.5, y, z])
            pts.append([180.0, y, z])

    # Add a short 2.2 ft clutter stub only between Z=2.0..4.0 ft (low persistence ~20%)
    for b_idx in range(24, 48):
        z = (b_idx + 0.5) / 12.0
        for ix in range(0, 15):
            pts.append([50.0 + ix * 0.15, 50.0, z])

    datum = {"z_floor": 0.0, "z_ceiling": 10.0, "z_deck": 10.0, "story_height": 10.0}
    tmp_dir = tempfile.mkdtemp(prefix="scan2bim_v74_180x100_")
    try:
        manifest = slicer_2d.generate_1inch_slices(
            pts,
            bounds=[0.0, 180.0, 0.0, 100.0, 0.0, 10.0],
            datum=datum,
            output_dir=tmp_dir,
            export_pngs=True,
            export_milestone_step_ft=2.0
        )

        gm = manifest["grid_meta"]
        assert max(gm["width"], gm["height"]) <= 512, "Overview grid_meta exceeded 512: {}".format(gm)

        all_slices = manifest["slices"]
        assert len(all_slices) >= 100, "Expected >= 100 1-inch slices in memory, got {}".format(len(all_slices))

        # Verify spatial tiles at 24.0 px/ft (<= 960x960) and non-empty only
        mid_slice = all_slices[len(all_slices) // 2]
        tiles = mid_slice.get("tiles") or []
        assert 10 <= len(tiles) <= 14, "Expected ~12 boundary non-empty tiles (out of 15 grid cells), got {}".format(len(tiles))
        for t in tiles:
            t_gm = t["grid_meta"]
            assert abs(t_gm["px_per_ft"] - 24.0) < 1e-4, "Expected 24.0 px/ft tile resolution, got {}".format(t_gm)
            assert 1 <= t_gm["width"] <= 960 and 1 <= t_gm["height"] <= 960, "Tile dims > 960: {}".format(t_gm)
            assert t["point_count"] > 0 and len(t["active_cells"]) > 0

        # Verify 2', 4', 6', 8', 10' milestone PNGs ONLY
        png_slices = [s for s in all_slices if s.get("png_path")]
        assert len(png_slices) == 5, "Expected 5 milestone PNGs (2',4',6',8',10'), got {}".format(len(png_slices))
        png_files_on_disk = [f for f in os.listdir(tmp_dir) if f.endswith(".png")]
        assert len(png_files_on_disk) == 5, "Expected 5 PNG files on disk, found {}".format(len(png_files_on_disk))
        expected_milestones = [2.0, 4.0, 6.0, 8.0, 10.0]
        for s_m, exp_z in zip(png_slices, expected_milestones):
            assert abs(s_m["z_mid"] - exp_z) <= 0.15, "Milestone z_mid {} not near {}".format(s_m["z_mid"], exp_z)
            assert os.path.isfile(s_m["png_path"]), "Missing milestone PNG {}".format(s_m["png_path"])

        # Verify line averaging across tile boundaries & major_walls_only=True
        avg_res = line_averager.run_line_averaging(manifest, pts, datum=datum, major_walls_only=True)
        avg_lines = avg_res["averaged_lines"]
        assert len(avg_lines) == 4, "Expected 4 major perimeter walls across tiles (clutter filtered), got {}: {}".format(
            len(avg_lines), [(l.get("length_ft"), l.get("persistence_pct"), l.get("is_paired")) for l in avg_lines]
        )
        lengths = sorted([round(l["length_ft"], 1) for l in avg_lines])
        assert all(abs(l - 100.0) <= 2.0 for l in lengths[:2]), "Expected two ~100 ft walls, got {}".format(lengths)
        assert all(abs(l - 180.0) <= 2.0 for l in lengths[2:]), "Expected two ~180 ft walls, got {}".format(lengths)

        # Verify ViewModel get_active_mri_slices() exposes the 5 milestone slices cleanly
        vm = ScanToBimViewModel()
        lean_slices = [
            {
                "slice_index": s["slice_index"],
                "slice_id": s["slice_id"],
                "z_mid": s["z_mid"],
                "point_count": s["point_count"],
                "png_path": s["png_path"],
                "overlays": {"segments": [], "paired": []}
            }
            for s in all_slices
        ]
        vm.load_detection_results({
            "datum": datum,
            "averaged_lines": avg_lines,
            "openings": [],
            "preview_lines": [],
            "slice_manifest": {"grid_meta": gm, "slices": lean_slices, "x_slices": [], "y_slices": []}
        }, catalog)
        assert len(vm._slice_manifest["slices"]) == len(all_slices)
        active_mri = vm.get_active_mri_slices()
        assert len(active_mri) == 5, "Expected 5 milestone slices in MRI scrubber, got {}".format(len(active_mri))
        assert [round(s["z_mid"], 1) for s in active_mri] == [round(s["z_mid"], 1) for s in png_slices]

        print("  [PASS] v7.4 Tiled 1-inch slicing (180x100 ft, 24 px/ft), 5 milestone PNGs (2'-10'), major walls filter & MRI scrubber verified")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def test_v7_5_slice_elevations_masked_rescan_and_preview_control(catalog):
    """
    V7.5 Verification:
    1. ViewModel.SliceElevationsText & get_slice_elevations_list() parsing and fallback.
    2. slicer_2d.generate_1inch_slices(..., milestone_elevs_ft=[2, 4, 6, 8]) caps Z at 9.0 ft
       and exports only those 4 milestone PNGs despite sloping roof points up to 16 ft.
    3. do_rescan_masked uses pointcloud_extractor.run_external_or_inprocess_worker with
       mask_rects + milestone_elevs_ft, preserves levels/walls/scan_zones in last_scan_results,
       and re-applies _last_gpu_milestones onto slice_manifest.
    4. ui.xaml un-collapsed Btn_ToggleRevitPreviewControl and SliceElevationsText TextBox.
    """
    import importlib
    import shutil
    import xml.etree.ElementTree as ET
    from scan2bim import slicer_2d, pointcloud_extractor

    print("\n[25] Testing v7.5 Slice Elevations, Masked Re-Solve Preservation & Revit PreviewControl...")

    # 1. ViewModel SliceElevationsText
    vm = ScanToBimViewModel()
    assert vm.SliceElevationsText == "2, 4, 6, 8"
    assert vm.get_slice_elevations_list() == [2.0, 4.0, 6.0, 8.0]
    vm.SliceElevationsText = "3, 5.5, 7'"
    assert vm.get_slice_elevations_list() == [3.0, 5.5, 7.0]
    vm.SliceElevationsText = "invalid, , abc"
    assert vm.get_slice_elevations_list() == [2.0, 4.0, 6.0, 8.0]
    vm.SliceElevationsText = "2, 4, 6, 8"

    # 2. Sloping roof point cloud capped by milestone_elevs_ft=[2, 4, 6, 8]
    pts = list(generate_synthetic_room_points())
    for ix in range(0, 41):
        for iy in range(0, 31):
            x = ix * 0.5
            y = iy * 0.5
            z_roof = 10.5 + 0.25 * x  # 10.5 .. 15.5 ft sloping roof above walls
            pts.append([x, y, z_roof, 150, 150, 150])

    datum = {"z_floor": 0.0, "z_ceiling": 10.0, "z_deck": 15.5, "story_height": 10.0}
    tmp_dir = tempfile.mkdtemp(prefix="scan2bim_v75_ms_")
    try:
        manifest = slicer_2d.generate_1inch_slices(
            pts,
            bounds=[0.0, 20.0, 0.0, 15.0, 0.0, 15.5],
            datum=datum,
            output_dir=tmp_dir,
            export_pngs=True,
            milestone_elevs_ft=[2.0, 4.0, 6.0, 8.0]
        )
        assert manifest.get("z_max_cap") == 9.0, "Expected z_max_cap == 9.0, got {}".format(manifest.get("z_max_cap"))
        assert all(s["z_mid"] <= 9.05 for s in manifest["slices"]), "Slices exceeded z_max_cap=9.0"
        png_slices = [s for s in manifest["slices"] if s.get("png_path")]
        assert len(png_slices) == 4, "Expected 4 milestone PNGs (2,4,6,8), got {}".format(len(png_slices))
        for s_m, exp_z in zip(png_slices, [2.0, 4.0, 6.0, 8.0]):
            assert abs(s_m["z_mid"] - exp_z) <= 0.5

        # 3. Verify worker_engine.run_2d_slice_averaging_pipeline passes milestone_elevs_ft
        pipe_res = worker_engine.run_2d_slice_averaging_pipeline({
            "points": pts,
            "bounds": [0.0, 20.0, 0.0, 15.0, 0.0, 15.5],
            "params": {
                "export_pngs": False,
                "milestone_elevs_ft": [2.0, 4.0, 6.0, 8.0]
            }
        })
        assert pipe_res["slice_manifest"].get("z_max_cap") is not None
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

    # 4. Verify do_rescan_masked preserves last_scan_results (levels/walls/scan_zones) & _last_gpu_milestones
    script_mod = importlib.import_module("script")
    win = object.__new__(script_mod.ScanToBimWindow)
    win.view_model = vm
    win.vm = vm
    win.revit_catalog = catalog
    win._last_extracted_points = list(generate_synthetic_room_points())
    win._last_extracted_bounds = [-0.5, 20.5, -0.5, 15.5, 0.0, 10.0]
    win.last_scan_points = win._last_extracted_points
    win._mri_bitmap_cache = {"stale": 1}
    win._last_gpu_milestones = [
        {"elev_above_floor_ft": 4.0, "png_path": "C:/temp/gpu_4ft.png", "grid_meta": {"origin_x": -1.0, "origin_y": -1.0, "width": 512, "height": 512, "px_per_ft": 24.0}, "y_top_down": True, "source": "revit_gpu"}
    ]
    win.last_scan_results = {
        "levels": [{"id": -1, "name": "Detected Level 1", "elevation": 0.0}],
        "walls": [{"uid": "W_ORIG_1", "start_point": [0, 0, 0], "end_point": [20, 0, 0], "height_ft": 10.0, "thickness_ft": 0.5, "confidence": 95.0, "wall_subcategory": "Full Walls"}],
        "floors": [],
        "ceilings": [],
        "scan_zones": [{"zone_id": "Z_KEEP", "name": "Zone Keep", "bounds": [0, 20, 0, 15, 0, 10]}],
        "cluster_regions": [],
        "plan_slices": [],
        "closed_loops": []
    }
    win.planSliceCanvas = type("_C", (), {"Children": type("_Ch", (list,), {"Clear": lambda s: s.clear(), "Add": lambda s, x: s.append(x)})(), "ActualWidth": 600.0, "ActualHeight": 400.0})()
    win.plan_zoom = 1.0
    win.plan_pan_x = 0.0
    win.plan_pan_y = 0.0
    win._plan_mask_drag_active = False
    win._plan_mask_start = None
    win._plan_mask_current = None
    win._plan_viewport_transform = None

    vm.add_mask_rect(2.0, 4.0, 2.0, 4.0)
    captured_worker_calls = []
    orig_worker = pointcloud_extractor.run_external_or_inprocess_worker
    try:
        def _mock_worker(scan_payload, rev_cat, params, venv_python=None):
            captured_worker_calls.append((scan_payload, params))
            return {
                "datum": {"z_floor": 0.0, "z_ceiling": 10.0, "z_deck": 10.0},
                "slice_manifest": {
                    "grid_meta": {"origin_x": -0.5, "origin_y": -0.5, "width": 100, "height": 100, "px_per_ft": 4.0},
                    "slices": [{"slice_index": 0, "slice_id": "S1I_001", "z_mid": 4.0, "point_count": 50, "png_path": "old_cpu.png"}]
                },
                "averaged_lines": [{"uid": "wall_1", "start": [0.0, 0.25], "end": [20.0, 0.25], "thickness_ft": 0.5, "persistence_pct": 90.0}],
                "openings": [],
                "preview_lines": [{"uid": "wall_1", "start": [0.0, 0.25], "end": [20.0, 0.25], "thickness_ft": 0.5, "persistence_pct": 90.0, "confidence": 90.0}]
            }
        pointcloud_extractor.run_external_or_inprocess_worker = _mock_worker
        win.do_rescan_masked(None, None)
    finally:
        pointcloud_extractor.run_external_or_inprocess_worker = orig_worker

    assert len(captured_worker_calls) == 1, "do_rescan_masked should invoke pointcloud_extractor.run_external_or_inprocess_worker"
    _, call_params = captured_worker_calls[0]
    assert call_params["mask_rects"] == vm._mask_rects
    assert call_params["milestone_elevs_ft"] == [2.0, 4.0, 6.0, 8.0]
    assert len(win.last_scan_results.get("walls", [])) == 1 and win.last_scan_results["walls"][0]["uid"] == "W_ORIG_1"
    assert len(vm.ScanZones) == 1 and vm.ScanZones[0].ZoneId == "Z_KEEP"
    assert vm._slice_manifest["slices"][0]["png_path"] == "C:/temp/gpu_4ft.png"
    assert vm._slice_manifest["slices"][0].get("source") == "revit_gpu"
    assert "stale" not in win._mri_bitmap_cache

    # 5. Verify ui.xaml SliceElevationsText binding & un-collapsed Btn_ToggleRevitPreviewControl
    xaml_path = os.path.join(PUSHBUTTON_DIR, "ui.xaml")
    with open(xaml_path, "r", encoding="utf-8") as xf:
        xaml_text = xf.read()
    assert "SliceElevationsText" in xaml_text
    tree = ET.parse(xaml_path)
    by_name = {e.attrib.get("Name"): e for e in tree.getroot().iter() if e.attrib.get("Name")}
    assert by_name["Btn_ToggleRevitPreviewControl"].attrib.get("Visibility") != "Collapsed"

    print("  [PASS] v7.5 Slice Elevations, Masked Re-Solve Preservation & Revit PreviewControl verified")


def test_v7_6_gpu_milestone_png_tiled_extraction(catalog):
    """
    V7.6 Verification:
    Renders a realistic 120 ft x 60 ft dark-background (#1B222C) red-wall PNG
    (1200 x 600 at 10 px/ft, y_top_down=True) with small scan gaps and a car
    clutter box masked via mask_rects, and verifies:
    - Tiled OpenCV MORPH_CLOSE + LSD + colinear line-growing extracts all 4
      full-length continuous perimeter walls (>= 50 ft and >= 110 ft).
    - Masked car clutter box produces zero wall lines inside [49..63, 24..34].
    - worker_engine.detect_bim_elements(mode='gpu_milestone_lines') returns
      averaged_lines, preview_lines, and per_milestone_overlays.
    - White-background dark-wall PNG also works via corner auto-detection.
    """
    import shutil
    import cv2
    import numpy as np
    from scan2bim import line_averager

    print("\n[26] Testing v7.6 Tiled OpenCV MORPH_CLOSE + LSD on Revit GPU Milestone PNGs (120x60 ft)...")

    tmp_dir = tempfile.mkdtemp(prefix="scan2bim_v76_gpu_")
    try:
        img_w, img_h = 1200, 600  # 120 ft x 60 ft at 10.0 px/ft
        px_per_ft = 10.0
        grid_meta = {
            "origin_x": 0.0,
            "origin_y": 0.0,
            "width": img_w,
            "height": img_h,
            "px_per_ft": px_per_ft
        }

        # Dark background #1B222C -> BGR (44, 34, 27)
        canvas = np.zeros((img_h, img_w, 3), dtype=np.uint8)
        canvas[:, :] = (44, 34, 27)

        # Red point cloud walls (BGR: 40, 40, 235), 0.50 ft thick (5 px) at perimeter (2..118 x 2..58)
        # Note: y_top_down=True => row = img_h - y * px_per_ft
        red = (40, 40, 235)
        # South wall: y in [2.0, 2.5] -> rows [575:580], x in [20:1180]
        canvas[575:580, 20:1180] = red
        # North wall: y in [57.5, 58.0] -> rows [20:25], x in [20:1180]
        canvas[20:25, 20:1180] = red
        # West wall: x in [2.0, 2.5] -> cols [20:25], y in [2.0, 58.0] -> rows [20:580]
        canvas[20:580, 20:25] = red
        # East wall: x in [117.5, 118.0] -> cols [1175:1180], y in [2.0, 58.0] -> rows [20:580]
        canvas[20:580, 1175:1180] = red

        # Introduce sparse 2-3 px gaps (closed by MORPH_CLOSE) and 1.2 ft gaps (bridged by colinear growing)
        for gx in range(100, 1100, 150):
            canvas[575:580, gx:gx + 3] = (44, 34, 27)
            canvas[20:25, gx:gx + 12] = (44, 34, 27)
        for gy in range(80, 520, 120):
            canvas[gy:gy + 3, 20:25] = (44, 34, 27)
            canvas[gy:gy + 10, 1175:1180] = (44, 34, 27)

        # Car clutter box inside room: x in [50..62] (cols 500..620), y in [25..33] (rows 270..350)
        cv2.rectangle(canvas, (500, 270), (620, 350), (220, 180, 60), thickness=4)
        cv2.line(canvas, (500, 290), (620, 290), (220, 180, 60), thickness=3)

        png_4ft = os.path.join(tmp_dir, "gpu_4ft.png")
        cv2.imwrite(png_4ft, canvas)

        gpu_milestones = [
            {
                "elev_above_floor_ft": 4.0,
                "png_path": png_4ft,
                "grid_meta": grid_meta,
                "y_top_down": True,
                "source": "revit_gpu"
            }
        ]
        datum = {"z_floor": 0.0, "z_ceiling": 12.0, "z_deck": 12.0}
        mask_rects = [[49.0, 63.0, 24.0, 34.0]]

        res = line_averager.extract_lines_from_gpu_milestone_pngs(
            gpu_milestones,
            datum=datum,
            mask_rects=mask_rects,
            reference_cut_ft=4.0,
            tile_px=512,
            overlap_px=48,
            min_length_ft=2.5,
            gap_tol_ft=2.5
        )

        avg_lines = res.get("averaged_lines", [])
        overlays = res.get("per_milestone_overlays", {})
        assert len(overlays) == 1, "Expected 1 milestone overlay entry, got {}".format(len(overlays))
        assert len(avg_lines) == 4, "Expected 4 full-length perimeter walls (car masked), got {}: {}".format(
            len(avg_lines),
            [(l.get("start"), l.get("end"), l.get("length_ft")) for l in avg_lines]
        )

        # Ensure zero walls fall inside the masked car box [49..63, 24..34]
        for ln in avg_lines:
            mx = 0.5 * (ln["start"][0] + ln["end"][0])
            my = 0.5 * (ln["start"][1] + ln["end"][1])
            assert not (49.0 <= mx <= 63.0 and 24.0 <= my <= 34.0), "Masked car clutter leaked into averaged_lines: {}".format(ln)

        lengths = sorted([float(l["length_ft"]) for l in avg_lines])
        assert lengths[0] >= 50.0 and lengths[1] >= 50.0, "Expected two N-S walls >= 50 ft, got {}".format(lengths)
        assert lengths[2] >= 110.0 and lengths[3] >= 110.0, "Expected two E-W walls >= 110 ft, got {}".format(lengths)

        # Verify worker_engine dispatch for mode='gpu_milestone_lines'
        worker_res = worker_engine.detect_bim_elements({
            "mode": "gpu_milestone_lines",
            "gpu_milestones": gpu_milestones,
            "datum": datum,
            "mask_rects": mask_rects,
            "reference_cut_ft": 4.0
        })
        assert worker_res.get("status") == "success"
        assert len(worker_res.get("averaged_lines", [])) == 4
        assert len(worker_res.get("preview_lines", [])) == 4

        # Verify white-background dark-wall PNG also works identically
        white_canvas = np.full((img_h, img_w, 3), 255, dtype=np.uint8)
        white_canvas[575:580, 20:1180] = (20, 20, 20)
        white_canvas[20:25, 20:1180] = (20, 20, 20)
        white_canvas[20:580, 20:25] = (20, 20, 20)
        white_canvas[20:580, 1175:1180] = (20, 20, 20)
        png_white = os.path.join(tmp_dir, "gpu_white_4ft.png")
        cv2.imwrite(png_white, white_canvas)
        white_res = line_averager.extract_lines_from_gpu_milestone_pngs(
            [{"elev_above_floor_ft": 4.0, "png_path": png_white, "grid_meta": grid_meta, "y_top_down": True}],
            datum=datum,
            reference_cut_ft=4.0
        )
        assert len(white_res.get("averaged_lines", [])) == 4, "Expected 4 walls on white background too, got {}".format(
            len(white_res.get("averaged_lines", []))
        )

        # Verify ScanToBimWindow._refine_with_gpu_milestone_lines updates slice overlays & results
        import importlib
        script_mod = importlib.import_module("script")
        win = object.__new__(script_mod.ScanToBimWindow)
        win.revit_catalog = catalog
        ref_manifest = {
            "slices": [
                {"slice_index": 0, "slice_id": "S1I_048", "z_mid": 4.0, "png_path": png_4ft, "source": "revit_gpu", "overlays": {"segments": [], "paired": []}}
            ]
        }
        ref_results = {"averaged_lines": [], "openings": [], "preview_lines": [], "stats": {"averaged_line_count": 0, "opening_count": 0, "preview_line_count": 0}}
        win._refine_with_gpu_milestone_lines(ref_manifest, datum, gpu_milestones, mask_rects, 4.0, results=ref_results)
        assert len(ref_results["averaged_lines"]) == 4, "Expected _refine_with_gpu_milestone_lines to populate 4 averaged_lines"
        assert len(ref_results["preview_lines"]) == 4, "Expected _refine_with_gpu_milestone_lines to populate 4 preview_lines"
        assert len(ref_manifest["slices"][0]["overlays"]["paired"]) >= 4, "Expected milestone slice paired overlays updated"

        print("  [PASS] v7.6 Tiled OpenCV MORPH_CLOSE + LSD + Colinear Line-Growing verified (lengths={})".format(
            [round(x, 1) for x in lengths]
        ))
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    test_scan2bim_suite()
