# -*- coding: utf-8 -*-
"""
Module C: Preview Bridge & Cut-Plane Slicer for Scan-to-BIM Engine.
Computes cut-plane slices across averaged 2D networks, maps categorized preview layers
(Walls, Openings, Ducts, Ceiling Bounds), and manages temporary high-visibility Revit
ModelCurves and native baking transactions with offline CPython fallback.

Compatible with CPython 3.x and IronPython 2.7 (pyRevit / Revit API).
"""

from __future__ import print_function, division, absolute_import
import math
import sys

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("System.Collections")
    from System.Collections.Generic import List

    from Autodesk.Revit.DB import (
        FilteredElementCollector,
        BuiltInCategory,
        BuiltInParameter,
        ElementId,
        XYZ,
        Line,
        Plane,
        SketchPlane,
        ModelCurve,
        Wall,
        OverrideGraphicSettings,
        Color as RevitColor,
        Transaction,
        TransactionStatus,
        IFailuresPreprocessor,
        FailureProcessingResult,
        FailureSeverity,
        WallLocationLine
    )
    HAS_REVIT_API = True
except ImportError:
    HAS_REVIT_API = False

    class _NetList(list):
        def Add(self, item):
            self.append(item)

        @property
        def Count(self):
            return len(self)

    class _NetListFactory(object):
        def __getitem__(self, item):
            return _NetList

        def __call__(self, *args, **kwargs):
            return _NetList(*args, **kwargs)

    List = _NetListFactory()
    IFailuresPreprocessor = object
    ElementId = object
    RevitColor = None
    OverrideGraphicSettings = object
    XYZ = object
    Line = object
    Plane = object
    SketchPlane = object
    ModelCurve = object
    Wall = object
    Transaction = object
    FilteredElementCollector = object
    BuiltInCategory = object
    BuiltInParameter = object
    WallLocationLine = object


# -----------------------------------------------------------------------------
# Layer Constants & Color Specifications
# -----------------------------------------------------------------------------
LAYER_WALLS = "Preview_Walls"
LAYER_OPENINGS = "Preview_Openings"
LAYER_DUCTS = "Preview_Ducts"
LAYER_CEILING_BOUNDS = "Preview_Ceiling_Bounds"
LAYER_CAGE_BASE = "Preview_Cage_Base"
LAYER_CAGE_POSTS = "Preview_Cage_Posts"

LAYER_COLORS = {
    LAYER_WALLS: (249, 115, 22),          # Orange (RGB)
    LAYER_OPENINGS: (6, 182, 212),        # Cyan (RGB)
    LAYER_DUCTS: (13, 148, 136),          # Teal (RGB)
    LAYER_CEILING_BOUNDS: (139, 92, 246), # Violet (RGB)
    LAYER_CAGE_BASE: (16, 185, 129),      # Emerald (RGB)
    LAYER_CAGE_POSTS: (234, 179, 8)       # Amber (RGB)
}


# -----------------------------------------------------------------------------
# Safe Revit Helpers & Failure Preprocessor
# -----------------------------------------------------------------------------
def get_id_val(elem_id):
    """Safely retrieves integer or long value of an ElementId across Revit 2024+ and earlier."""
    if elem_id is None:
        return -1
    if hasattr(elem_id, "Value"):
        return elem_id.Value
    if hasattr(elem_id, "IntegerValue"):
        return elem_id.IntegerValue
    try:
        return int(elem_id)
    except Exception:
        return -1


def to_element_id(val):
    """Safely converts an integer, string, or ElementId to a valid Revit ElementId."""
    if not HAS_REVIT_API or val is None:
        return None
    if isinstance(val, ElementId):
        return val
    try:
        return ElementId(int(val))
    except Exception:
        return None


class SilentErrorPreprocessor(IFailuresPreprocessor):
    """
    Suppresses minor triangulation, geometry overlap, or tolerance warnings
    so they never roll back preview or baking transactions.
    """
    def PreprocessFailures(self, failuresAccessor):
        failures = failuresAccessor.GetFailureMessages()
        for failure in failures:
            try:
                severity = failure.GetSeverity()
                if severity == FailureSeverity.Warning:
                    failuresAccessor.DeleteWarning(failure)
            except Exception:
                pass
        return FailureProcessingResult.Continue


# -----------------------------------------------------------------------------
# 1. Cut-Plane Slicer
# -----------------------------------------------------------------------------
def _determine_layer(item, default_layer=LAYER_WALLS):
    """Resolves preview layer categorization from item metadata."""
    existing_layer = item.get("layer")
    if existing_layer in (
        LAYER_WALLS,
        LAYER_OPENINGS,
        LAYER_DUCTS,
        LAYER_CEILING_BOUNDS,
        LAYER_CAGE_BASE,
        LAYER_CAGE_POSTS
    ):
        return existing_layer

    category = str(item.get("category", "")).lower()
    kind = str(item.get("kind", "")).lower()
    domain = str(item.get("domain", "")).lower()
    name = str(item.get("name", "")).lower()

    if domain == "mep" or "duct" in category or "duct" in kind or "duct" in name:
        return LAYER_DUCTS
    if domain == "ceiling" or "ceiling" in category or "ceiling" in kind or "soffit" in name or "ceiling" in name:
        return LAYER_CEILING_BOUNDS
    if (item.get("opening_class") or
            item.get("is_opening") or
            "opening" in category or
            "door" in name or
            "window" in name):
        return LAYER_OPENINGS

    return default_layer


def _is_relevant_to_z(item, z_cut, z_floor, z_ceiling, layer):
    """Checks whether an item vertically intersects or is relevant to the z_cut plane."""
    # Check explicit min/max Z if present
    if "z_min" in item and ("z_max" in item or "max_z" in item):
        z_min = float(item["z_min"])
        z_max = float(item.get("z_max", item.get("max_z")))
        return (z_min - 0.25) <= z_cut <= (z_max + 0.25)

    # Check base elevation + height
    if "base_elevation_ft" in item:
        b_z = float(item["base_elevation_ft"])
        h_z = float(item.get("height_ft", 10.0))
        return (b_z - 0.25) <= z_cut <= (b_z + h_z + 0.25)

    if "elevation_ft" in item and "height_ft" in item:
        b_z = float(item["elevation_ft"])
        h_z = float(item["height_ft"])
        return (b_z - 0.25) <= z_cut <= (b_z + h_z + 0.25)

    is_plenum_zone = (z_ceiling is not None and z_cut >= (z_ceiling - 0.25))

    if layer == LAYER_DUCTS:
        # Ducts are relevant in plenum zone or when domain is MEP
        if is_plenum_zone:
            return True
        if "elevation_ft" in item:
            return abs(float(item["elevation_ft"]) - z_cut) <= 2.0
        return True

    if layer == LAYER_CEILING_BOUNDS:
        # Ceiling bounds are relevant when near ceiling elevation or in plenum
        if is_plenum_zone:
            return True
        if z_ceiling is not None:
            return abs(z_cut - z_ceiling) <= 1.5
        return True

    if layer == LAYER_OPENINGS:
        # Openings (doors/windows) default to 0 to 7 ft above floor unless specified
        sill = float(item.get("sill_height_ft", 0.0))
        head = float(item.get("head_height_ft", 7.0))
        sill_z = z_floor + sill
        head_z = z_floor + head
        return (sill_z - 0.25) <= z_cut <= (head_z + 0.25)

    if layer == LAYER_WALLS:
        # If in plenum zone, only full-height walls extend into plenum
        if is_plenum_zone:
            subcat = str(item.get("wall_subcategory", "")).lower()
            if "partial" in subcat or "low" in subcat:
                return False
            if "height_ft" in item and z_ceiling is not None:
                if float(item["height_ft"]) < (z_ceiling - z_floor):
                    return False
        return True

    return True


def slice_averaged_network_at_elevation(averaged_lines, openings, cut_elev_above_floor_ft=4.0, datum=None):
    """
    Computes absolute cut Z: z_cut = (datum.get("z_floor", 0.0) if datum else 0.0) + float(cut_elev_above_floor_ft).
    Projects & filters averaged_lines and openings intersecting or relevant to z_cut:
      - "Preview_Walls" (solid walls at z_cut)
      - "Preview_Openings" (doors, windows, curtainwall openings at z_cut)
      - "Preview_Ducts" (MEP duct centerlines/widths when in plenum or duct domain)
      - "Preview_Ceiling_Bounds" (ceiling/soffit boundary lines)

    Returns a list of preview line item dictionaries matching the required schema:
      {"uid": str, "layer": str, "name": str, "start_point": [sx, sy, z_cut],
       "end_point": [ex, ey, z_cut], "thickness_ft": float, "nominal_in": float,
       "length_ft": float, "persistence_pct": float, "opening_class": str, "approved": bool}
    """
    if datum and isinstance(datum, dict):
        z_floor = float(datum.get("z_floor", 0.0))
        z_ceiling = datum.get("z_ceiling")
        if z_ceiling is not None:
            z_ceiling = float(z_ceiling)
        elif "ceiling_height_ft" in datum:
            z_ceiling = z_floor + float(datum["ceiling_height_ft"])
    elif datum:
        z_floor = float(getattr(datum, "z_floor", 0.0))
        z_ceiling = getattr(datum, "z_ceiling", None)
        if z_ceiling is not None:
            z_ceiling = float(z_ceiling)
    else:
        z_floor = 0.0
        z_ceiling = None

    z_cut = z_floor + float(cut_elev_above_floor_ft)

    preview_items = []
    idx = 0

    # 1. Process averaged_lines
    if averaged_lines:
        for item in averaged_lines:
            idx += 1
            layer = _determine_layer(item, default_layer=LAYER_WALLS)

            if not _is_relevant_to_z(item, z_cut, z_floor, z_ceiling, layer):
                continue

            sp = item.get("start_point") or item.get("start", [0, 0])
            ep = item.get("end_point") or item.get("end", [0, 0])
            if len(sp) < 2 or len(ep) < 2:
                continue

            sx = float(sp[0])
            sy = float(sp[1])
            ex = float(ep[0])
            ey = float(ep[1])

            dx = ex - sx
            dy = ey - sy
            length_ft = math.sqrt(dx * dx + dy * dy)
            if length_ft < 0.05:
                continue

            thickness_ft = float(item.get("thickness_ft", item.get("wall_thickness_ft", item.get("width_ft", 0.6667))))
            nominal_in = float(item.get("nominal_in", round(thickness_ft * 12.0, 1)))
            persistence_pct = float(item.get("persistence_pct", item.get("confidence", 100.0)))
            opening_class = str(item.get("opening_class", item.get("opening_type", "")))
            approved = bool(item.get("approved", item.get("checked", True)))
            uid = str(item.get("uid") or item.get("id") or ("preview_%s_%d" % (layer.lower(), idx)))
            name = str(item.get("name") or item.get("wall_type_name") or layer)

            preview_items.append({
                "uid": uid,
                "layer": layer,
                "name": name,
                "start_point": [round(sx, 4), round(sy, 4), round(z_cut, 4)],
                "end_point": [round(ex, 4), round(ey, 4), round(z_cut, 4)],
                "thickness_ft": round(thickness_ft, 4),
                "nominal_in": round(nominal_in, 2),
                "length_ft": round(length_ft, 4),
                "persistence_pct": round(persistence_pct, 2),
                "opening_class": opening_class,
                "approved": approved
            })

    # 2. Process openings
    if openings:
        for item in openings:
            idx += 1
            layer = _determine_layer(item, default_layer=LAYER_OPENINGS)

            if not _is_relevant_to_z(item, z_cut, z_floor, z_ceiling, layer):
                continue

            sp = item.get("start_point") or item.get("start", [0, 0])
            ep = item.get("end_point") or item.get("end", [0, 0])
            if len(sp) < 2 or len(ep) < 2:
                continue

            sx = float(sp[0])
            sy = float(sp[1])
            ex = float(ep[0])
            ey = float(ep[1])

            dx = ex - sx
            dy = ey - sy
            length_ft = math.sqrt(dx * dx + dy * dy)
            if length_ft < 0.05:
                continue

            thickness_ft = float(item.get("thickness_ft", item.get("wall_thickness_ft", item.get("width_ft", 0.6667))))
            nominal_in = float(item.get("nominal_in", round(thickness_ft * 12.0, 1)))
            persistence_pct = float(item.get("persistence_pct", item.get("confidence", 100.0)))
            opening_class = str(item.get("opening_class", item.get("opening_type", item.get("type", "Door"))))
            approved = bool(item.get("approved", item.get("checked", True)))
            uid = str(item.get("uid") or item.get("id") or ("preview_%s_%d" % (layer.lower(), idx)))
            name = str(item.get("name") or ("Opening %s" % opening_class))

            preview_items.append({
                "uid": uid,
                "layer": layer,
                "name": name,
                "start_point": [round(sx, 4), round(sy, 4), round(z_cut, 4)],
                "end_point": [round(ex, 4), round(ey, 4), round(z_cut, 4)],
                "thickness_ft": round(thickness_ft, 4),
                "nominal_in": round(nominal_in, 2),
                "length_ft": round(length_ft, 4),
                "persistence_pct": round(persistence_pct, 2),
                "opening_class": opening_class,
                "approved": approved
            })

    return preview_items


def _parse_datum_z(datum):
    """Extracts (z_floor, z_ceiling) floats from a datum dict, scalar, or object."""
    z_floor = 0.0
    z_ceiling = None
    if datum and isinstance(datum, dict):
        z_floor = float(datum.get("z_floor", datum.get("floor_z", 0.0)))
        zc = datum.get("z_ceiling", datum.get("ceiling_z"))
        if zc is not None:
            z_ceiling = float(zc)
        elif "ceiling_height_ft" in datum:
            z_ceiling = z_floor + float(datum["ceiling_height_ft"])
        elif "story_height" in datum:
            z_ceiling = z_floor + float(datum["story_height"])
    elif datum is not None and isinstance(datum, (int, float)):
        z_floor = float(datum)
    elif datum is not None:
        z_floor = float(getattr(datum, "z_floor", 0.0))
        zc = getattr(datum, "z_ceiling", None)
        if zc is not None:
            z_ceiling = float(zc)
    return z_floor, z_ceiling


def build_enclosure_cage_lines(averaged_lines, datum=None, cut_elev_above_floor_ft=4.0, x_slices=None, y_slices=None):
    """
    Generates a 3D Enclosure Cage list of line dicts from clean median wall location lines,
    datum (z_floor, z_ceiling), and optional X/Y vertical slice extents:
      1. Cut / Location Lines at z_cut = z_floor + cut_elev_above_floor_ft (layer="Preview_Walls")
      2. Base Perimeter Lines at z_floor (layer="Preview_Cage_Base")
      3. Top Perimeter Lines at z_top (from wall z_max or z_ceiling) (layer="Preview_Ceiling_Bounds")
      4. Vertical Corner / Endpoint Posts from z_floor to z_top at unique wall endpoints
         deduplicated within 0.25 ft (layer="Preview_Cage_Posts")
    """
    if not averaged_lines:
        return []

    z_floor, z_ceiling = _parse_datum_z(datum)
    z_cut = z_floor + float(cut_elev_above_floor_ft)

    # Infer vertical ceiling/wall top extent from X/Y vertical slices if datum lacks z_ceiling
    slice_z_ceil_candidates = []
    for vs_group in (x_slices, y_slices):
        if not vs_group:
            continue
        vs_list = vs_group.get("slices", []) if isinstance(vs_group, dict) else vs_group
        for vs in vs_list:
            if not isinstance(vs, dict):
                continue
            overlays = vs.get("overlays") or {}
            segs = list(overlays.get("segments", [])) + list(overlays.get("paired", []))
            for seg in segs:
                kind = str(seg.get("kind", "")).lower()
                orient = str(seg.get("orientation", "")).lower()
                s_pt = seg.get("start") or []
                e_pt = seg.get("end") or []
                if len(s_pt) < 2 or len(e_pt) < 2:
                    continue
                z1, z2 = float(s_pt[1]), float(e_pt[1])
                if "ceiling" in kind or "soffit" in kind:
                    slice_z_ceil_candidates.append(0.5 * (z1 + z2))
                elif orient == "vertical" or "wall" in kind:
                    slice_z_ceil_candidates.append(max(z1, z2))

    inferred_z_top = z_ceiling
    if inferred_z_top is None and slice_z_ceil_candidates:
        valid_tops = [z for z in slice_z_ceil_candidates if z > z_floor + 0.5]
        if valid_tops:
            inferred_z_top = max(valid_tops)

    if inferred_z_top is None:
        line_z_max = [
            float(it.get("z_max", it.get("max_z")))
            for it in averaged_lines
            if it.get("z_max", it.get("max_z")) is not None
        ]
        if line_z_max and max(line_z_max) > z_floor + 0.5:
            inferred_z_top = max(line_z_max)
        else:
            inferred_z_top = z_floor + 10.0

    cage_lines = []
    unique_posts = []  # list of [x, y, z_top, thickness_in, persistence_pct, is_approved]
    wall_idx = 0

    for item in averaged_lines:
        sp = item.get("start_point") or item.get("start") or []
        ep = item.get("end_point") or item.get("end") or []
        if len(sp) < 2 or len(ep) < 2:
            continue

        sx, sy = float(sp[0]), float(sp[1])
        ex, ey = float(ep[0]), float(ep[1])
        length_ft = math.hypot(ex - sx, ey - sy)
        if length_ft < 0.05:
            continue

        wall_idx += 1
        thickness_ft = float(item.get("thickness_ft", item.get("wall_thickness_ft", item.get("width_ft", 0.50))))
        thickness_in = float(item.get("thickness_in", item.get("nominal_in", round(thickness_ft * 12.0, 2))))
        persistence_pct = float(item.get("persistence_pct", item.get("confidence", 100.0)))
        is_approved = bool(item.get("is_approved", item.get("approved", item.get("checked", True))))
        base_name = str(item.get("name") or item.get("wall_type_name") or ("Wall_%d" % wall_idx))
        base_uid = str(item.get("uid") or item.get("id") or ("wall_%d" % wall_idx))
        opening_class = str(item.get("opening_class", item.get("opening_type", "")))

        raw_z_top = item.get("z_max", item.get("max_z"))
        if raw_z_top is not None:
            z_top = float(raw_z_top)
            if z_ceiling is not None and abs(z_top - z_ceiling) <= 0.5:
                z_top = z_ceiling
        else:
            z_top = inferred_z_top

        if z_top <= z_floor + 0.1:
            z_top = inferred_z_top if inferred_z_top > z_floor + 0.1 else (z_floor + 10.0)

        # 1. Cut / Location Line at z_cut
        cage_lines.append({
            "uid": "%s_cut" % base_uid,
            "layer": LAYER_WALLS,
            "name": base_name,
            "start_point": [round(sx, 4), round(sy, 4), round(z_cut, 4)],
            "end_point": [round(ex, 4), round(ey, 4), round(z_cut, 4)],
            "thickness_ft": round(thickness_ft, 4),
            "thickness_in": round(thickness_in, 2),
            "nominal_in": round(thickness_in, 2),
            "length_ft": round(length_ft, 4),
            "persistence_pct": round(persistence_pct, 2),
            "opening_class": opening_class,
            "is_approved": is_approved,
            "approved": is_approved
        })

        # 2. Base Perimeter Line at z_floor
        cage_lines.append({
            "uid": "%s_base" % base_uid,
            "layer": LAYER_CAGE_BASE,
            "name": "%s Base" % base_name,
            "start_point": [round(sx, 4), round(sy, 4), round(z_floor, 4)],
            "end_point": [round(ex, 4), round(ey, 4), round(z_floor, 4)],
            "thickness_ft": round(thickness_ft, 4),
            "thickness_in": round(thickness_in, 2),
            "nominal_in": round(thickness_in, 2),
            "length_ft": round(length_ft, 4),
            "persistence_pct": round(persistence_pct, 2),
            "opening_class": "",
            "is_approved": is_approved,
            "approved": is_approved
        })

        # 3. Top Perimeter Line at z_top
        cage_lines.append({
            "uid": "%s_top" % base_uid,
            "layer": LAYER_CEILING_BOUNDS,
            "name": "%s Top" % base_name,
            "start_point": [round(sx, 4), round(sy, 4), round(z_top, 4)],
            "end_point": [round(ex, 4), round(ey, 4), round(z_top, 4)],
            "thickness_ft": round(thickness_ft, 4),
            "thickness_in": round(thickness_in, 2),
            "nominal_in": round(thickness_in, 2),
            "length_ft": round(length_ft, 4),
            "persistence_pct": round(persistence_pct, 2),
            "opening_class": "",
            "is_approved": is_approved,
            "approved": is_approved
        })

        # Collect endpoints for vertical corner/endpoint posts (dedup within 0.25 ft)
        for px, py in ((sx, sy), (ex, ey)):
            matched = False
            for post in unique_posts:
                if math.hypot(px - post[0], py - post[1]) <= 0.25:
                    if z_top > post[2]:
                        post[2] = z_top
                    matched = True
                    break
            if not matched:
                unique_posts.append([px, py, z_top, thickness_in, persistence_pct, is_approved])

    # 4. Vertical Corner / Endpoint Posts from z_floor to z_top
    for post_idx, post in enumerate(unique_posts):
        px, py, pz_top, p_thick_in, p_pers, p_app = post
        post_len = abs(pz_top - z_floor)
        if post_len < 0.05:
            continue
        cage_lines.append({
            "uid": "cage_post_%d" % (post_idx + 1),
            "layer": LAYER_CAGE_POSTS,
            "name": "Corner Post %d" % (post_idx + 1),
            "start_point": [round(px, 4), round(py, 4), round(z_floor, 4)],
            "end_point": [round(px, 4), round(py, 4), round(pz_top, 4)],
            "thickness_ft": round(p_thick_in / 12.0, 4),
            "thickness_in": round(p_thick_in, 2),
            "nominal_in": round(p_thick_in, 2),
            "length_ft": round(post_len, 4),
            "persistence_pct": round(p_pers, 2),
            "opening_class": "",
            "is_approved": p_app,
            "approved": p_app
        })

    return cage_lines


# -----------------------------------------------------------------------------
# 2. PreviewModelLineManager Class
# -----------------------------------------------------------------------------
class PreviewModelLineManager(object):
    """
    Revit Model Line Bridge & Baking Coordinator for Scan-to-BIM.
    Safely creates, overrides, and deletes temporary preview ModelCurves in Revit views,
    and commits approved elements to native Revit walls. Fully offline-safe in CPython.
    """
    def __init__(self):
        self.preview_model_curve_ids = []
        self.last_errors = []

    def clear_preview_model_lines(self, doc):
        """Safely deletes tracked preview ModelCurve elements inside a Revit Transaction."""
        if not HAS_REVIT_API or doc is None or not self.preview_model_curve_ids:
            self.preview_model_curve_ids = []
            return

        t = Transaction(doc, "Scan-to-BIM: Clear Preview Model Lines")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            del_list = List[ElementId]()
            for eid in self.preview_model_curve_ids:
                if doc.GetElement(eid):
                    del_list.Add(eid)
            if del_list.Count > 0:
                doc.Delete(del_list)
            t.Commit()
        except Exception as ex:
            self.last_errors.append("clear_preview_model_lines error: %s" % str(ex))
            t.RollBack()
        finally:
            self.preview_model_curve_ids = []

    def push_preview_model_lines(self, doc, preview_lines, z_cut_ft=4.0, view=None, level_elevation_ft=None, **kwargs):
        """
        Creates temporary ModelCurves for arbitrary 3D preview items (horizontal lines at any
        elevation Z, plus vertical posts and 3D cage lines) and applies layer-specific color
        overrides in the active view:
          - Preview_Walls: Orange (249, 115, 22)
          - Preview_Openings: Cyan (6, 182, 212)
          - Preview_Ducts: Teal (13, 148, 136)
          - Preview_Ceiling_Bounds: Violet (139, 92, 246)
          - Preview_Cage_Base: Emerald (16, 185, 129)
          - Preview_Cage_Posts: Amber (234, 179, 8)
        Returns list of created ElementIds. Offline-safe.
        """
        if level_elevation_ft is not None:
            z_cut_ft = float(level_elevation_ft)
        elif "cut_elevation_ft" in kwargs and kwargs["cut_elevation_ft"] is not None:
            z_cut_ft = float(kwargs["cut_elevation_ft"])
        if not HAS_REVIT_API or doc is None:
            return []

        self.last_errors = []
        created_ids = []

        t = Transaction(doc, "Scan-to-BIM: Preview Model Lines")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            # 1. Delete previous preview model lines first
            if self.preview_model_curve_ids:
                del_list = List[ElementId]()
                for eid in self.preview_model_curve_ids:
                    if doc.GetElement(eid):
                        del_list.Add(eid)
                if del_list.Count > 0:
                    doc.Delete(del_list)
                self.preview_model_curve_ids = []

            if not preview_lines:
                t.Commit()
                return []

            # 2. Cache horizontal SketchPlanes by Z elevation
            z_elev = float(z_cut_ft if z_cut_ft is not None else 4.0)
            horiz_sketch_planes = {}

            def _get_horiz_sketch_plane(z_val):
                z_key = round(float(z_val), 4)
                if z_key not in horiz_sketch_planes:
                    try:
                        plane = Plane.CreateByNormalAndOrigin(XYZ.BasisZ, XYZ(0.0, 0.0, z_key))
                    except AttributeError:
                        plane = Plane(XYZ.BasisZ, XYZ(0.0, 0.0, z_key))
                    horiz_sketch_planes[z_key] = SketchPlane.Create(doc, plane)
                return horiz_sketch_planes[z_key], z_key

            # 3. Cache Graphic Overrides per layer for the target view
            active_view = view or (getattr(doc, "ActiveView", None) if doc else None)
            ogs_cache = {}
            if active_view and hasattr(active_view, "SetElementOverrides") and RevitColor is not None:
                # Ensure lines category is visible in view
                try:
                    lines_cat_id = ElementId(BuiltInCategory.OST_Lines)
                    if hasattr(active_view, "GetCategoryHidden") and active_view.GetCategoryHidden(lines_cat_id):
                        active_view.SetCategoryHidden(lines_cat_id, False)
                except Exception:
                    pass

                for layer_name, (r, g, b) in LAYER_COLORS.items():
                    try:
                        ogs = OverrideGraphicSettings()
                        col = RevitColor(r, g, b)
                        ogs.SetProjectionLineColor(col)
                        ogs.SetProjectionLineWeight(4)
                        ogs.SetCutLineColor(col)
                        ogs.SetCutLineWeight(4)
                        ogs_cache[layer_name] = ogs
                    except Exception as ex_ogs:
                        self.last_errors.append("OGS build error: %s" % str(ex_ogs))

            # 4. Create ModelCurve for each 2D/3D preview item
            for item in preview_lines:
                sp = item.get("start_point", [0, 0, z_elev])
                ep = item.get("end_point", [0, 0, z_elev])
                sx = float(sp[0])
                sy = float(sp[1])
                sz = float(sp[2]) if len(sp) > 2 else z_elev
                ex = float(ep[0])
                ey = float(ep[1])
                ez = float(ep[2]) if len(ep) > 2 else z_elev

                dx = ex - sx
                dy = ey - sy
                dz = ez - sz
                seg_len = math.sqrt(dx * dx + dy * dy + dz * dz)
                if seg_len < 0.01:
                    continue

                try:
                    if abs(ez - sz) <= 0.05:
                        # Horizontal line: reuse/cache horizontal SketchPlane at z
                        sp_to_use, z_plane = _get_horiz_sketch_plane(0.5 * (sz + ez))
                        p1 = XYZ(sx, sy, z_plane)
                        p2 = XYZ(ex, ey, z_plane)
                    else:
                        # Vertical or arbitrary 3D line: compute orthogonal plane normal n = cross(dir, ref)
                        p1 = XYZ(sx, sy, sz)
                        p2 = XYZ(ex, ey, ez)
                        ux = dx / seg_len
                        uy = dy / seg_len
                        uz = dz / seg_len
                        if abs(ux) < 0.9:
                            rx, ry, rz = 1.0, 0.0, 0.0
                        else:
                            rx, ry, rz = 0.0, 1.0, 0.0
                        nx = uy * rz - uz * ry
                        ny = uz * rx - ux * rz
                        nz = ux * ry - uy * rx
                        n_len = math.sqrt(nx * nx + ny * ny + nz * nz)
                        if n_len < 1e-9:
                            continue
                        normal_xyz = XYZ(nx / n_len, ny / n_len, nz / n_len)
                        try:
                            plane = Plane.CreateByNormalAndOrigin(normal_xyz, p1)
                        except AttributeError:
                            plane = Plane(normal_xyz, p1)
                        sp_to_use = SketchPlane.Create(doc, plane)

                    if p1.DistanceTo(p2) < 0.01:
                        continue

                    line_geom = Line.CreateBound(p1, p2)
                    model_curve = doc.Create.NewModelCurve(line_geom, sp_to_use)
                    eid = model_curve.Id
                    created_ids.append(eid)

                    layer = item.get("layer", LAYER_WALLS)
                    ogs = ogs_cache.get(layer)
                    if ogs is not None and active_view:
                        try:
                            active_view.SetElementOverrides(eid, ogs)
                        except Exception:
                            pass
                except Exception as ex_create:
                    self.last_errors.append("NewModelCurve error: %s" % str(ex_create))
                    continue

            t.Commit()
            self.preview_model_curve_ids = list(created_ids)
            return list(created_ids)
        except Exception as ex_tx:
            self.last_errors.append("push_preview_model_lines failed: %s" % str(ex_tx))
            t.RollBack()
            return []

    def commit_approved_lines_to_revit(self, doc, approved_preview_lines, revit_catalog=None):
        """
        Converts approved Preview_Walls lines into native Revit Wall.Create calls
        (reusing revit_baker.bake_checked_candidates or direct Wall.Create),
        returning {"created_walls": int, "created_openings": int}. Offline-safe.
        """
        results = {
            "created_walls": 0,
            "created_openings": 0
        }
        if not HAS_REVIT_API or doc is None or not approved_preview_lines:
            return results

        wall_candidates = []
        opening_candidates = []

        for item in approved_preview_lines:
            if not item.get("approved", True):
                continue
            layer = item.get("layer", LAYER_WALLS)
            if layer == LAYER_WALLS:
                wall_candidates.append(item)
            elif layer == LAYER_OPENINGS:
                opening_candidates.append(item)

        if not wall_candidates and not opening_candidates:
            return results

        # Attempt to reuse revit_baker if present in the package
        baker_used = False
        try:
            from . import revit_baker
        except Exception:
            try:
                import revit_baker
            except Exception:
                revit_baker = None

        if revit_baker is not None and hasattr(revit_baker, "bake_checked_candidates") and wall_candidates:
            adapted_walls = []
            for w in wall_candidates:
                sp = w.get("start_point", [0, 0, 0])
                ep = w.get("end_point", [0, 0, 0])
                sp_z = float(sp[2]) if len(sp) > 2 else 0.0
                adapted_walls.append({
                    "uid": w.get("uid", ""),
                    "name": w.get("name", "Wall"),
                    "start_point": sp,
                    "end_point": ep,
                    "thickness_ft": float(w.get("thickness_ft", 0.6667)),
                    "checked": True,
                    "elevation_ft": sp_z,
                    "base_elevation_ft": float(w.get("base_elevation_ft", sp_z)),
                    "height_ft": float(w.get("height_ft", 10.0)),
                    "matched_type_id": w.get("matched_type_id"),
                    "matched_base_level_id": w.get("matched_base_level_id"),
                    "location_line": w.get("location_line", "WallCenterline"),
                    "wall_subcategory": w.get("wall_subcategory", "Full Walls")
                })
            try:
                candidate_payload = {"walls": adapted_walls}
                if revit_catalog and isinstance(revit_catalog, dict) and "levels" in revit_catalog:
                    candidate_payload["levels"] = revit_catalog["levels"]
                bake_res = revit_baker.bake_checked_candidates(doc, candidate_payload)
                results["created_walls"] = bake_res.get("created_walls", 0)
                baker_used = True
            except Exception as ex_baker:
                self.last_errors.append("revit_baker exception: %s" % str(ex_baker))
                baker_used = False

        if not baker_used and wall_candidates:
            results["created_walls"] = self._create_walls_direct(doc, wall_candidates, revit_catalog)

        if opening_candidates:
            results["created_openings"] = self._create_openings_direct(doc, opening_candidates)

        return results

    def _create_walls_direct(self, doc, wall_candidates, revit_catalog=None):
        """Direct native Revit Wall.Create fallback transaction when revit_baker is bypassed."""
        if not HAS_REVIT_API or doc is None or not wall_candidates:
            return 0

        created_count = 0
        t = Transaction(doc, "Scan-to-BIM: Commit Approved Walls")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            levels = (
                FilteredElementCollector(doc)
                .OfCategory(BuiltInCategory.OST_Levels)
                .WhereElementIsNotElementType()
                .ToElements()
            )
            fallback_level = levels[0] if levels else None
            if not fallback_level:
                self.last_errors.append("No levels found in document.")
                t.RollBack()
                return 0

            wall_types = (
                FilteredElementCollector(doc)
                .OfCategory(BuiltInCategory.OST_Walls)
                .WhereElementIsElementType()
                .ToElements()
            )
            fallback_wt = wall_types[0] if wall_types else None
            if not fallback_wt:
                self.last_errors.append("No wall types found in document.")
                t.RollBack()
                return 0

            for w in wall_candidates:
                sp = w.get("start_point", [0, 0, 0])
                ep = w.get("end_point", [0, 0, 0])
                sx, sy = float(sp[0]), float(sp[1])
                ex, ey = float(ep[0]), float(ep[1])
                sz = float(sp[2]) if len(sp) > 2 else 0.0

                p1 = XYZ(sx, sy, sz)
                p2 = XYZ(ex, ey, sz)
                if p1.DistanceTo(p2) < 0.50:
                    continue

                # Base Level matching
                base_lvl_id = None
                if w.get("matched_base_level_id"):
                    base_lvl_id = to_element_id(w["matched_base_level_id"])
                if not base_lvl_id or not doc.GetElement(base_lvl_id):
                    best_lvl = fallback_level
                    min_diff = float("inf")
                    for lvl in levels:
                        elev = float(lvl.Elevation) if hasattr(lvl, "Elevation") else 0.0
                        diff = abs(elev - sz)
                        if diff < min_diff:
                            min_diff = diff
                            best_lvl = lvl
                    base_lvl_id = best_lvl.Id

                base_elem = doc.GetElement(base_lvl_id)
                base_elev = float(base_elem.Elevation) if (base_elem and hasattr(base_elem, "Elevation")) else 0.0
                base_offset = float(w.get("base_offset_ft", sz - base_elev))

                # Wall Type matching
                wt_id = None
                if w.get("matched_type_id"):
                    wt_id = to_element_id(w["matched_type_id"])
                if not wt_id or not doc.GetElement(wt_id):
                    target_thick = float(w.get("thickness_ft", 0.6667))
                    best_wt = fallback_wt
                    min_thick_diff = float("inf")
                    for wt in wall_types:
                        p_w = wt.get_Parameter(BuiltInParameter.WALL_ATTR_WIDTH_PARAM)
                        if p_w:
                            w_val = float(p_w.AsDouble())
                            diff = abs(w_val - target_thick)
                            if diff < min_thick_diff:
                                min_thick_diff = diff
                                best_wt = wt
                    wt_id = best_wt.Id

                height = max(0.5, float(w.get("height_ft", 10.0)))
                curve = Line.CreateBound(p1, p2)

                try:
                    new_wall = Wall.Create(doc, curve, wt_id, base_lvl_id, height, base_offset, False, False)
                    p_base_off = new_wall.get_Parameter(BuiltInParameter.WALL_BASE_OFFSET)
                    if p_base_off and not p_base_off.IsReadOnly:
                        p_base_off.Set(base_offset)
                    created_count += 1
                except Exception as ex_w:
                    self.last_errors.append("Direct Wall.Create failed: %s" % str(ex_w))
                    continue

            t.Commit()
            return created_count
        except Exception as ex_tx:
            self.last_errors.append("Wall creation transaction failed: %s" % str(ex_tx))
            t.RollBack()
            return 0

    def _create_openings_direct(self, doc, opening_candidates):
        """Attempts to cut native openings into host walls along opening lines."""
        if not HAS_REVIT_API or doc is None or not opening_candidates:
            return 0

        created_openings = 0
        t = Transaction(doc, "Scan-to-BIM: Commit Openings")
        t_opts = t.GetFailureHandlingOptions()
        t_opts.SetFailuresPreprocessor(SilentErrorPreprocessor())
        t.SetFailureHandlingOptions(t_opts)

        t.Start()
        try:
            walls = (
                FilteredElementCollector(doc)
                .OfCategory(BuiltInCategory.OST_Walls)
                .WhereElementIsNotElementType()
                .ToElements()
            )
            if not walls:
                t.Commit()
                return 0

            for op in opening_candidates:
                sp = op.get("start_point", [0, 0, 0])
                ep = op.get("end_point", [0, 0, 0])
                sx, sy = float(sp[0]), float(sp[1])
                ex, ey = float(ep[0]), float(ep[1])
                mx = (sx + ex) * 0.5
                my = (sy + ey) * 0.5
                mid_z = float(sp[2]) if len(sp) > 2 else 0.0

                sill_ft = float(op.get("sill_height_ft", 0.0))
                head_ft = float(op.get("head_height_ft", 7.0))
                if head_ft <= sill_ft:
                    head_ft = sill_ft + 7.0

                host_wall = None
                min_dist = 2.0
                for w in walls:
                    loc = getattr(w, "Location", None)
                    if loc and hasattr(loc, "Curve"):
                        c = loc.Curve
                        res = c.Project(XYZ(mx, my, mid_z))
                        if res:
                            dist = res.XYZPoint.DistanceTo(XYZ(mx, my, mid_z))
                            if dist < min_dist:
                                min_dist = dist
                                host_wall = w

                if not host_wall:
                    continue

                try:
                    p_bottom = XYZ(sx, sy, mid_z + sill_ft)
                    p_top = XYZ(ex, ey, mid_z + head_ft)
                    doc.Create.NewOpening(host_wall, p_bottom, p_top)
                    created_openings += 1
                except Exception as ex_op:
                    self.last_errors.append("NewOpening error: %s" % str(ex_op))
                    continue

            t.Commit()
            return created_openings
        except Exception as ex_all:
            self.last_errors.append("Opening transaction error: %s" % str(ex_all))
            t.RollBack()
            return 0
