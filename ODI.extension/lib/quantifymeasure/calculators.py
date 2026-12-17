# -*- coding: utf-8 -*-
"""Material quantity calculators and settings management for Quantify & Measure.

Compatible with both IronPython 2.7 and CPython 3.
"""

from odishared import jsontext as json
import os

DEFAULT_SETTINGS_FILE = os.path.join(
    os.path.dirname(__file__), "calculation_settings.json"
)
USER_SETTINGS_DIR = os.path.join(
    os.environ.get("APPDATA", ""), "OXYZEN_Digital", "QuantifyAndMeasure"
)
SETTINGS_FILE = os.path.join(USER_SETTINGS_DIR, "calculation_settings.json")

CATEGORY_ALIASES = {
    "flooring": "floors",
    "floors": "floors",
    "pipe curves": "pipes",
    "pipes": "pipes",
    "duct curves": "ducts",
    "ducts": "ducts",
    "walls": "walls",
    "roofs": "roofs",
    "ceilings": "ceilings",
    "rooms": "rooms",
}

_DISCRETE_UNITS = set([
    "block",
    "brick",
    "stud",
    "tile",
    "bundle",
    "sheet",
    "ctn",
    "roll",
])

_CONTINUOUS_TWO_DEC_UNITS = set([
    "gal",
    "sy",
    "lf",
])


def _normalize_calc_item(item):
    """Return a canonical calculation item dictionary."""
    if not isinstance(item, dict):
        return {
            "itemId": "",
            "label": "",
            "type": "input",
            "value": 0,
        }
    return {
        "itemId": item.get("itemId", ""),
        "label": item.get("label", ""),
        "type": item.get("type", "input"),
        "value": item.get("value", 0),
    }


def _normalize_material_type(mat_type):
    """Return a canonical material type dictionary."""
    if not isinstance(mat_type, dict):
        return {
            "materialId": "",
            "name": "",
            "units": "",
            "calculationItems": [],
        }
    raw_items = mat_type.get("calculationItems", [])
    if not isinstance(raw_items, list):
        raw_items = []
    return {
        "materialId": mat_type.get("materialId", ""),
        "name": mat_type.get("name", ""),
        "units": mat_type.get("units", ""),
        "calculationItems": [_normalize_calc_item(i) for i in raw_items],
    }


def _normalize_group(group):
    """Return a canonical group dictionary."""
    if not isinstance(group, dict):
        return {"name": "General", "types": []}
    raw_types = group.get("types", [])
    if not isinstance(raw_types, list):
        raw_types = []
    return {
        "name": group.get("name", "General"),
        "types": [_normalize_material_type(t) for t in raw_types],
    }


def normalize_settings_data(raw_data):
    """Normalize legacy or canonical calculation settings into canonical schema.

    Canonical schema:
        {
            "categories": [
                {
                    "categoryId": ...,
                    "name": ...,
                    "groups": [
                        {
                            "name": ...,
                            "types": [
                                {
                                    "materialId": ...,
                                    "name": ...,
                                    "units": ...,
                                    "calculationItems": [...]
                                }
                            ]
                        }
                    ]
                }
            ]
        }
    """
    if not isinstance(raw_data, dict):
        return {"categories": []}

    raw_categories = raw_data.get("categories", [])
    if not isinstance(raw_categories, list):
        return {"categories": []}

    normalized_categories = []
    for cat in raw_categories:
        if not isinstance(cat, dict):
            continue

        cat_id = cat.get("categoryId", "")
        cat_name = cat.get("name", "")
        groups = []

        raw_groups = cat.get("groups")
        if isinstance(raw_groups, list):
            for grp in raw_groups:
                groups.append(_normalize_group(grp))

        raw_materials = cat.get("materials")
        if isinstance(raw_materials, list) and raw_materials:
            groups.append({
                "name": "General",
                "types": [_normalize_material_type(m) for m in raw_materials],
            })

        normalized_categories.append({
            "categoryId": cat_id,
            "name": cat_name,
            "groups": groups,
        })

    return {"categories": normalized_categories}


def _read_json_file(path):
    """Read and parse a JSON file safely; return None on failure."""
    if not path or not os.path.exists(path):
        return None
    try:
        with open(path, "r") as f:
            return json.load(f)
    except Exception:
        return None


def load_settings_dict():
    """Load calculation settings from user path or default bundled path."""
    raw = _read_json_file(SETTINGS_FILE)
    if raw is None:
        raw = _read_json_file(DEFAULT_SETTINGS_FILE)
    if raw is None:
        return {"categories": []}
    return normalize_settings_data(raw)


def save_settings_dict(data):
    """Normalize and persist calculation settings to the user settings file."""
    normalized = normalize_settings_data(data)
    if USER_SETTINGS_DIR and not os.path.exists(USER_SETTINGS_DIR):
        os.makedirs(USER_SETTINGS_DIR)
    with open(SETTINGS_FILE, "w") as f:
        json.dump(normalized, f, indent=2)
    return normalized


def _to_float(val, default=0.0):
    """Safely convert a value to float."""
    if val is None:
        return default
    try:
        return float(val)
    except (TypeError, ValueError):
        return default


def _resolve_category_key(cat_name):
    """Resolve a category name to its canonical lowercase key."""
    if not cat_name:
        return ""
    key = cat_name.strip().lower()
    return CATEGORY_ALIASES.get(key, key)


def _compute_waste_multiplier(items):
    """Compute combined waste and overlap multiplier from preset items."""
    mult = 1.0
    if "waste_factor" in items:
        wf = items["waste_factor"]
        if wf >= 2.0:
            mult = mult * (1.0 + wf / 100.0)
        elif 1.0 < wf < 2.0:
            mult = mult * wf
    if "overlap_factor" in items:
        of = items["overlap_factor"]
        if of > 0.0:
            mult = mult * of
    return mult


def _format_quantity(qty, unit_str):
    """Format numeric quantity and unit string cleanly for display."""
    qty = float(qty)
    unit_clean = unit_str.strip() if unit_str else ""
    unit_lower = unit_clean.lower()

    if unit_lower in _CONTINUOUS_TWO_DEC_UNITS:
        num_text = "{:,.2f}".format(qty)
    elif unit_lower in _DISCRETE_UNITS:
        if qty < 1.0:
            num_text = "{:,.2f}".format(qty)
        else:
            num_text = "{:,.0f}".format(qty)
    elif qty < 10.0:
        num_text = "{:,.2f}".format(qty)
    else:
        num_text = "{:,.1f}".format(qty)

    if unit_clean:
        return "{} {}".format(num_text, unit_clean)
    return num_text


class MaterialCalculator(object):
    """Calculates material quantities from category presets and measurements."""

    def __init__(self, settings_data=None):
        """Initialize calculator from provided settings dict or disk."""
        self._settings = {"categories": []}
        self._presets_by_cat = {}
        self._cat_id_to_key = {}
        self.reload(settings_data)

    def reload(self, settings_data=None):
        """Reload settings and rebuild the category/preset lookup index."""
        if settings_data is not None:
            self._settings = normalize_settings_data(settings_data)
        else:
            self._settings = load_settings_dict()

        self._presets_by_cat = {}
        self._cat_id_to_key = {}

        for cat in self._settings.get("categories", []):
            cat_name = cat.get("name", "")
            cat_id = cat.get("categoryId", "")
            cat_key = _resolve_category_key(cat_name)
            if not cat_key and cat_id:
                cat_key = cat_id.strip().lower()
            if not cat_key:
                continue

            if cat_id:
                self._cat_id_to_key[cat_id.strip().lower()] = cat_key

            cat_presets = self._presets_by_cat.setdefault(cat_key, {})
            for grp in cat.get("groups", []):
                grp_name = grp.get("name", "")
                for typ in grp.get("types", []):
                    typ_name = typ.get("name", "")
                    if not typ_name:
                        continue
                    if grp_name:
                        preset_name = "{} - {}".format(grp_name, typ_name)
                    else:
                        preset_name = typ_name

                    item_map = {}
                    for item in typ.get("calculationItems", []):
                        item_id = item.get("itemId", "")
                        if item_id:
                            item_map[item_id] = _to_float(item.get("value"), 0.0)

                    cat_presets[preset_name] = {
                        "units": typ.get("units", ""),
                        "items": item_map,
                        "raw": typ,
                    }

    def _get_category_presets(self, cat_name):
        """Return the preset dictionary for a category name or categoryId."""
        if not cat_name:
            return {}
        key = _resolve_category_key(cat_name)
        if key in self._presets_by_cat:
            return self._presets_by_cat[key]
        raw_lower = cat_name.strip().lower()
        mapped = self._cat_id_to_key.get(raw_lower)
        if mapped and mapped in self._presets_by_cat:
            return self._presets_by_cat[mapped]
        return {}

    def get_presets_for_category(self, cat_name):
        """Return ['(None)'] followed by sorted preset names for the category."""
        presets = self._get_category_presets(cat_name)
        return ["(None)"] + sorted(presets.keys())

    def get_default_preset(self, cat_name):
        """Return the first real preset name for the category, or '(None)'."""
        presets = self._get_category_presets(cat_name)
        if presets:
            return sorted(presets.keys())[0]
        return "(None)"

    def get_preset_unit(self, cat_name, preset_name):
        """Return the unit string for a category preset, or ''."""
        if not preset_name or preset_name == "(None)":
            return ""
        presets = self._get_category_presets(cat_name)
        preset = presets.get(preset_name)
        if not preset:
            return ""
        return preset.get("units", "")

    def calculate(self, cat_name, preset_name, measurements_dict):
        """Calculate material quantity for a preset and measurement dictionary.

        Args:
            cat_name: Revit category name or alias.
            preset_name: Preset display name (e.g. 'Masonry - CMU - Standard (8x8x16)').
            measurements_dict: Dict with optional keys 'area_sf', 'length_ft',
                'perimeter_ft', 'volume_cf' (in Revit internal ft/SF/CF).

        Returns:
            Tuple of (numeric_qty, unit_str, formatted_str).
        """
        if not preset_name or preset_name == "(None)":
            return (None, "", "-")

        presets = self._get_category_presets(cat_name)
        preset = presets.get(preset_name)
        if not preset:
            return (None, "", "-")

        meas = measurements_dict if isinstance(measurements_dict, dict) else {}
        area_sf = _to_float(meas.get("area_sf"), 0.0)
        length_ft = _to_float(meas.get("length_ft"), 0.0)
        perimeter_ft = _to_float(meas.get("perimeter_ft"), 0.0)
        volume_cf = _to_float(meas.get("volume_cf"), 0.0)

        items = preset.get("items", {})
        unit_str = preset.get("units", "")
        waste = _compute_waste_multiplier(items)
        qty = None

        rate = None
        for rate_key in ("units_per_sf", "per_sf", "tiles_per_sf"):
            if rate_key in items:
                rate = items[rate_key]
                break

        if rate is not None:
            if area_sf <= 0.0:
                return (None, "", "-")
            qty = area_sf * rate * waste

        elif "face_area" in items:
            face_area = items["face_area"]
            if area_sf <= 0.0 or face_area <= 0.0:
                return (None, "", "-")
            qty = (area_sf / face_area) * waste

        elif "coverage_per_gal" in items:
            coverage = items["coverage_per_gal"]
            if area_sf <= 0.0 or coverage <= 0.0:
                return (None, "", "-")
            coats = items.get("coats", 1.0)
            if coats <= 0.0:
                coats = 1.0
            qty = (area_sf * coats / coverage) * waste

        elif "sheet_area" in items:
            sheet_area = items["sheet_area"]
            if area_sf <= 0.0 or sheet_area <= 0.0:
                return (None, "", "-")
            qty = (area_sf / sheet_area) * waste

        elif "bundles_per_sq" in items:
            if area_sf <= 0.0:
                return (None, "", "-")
            bundles = items["bundles_per_sq"]
            qty = (area_sf / 100.0) * bundles * waste

        elif "roll_area" in items or "roll_sf" in items:
            roll_area = items.get("roll_area", items.get("roll_sf", 0.0))
            if area_sf <= 0.0 or roll_area <= 0.0:
                return (None, "", "-")
            qty = (area_sf / roll_area) * waste

        elif "tile_area" in items:
            tile_area = items["tile_area"]
            if area_sf <= 0.0 or tile_area <= 0.0:
                return (None, "", "-")
            tiles_per_ctn = items.get("tiles_per_ctn", 1.0)
            if tiles_per_ctn <= 0.0:
                tiles_per_ctn = 1.0
            qty = ((area_sf / tile_area) * waste) / tiles_per_ctn

        elif "roll_len" in items:
            roll_len = items["roll_len"]
            base_len = perimeter_ft if perimeter_ft > 0.0 else length_ft
            if base_len <= 0.0 or roll_len <= 0.0:
                return (None, "", "-")
            qty = (base_len / roll_len) * waste

        elif "spacing" in items:
            spacing = items["spacing"]
            if length_ft <= 0.0 or spacing <= 0.0:
                return (None, "", "-")
            qty = ((length_ft * 12.0 / spacing) + 1.0) * waste

        elif unit_str.strip().upper() == "SY":
            if area_sf <= 0.0:
                return (None, "", "-")
            qty = (area_sf / 9.0) * waste

        elif unit_str.strip().upper() == "LF":
            if length_ft <= 0.0:
                return (None, "", "-")
            qty = length_ft * waste

        elif "factor" in items:
            base = area_sf if area_sf > 0.0 else (length_ft if length_ft > 0.0 else volume_cf)
            if base <= 0.0:
                return (None, "", "-")
            qty = base * items["factor"] * waste

        if qty is None:
            return (None, "", "-")

        return (qty, unit_str, _format_quantity(qty, unit_str))
