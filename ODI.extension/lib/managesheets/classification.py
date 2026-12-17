# -*- coding: utf-8 -*-
import os
from odishared import jsontext as json
import re

DEFAULT_CONFIG_PATH = os.path.join(os.path.dirname(__file__), "classification.json")
USER_APPDATA = os.environ.get('APPDATA', '')
USER_CONFIG_DIR = os.path.join(USER_APPDATA, 'OXYZEN_Digital', 'ManageSheets')
USER_CONFIG_PATH = os.path.join(USER_CONFIG_DIR, 'classification.json')

def load_config():
    config_to_load = USER_CONFIG_PATH if os.path.exists(USER_CONFIG_PATH) else DEFAULT_CONFIG_PATH
    if os.path.exists(config_to_load):
        try:
            with open(config_to_load, "r") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "DRAWING_TYPES": {},
        "CLASSIFICATION_DICT": {},
        "SHEET_TYPE_SYNONYMS": {},
        "NAMING_SCHEMES": {}
    }

config = load_config()
DRAWING_TYPES = config.get("DRAWING_TYPES", {})
CLASSIFICATION_DICT = config.get("CLASSIFICATION_DICT", {})
SHEET_TYPE_SYNONYMS = config.get("SHEET_TYPE_SYNONYMS", {})
NAMING_SCHEMES = config.get("NAMING_SCHEMES", {})

# Flattens the dict into a single lookup for fast sheet classification
# Key: lowercased sheet name
# Value: dict with keys: discipline, contentGroup, drawingType, drawingTypeCode
FLAT_CLASSIFICATION = {}
NORM_FLAT = {}

def reload_classification(custom_dict=None):
    global CLASSIFICATION_DICT, FLAT_CLASSIFICATION, NORM_FLAT
    if custom_dict:
        CLASSIFICATION_DICT = custom_dict
    else:
        config = load_config()
        CLASSIFICATION_DICT = config.get("CLASSIFICATION_DICT", {})
        
    FLAT_CLASSIFICATION = {}
    for disc, groups in CLASSIFICATION_DICT.items():
        for group, sheets in groups.items():
            for item in sheets:
                if len(item) >= 2:
                    s_name = item[0]
                    s_code = str(item[1])
                    FLAT_CLASSIFICATION[s_name.lower()] = {
                        "discipline": disc,
                        "contentGroup": group,
                        "drawingType": DRAWING_TYPES.get(s_code, "Unknown"),
                        "drawingTypeCode": s_code,
                        "originalName": s_name
                    }
    NORM_FLAT = {normalize_sheet_name(k): v for k, v in FLAT_CLASSIFICATION.items()}

def normalize_sheet_name(name):
    """Normalize sheet name for better fuzzy matching."""
    # Remove common prefixes like 'A-101 ' or 'A101 - '
    name = re.sub(r'^[A-Z]+\-?\d+[A-Z]?\s*[-|:]?\s*', '', name, flags=re.IGNORECASE)
    # Remove 'Overall', 'Enlarged', 'Level' to focus on core name if desired, or keep it.
    # We will just strip non-alphanumeric except spaces.
    name = re.sub(r'[^\w\s]', '', name)
    # Convert multiple spaces to single
    name = re.sub(r'\s+', ' ', name).strip().lower()
    return name

def save_config_to_disk(class_dict=None, naming_schemes=None):
    if class_dict is not None:
        config["CLASSIFICATION_DICT"] = class_dict
    if naming_schemes is not None:
        config["NAMING_SCHEMES"] = naming_schemes
        
    if not os.path.exists(USER_CONFIG_DIR):
        try:
            os.makedirs(USER_CONFIG_DIR)
        except Exception:
            pass
            
    try:
        with open(USER_CONFIG_PATH, "w") as f:
            json.dump(config, f, indent=4)
    except Exception:
        pass

reload_classification()

def classify_sheet(sheet_number, sheet_name=None):
    if sheet_name is None:
        sheet_name = sheet_number
    lower_name = sheet_name.lower()
    norm_name = normalize_sheet_name(sheet_name)
    
    # 1. Exact match
    if lower_name in FLAT_CLASSIFICATION:
        return FLAT_CLASSIFICATION[lower_name]
        
    # 2. Normalized Exact match
    if norm_name in NORM_FLAT and norm_name:
        return NORM_FLAT[norm_name]
        
    # 3. Partial match (longest match wins)
    best_match = None
    best_len = 0
    
    # Try normalized partial match first
    for k, v in NORM_FLAT.items():
        if k and k in norm_name and len(k) > best_len:
            best_len = len(k)
            best_match = v
            
    if best_match:
        return best_match
        
    # Default fallback
    return {
        "discipline": "Unknown",
        "contentGroup": "Uncategorized",
        "drawingType": "Unknown",
        "drawingTypeCode": "99",
        "originalName": sheet_name
    }
