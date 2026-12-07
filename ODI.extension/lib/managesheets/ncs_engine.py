# -*- coding: utf-8 -*-
"""
Pure-Python National CAD Standard (NCS / AIA) Sheet Alignment Engine.

IronPython 2.7 + CPython 3 compatible.
Zero Revit API or WPF imports.
"""

import re

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    from . import classification
except Exception:
    try:
        from managesheets import classification
    except Exception:
        import classification


# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

NCS_DISCIPLINES = [
    ("CS", "Cover Sheet"),
    ("G", "General"),
    ("H", "Hazardous Materials"),
    ("V", "Survey"),
    ("B", "Geotechnical"),
    ("C", "Civil"),
    ("L", "Landscape"),
    ("S", "Structural"),
    ("A", "Architectural"),
    ("I", "Interiors"),
    ("Q", "Equipment"),
    ("F", "Fire Protection"),
    ("P", "Plumbing"),
    ("D", "Process"),
    ("M", "Mechanical"),
    ("E", "Electrical"),
    ("W", "Distributed Energy"),
    ("T", "Telecommunications"),
    ("R", "Resource"),
    ("X", "Other Disciplines"),
    ("Z", "Contractor Shop Drawings"),
    ("O", "Operations"),
    ("AD", "Arch Demolition"),
    ("AF", "Arch Finishes"),
    ("AG", "Arch Graphics"),
    ("AI", "Arch Interiors"),
    ("FA", "Fire Alarm"),
    ("MH", "HVAC"),
    ("MP", "HVAC Piping"),
    ("EL", "Electrical Lighting"),
    ("EP", "Electrical Power"),
    ("RA", "Existing Arch"),
    ("RS", "Existing Struct"),
    ("RP", "Existing Plumb"),
    ("RM", "Existing Mech"),
]

DISCIPLINE_OPTIONS = [u"{} - {}".format(c, n) for c, n in NCS_DISCIPLINES]
DISCIPLINE_CODE_TO_OPTION = dict((c, u"{} - {}".format(c, n)) for c, n in NCS_DISCIPLINES)
DISCIPLINE_OPTION_TO_CODE = dict((u"{} - {}".format(c, n), c) for c, n in NCS_DISCIPLINES)
DISCIPLINE_ORDER_INDEX = dict((c, idx) for idx, (c, _n) in enumerate(NCS_DISCIPLINES))
DISCIPLINE_CODE_TO_NAME = dict((c, n) for c, n in NCS_DISCIPLINES)

NCS_SHEET_TYPES = [
    ("0", "General"),
    ("1", "Plans"),
    ("2", "Elevations"),
    ("3", "Sections"),
    ("4", "Large Scale"),
    ("5", "Details"),
    ("6", "Schedules"),
    ("7", "User Defined 7"),
    ("8", "User Defined 8"),
    ("9", "3D Views"),
]

SHEET_TYPE_OPTIONS = [u"{} - {}".format(c, n) for c, n in NCS_SHEET_TYPES]
SHEET_TYPE_CODE_TO_OPTION = dict((c, u"{} - {}".format(c, n)) for c, n in NCS_SHEET_TYPES)
SHEET_TYPE_OPTION_TO_CODE = dict((u"{} - {}".format(c, n), c) for c, n in NCS_SHEET_TYPES)

NUMBER_FORMAT_OPTIONS = [
    u"NCS (A-101 / AD101)",
    u"Compact (A101 / AD101)",
    u"Type-Dash (A1-01)",
    u"Hyphen All (A-101 / AD-101)",
]

NAME_ORDER_OPTIONS = [
    u"Modifier - Level",
    u"Level - Modifier",
    u"Primary View Title",
    u"Keep Current Name",
]

CASE_MODE_OPTIONS = [
    u"UPPER",
    u"Title",
    u"Keep",
]

VIEW_SYNC_OPTIONS = [
    u"Title on Sheet (Single-View)",
    u"Title + Unique Browser Name",
    u"Unique Browser Name Only",
    u"Don't Rename Views",
]

SHARED_VIEW_TYPES = set(["Legend", "Schedule", "PanelSchedule", "ColumnSchedule"])

ILLEGAL_REVIT_CHARS_RE = re.compile(r'[\\:\{\}\[\]\|;\<\>\?\~]')

_NON_LEVEL_SCOPED_KEYWORDS = (
    "site", "grading", "utility", "landscape", "planting",
    "irrigation", "paving", "key plan", "overall", "roof",
    "foundation", "footing", "survey"
)

_PRESERVE_ACRONYMS = set([
    "RCP", "HVAC", "ADA", "TAS", "BIM", "3D", "MEP",
    "NW", "NE", "SW", "SE", "CCTV", "IT", "AV", "ID", "AOR"
])

_ABBREV_EXPANSIONS = {
    "flr": "floor",
    "rcp": "reflected ceiling plan",
    "clg": "ceiling",
    "ceil": "ceiling",
    "demo": "demolition",
    "dim": "dimension",
    "elev": "elevation",
    "elevs": "elevations",
    "sect": "section",
    "sects": "sections",
    "dtl": "detail",
    "dtls": "details",
    "sched": "schedule",
    "scheds": "schedules",
    "enl": "enlarged",
    "fnd": "foundation",
    "fdn": "foundation",
    "int": "interior",
    "ext": "exterior",
    "bldg": "building",
    "gen": "general",
    "lvl": "level",
    "1st": "level 1",
    "2nd": "level 2",
    "3rd": "level 3",
    "4th": "level 4",
    "5th": "level 5",
    "6th": "level 6",
    "l1": "level 1",
    "l2": "level 2",
    "l3": "level 3",
    "l4": "level 4",
    "l5": "level 5",
    "l6": "level 6",
    "bsmt": "basement",
    "mezz": "mezzanine",
    "pkg": "parking",
    "struct": "structural",
    "arch": "architectural",
    "mech": "mechanical",
    "elec": "electrical",
    "plmg": "plumbing",
    "plumb": "plumbing",
    "furn": "furniture",
    "fin": "finish",
    "part": "partition",
    "equip": "equipment",
    "diag": "diagram",
    "ref": "reference",
    "coord": "coordination",
    "rr": "restroom",
    "wc": "restroom",
    "kitch": "kitchen",
    "std": "standard",
    "typ": "typical",
    "misc": "miscellaneous",
    "exist": "existing",
    "ex": "existing",
}

_DISC_NAME_TO_CODES = {
    "Architectural": ["A", "AD", "AF", "AG", "AI", "RA"],
    "Structural": ["S", "RS"],
    "Mechanical": ["M", "MH", "MP", "RM"],
    "Electrical": ["E", "EL", "EP"],
    "Plumbing": ["P", "RP"],
    "Fire Protection": ["F", "FA"],
    "Cover Sheet": ["CS"],
    "General": ["G"],
    "Civil": ["C"],
    "Landscape": ["L"],
    "Interiors": ["I"],
}

_PARENT_DISC_MAP = {
    "AD": "A",
    "AF": "A",
    "AG": "A",
    "AI": "A",
    "RA": "A",
    "RS": "S",
    "MH": "M",
    "MP": "M",
    "RM": "M",
    "EL": "E",
    "EP": "E",
    "RP": "P",
    "FA": "F",
}

_DEFAULT_MODIFIERS_BY_TYPE = {
    "0": ["Cover Sheet", "Drawing Index", "General Notes", "Code Analysis", "Symbols & Abbreviations"],
    "1": ["Floor Plan", "Reflected Ceiling Plan", "Roof Plan", "Site Plan", "Demolition Plan"],
    "2": ["Exterior Elevations", "Interior Elevations", "Elevations"],
    "3": ["Building Sections", "Wall Sections", "Stair Sections", "Sections"],
    "4": [
        "Enlarged Floor Plan", "Enlarged Ceiling Plan", "Enlarged Restroom Plan",
        "Enlarged Kitchen Plan", "Enlarged Stair Plan", "Enlarged Core Plan",
        "Enlarged Elevations", "Enlarged Sections",
    ],
    "5": ["Details", "Typical Details"],
    "6": ["Schedules", "Diagrams"],
    "7": ["Diagrams", "Isometrics"],
    "8": ["User Defined"],
    "9": ["3D Views", "Perspectives", "Renderings"],
}

_ARCH_1_PRIORITY = [
    "Floor Plan",
    "Reflected Ceiling Plan",
    "Roof Plan",
    "Dimension Plan",
    "Partition Plan",
    "Finish Plan",
    "Furniture Plan",
    "Demolition Plan",
    "Architectural Site Plan",
]

_ARCH_4_SEED = [
    "Enlarged Floor Plan",
    "Enlarged Ceiling Plan",
    "Enlarged Restroom Plan",
    "Enlarged Kitchen Plan",
    "Enlarged Stair Plan",
    "Enlarged Core Plan",
    "Enlarged Elevations",
    "Enlarged Sections",
]

_NON_DISCIPLINE_PREFIXES = set(["SHEET", "SHT", "SK", "TEMP", "ZZ"])

_WORD_PREFIX_TO_DISCIPLINE = {
    "ARCH": "A",
    "ARCHITECTURAL": "A",
    "DEMO": "AD",
    "DEMOLITION": "AD",
    "STRUCT": "S",
    "STRUCTURAL": "S",
    "MECH": "M",
    "MECHANICAL": "M",
    "HVAC": "M",
    "ELEC": "E",
    "ELECTRICAL": "E",
    "PLUMB": "P",
    "PLBG": "P",
    "PLMG": "P",
    "PLUMBING": "P",
    "FIRE": "F",
    "FP": "F",
    "CIVIL": "C",
    "CIV": "C",
    "LAND": "L",
    "LANDSCAPE": "L",
    "INT": "I",
    "INTERIOR": "I",
    "INTERIORS": "I",
    "GEN": "G",
    "GENERAL": "G",
    "ADMIN": "G",
    "INFO": "G",
    "MISC": "G",
    "PROJ": "G",
    "COVER": "CS",
    "TITLE": "CS",
    "SURV": "V",
    "SURVEY": "V",
    "TELE": "T",
    "COMM": "T",
    "TECH": "T",
}


# ---------------------------------------------------------------------------
# Catalog Loader
# ---------------------------------------------------------------------------

def _dedupe_preserve_order(items):
    seen = set()
    out = []
    for item in items:
        if not item:
            continue
        key = item.strip().lower()
        if key not in seen:
            seen.add(key)
            out.append(item.strip())
    return out


def _build_modifier_catalog():
    catalog = {}
    class_dict = getattr(classification, "CLASSIFICATION_DICT", {}) or {}

    for json_disc, codes in _DISC_NAME_TO_CODES.items():
        groups = class_dict.get(json_disc, {})
        if not groups:
            continue
        primary_code = codes[0]
        by_type = {}
        enlarged_entries = []

        for _grp_name, entries in groups.items():
            for entry in entries:
                if not entry or len(entry) < 2:
                    continue
                mod_name = entry[0]
                t_code = str(entry[1]).strip()
                if not mod_name:
                    continue
                if mod_name.lower().startswith("enlarged"):
                    enlarged_entries.append(mod_name)
                if t_code not in by_type:
                    by_type[t_code] = []
                by_type[t_code].append(mod_name)

        if enlarged_entries:
            existing_4 = by_type.get("4", [])
            by_type["4"] = _dedupe_preserve_order(existing_4 + enlarged_entries)

        for code in codes:
            for t_code, mod_list in by_type.items():
                catalog[(code, t_code)] = _dedupe_preserve_order(mod_list)

    # Ensure ("A", "1") prioritizes Floor Plan and key architectural plan modifiers
    a1_existing = catalog.get(("A", "1"), [])
    catalog[("A", "1")] = _dedupe_preserve_order(_ARCH_1_PRIORITY + a1_existing)

    # Ensure ("A", "4") contains full enlarged suite + any Enlarged entries from JSON
    a4_existing = catalog.get(("A", "4"), [])
    catalog[("A", "4")] = _dedupe_preserve_order(_ARCH_4_SEED + a4_existing)

    # Propagate A1 / A4 refinements to Architectural sub-disciplines
    for sub in ("AD", "AF", "AG", "AI", "RA"):
        catalog[(sub, "1")] = list(catalog[("A", "1")])
        catalog[(sub, "4")] = list(catalog[("A", "4")])

    return catalog


_MODIFIER_CATALOG = _build_modifier_catalog()


def get_modifiers_for(disc_code, sheet_type):
    """Return deduplicated list of modifier strings for (disc_code, sheet_type)."""
    d_code = (disc_code or "A").strip().upper()
    s_type = str(sheet_type if sheet_type is not None else "1").strip()

    mods = list(_MODIFIER_CATALOG.get((d_code, s_type), []))
    if not mods and d_code in _PARENT_DISC_MAP:
        mods = list(_MODIFIER_CATALOG.get((_PARENT_DISC_MAP[d_code], s_type), []))

    if not mods:
        disc_name = DISCIPLINE_CODE_TO_NAME.get(d_code, "")
        defaults = list(_DEFAULT_MODIFIERS_BY_TYPE.get(s_type, ["General"]))
        if disc_name and d_code not in ("A", "G", "CS"):
            if s_type == "0":
                defaults = [u"{} Notes".format(disc_name)] + defaults
            elif s_type == "1":
                defaults = [u"{} Plan".format(disc_name)] + defaults
            elif s_type == "2":
                defaults = [u"{} Elevations".format(disc_name)] + defaults
            elif s_type == "3":
                defaults = [u"{} Sections".format(disc_name)] + defaults
            elif s_type == "4":
                defaults = [u"Enlarged {} Plan".format(disc_name)] + defaults
            elif s_type == "5":
                defaults = [u"{} Details".format(disc_name)] + defaults
            elif s_type == "6":
                defaults = [u"{} Schedules".format(disc_name)] + defaults
        mods = defaults

    return _dedupe_preserve_order(mods)


# ---------------------------------------------------------------------------
# Internal Helpers (Duck-Typed View / Sheet Access)
# ---------------------------------------------------------------------------

def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def _vget(obj, keys, default=None):
    if isinstance(obj, dict):
        for k in keys:
            if k in obj and obj[k] is not None:
                return obj[k]
        return default
    for k in keys:
        if hasattr(obj, k):
            val = getattr(obj, k)
            if val is not None:
                return val
    return default


def _vset(obj, key, value):
    if isinstance(obj, dict):
        obj[key] = value
    else:
        setattr(obj, key, value)


def _is_view_shared(view_obj):
    if view_obj is None:
        return False
    flag = _vget(view_obj, ("is_shared", "IsSharedView"), None)
    if flag is not None:
        return bool(flag)
    vtype = _to_str(_vget(view_obj, ("view_type", "ViewType"), ""))
    return vtype in SHARED_VIEW_TYPES


# ---------------------------------------------------------------------------
# Deterministic Parsing, Detection & Normalization
# ---------------------------------------------------------------------------

def parse_sheet_number(sheet_number):
    """Parse sheet number into (prefix, type_digit, seq_int, suffix).

    Handles: A-101, AD107, CS001, A1-101, A1-01, A-101A, A-1.01, SK-1, Sheet 1.
    """
    raw = _to_str(sheet_number).strip()
    if not raw:
        return ("", "", 0, "")

    # Pattern 1: Prefix + single type digit + delimiter (- or .) + sequence + optional suffix
    # Examples: A1-01, A1-101, A-1.01, A-1-01, AD1-02B
    m = re.match(
        r'^\s*([A-Za-z]+)[-\s]?(\d)[-.](\d+)([A-Za-z]*)\s*$',
        raw
    )
    if m:
        prefix = m.group(1).upper()
        type_digit = m.group(2)
        seq_int = int(m.group(3))
        suffix = m.group(4).upper()
        return (prefix, type_digit, seq_int, suffix)

    # Pattern 2: Prefix + optional delimiter + 3+ digits + optional suffix
    # Examples: A-101, AD107, CS001, A-101A, A-101.1, A-1001
    m = re.match(
        r'^\s*([A-Za-z]+)[-\s.]?(\d{3,})([A-Za-z0-9.]*)\s*$',
        raw
    )
    if m:
        prefix = m.group(1).upper()
        digits = m.group(2)
        type_digit = digits[0]
        seq_int = int(digits[1:])
        suffix = m.group(3).upper()
        return (prefix, type_digit, seq_int, suffix)

    # Pattern 3: Prefix + optional delimiter + 1-2 digits + optional suffix
    # Examples: SK-1, Sheet 1, A-1, G01
    m = re.match(
        r'^\s*([A-Za-z]+)[-\s.]?(\d{1,2})([A-Za-z0-9.]*)\s*$',
        raw
    )
    if m:
        prefix = m.group(1).upper()
        seq_int = int(m.group(2))
        suffix = m.group(3).upper()
        return (prefix, "", seq_int, suffix)

    # Fallback: extract leading letters and first digit group
    m_let = re.match(r'^\s*([A-Za-z]+)', raw)
    prefix = m_let.group(1).upper() if m_let else ""
    m_dig = re.search(r'(\d+)', raw)
    seq_int = int(m_dig.group(1)) if m_dig else 0
    return (prefix, "", seq_int, "")


def clean_view_title(raw_name):
    """Strip backend suffixes like ' - PS - 1 - A-101' or leading prefixes like 'A-101-1 '."""
    s = _to_str(raw_name).strip()
    if not s:
        return u""

    # Strip trailing detail/sheet references like " - PS - 1 - A-101", " - 1 - A-101", " - A-101"
    s = re.sub(
        r'\s+-\s+(?:(?:PS|CS|SHT|VIEW)\s*-\s*)?(?:\d+\s*-\s*)?[A-Za-z]{1,4}[-\s.]?\d{1,4}[A-Za-z0-9.]*\s*$',
        '',
        s,
        flags=re.IGNORECASE
    )

    # Strip leading sheet-detail prefixes like "A-101-1 ", "AD107-2 - ", "A-101: "
    s = re.sub(
        r'^[A-Za-z]{1,4}[-.]?\d{1,4}[A-Za-z]?(?:-[A-Za-z0-9]+)?\s*(?:[-:|]\s*|\s+)',
        '',
        s,
        flags=re.IGNORECASE
    )

    # Clean stray wrapping delimiters
    s = re.sub(r'\s{2,}', ' ', s).strip(" -:|")
    return _to_str(s)


def get_primary_view(views_info):
    """Return first non-shared view, or first view if all shared, else None."""
    if not views_info:
        return None
    for v in views_info:
        if not _is_view_shared(v):
            return v
    return views_info[0]


def normalize_tokens(text):
    """Lowercase text and expand architectural abbreviations into normalized tokens."""
    s = _to_str(text).lower()
    if not s:
        return []
    raw_tokens = re.findall(r'[a-z0-9]+', s)
    out = []
    for tok in raw_tokens:
        expanded = _ABBREV_EXPANSIONS.get(tok, tok)
        for sub_tok in expanded.split():
            out.append(sub_tok)
    return out


def _normalize_text(text):
    return " ".join(normalize_tokens(text))


def detect_discipline(sheet_number, sheet_name, views_info):
    """Detect NCS discipline code from sheet number prefix, then classification, fallback 'A'."""
    prefix, _t, _seq, _suf = parse_sheet_number(sheet_number)
    if prefix and prefix not in _NON_DISCIPLINE_PREFIXES:
        if prefix in DISCIPLINE_ORDER_INDEX:
            return prefix
        if prefix in _WORD_PREFIX_TO_DISCIPLINE:
            return _WORD_PREFIX_TO_DISCIPLINE[prefix]

    # Fallback: classification.classify_sheet on sheet_name + primary view name/title
    pv = get_primary_view(views_info)
    pv_name = _to_str(_vget(pv, ("title", "TitleOnSheet", "OriginalTitle", "name", "ViewName", "Name"), "")) if pv else u""
    candidates = [sheet_name, pv_name]
    for cand in candidates:
        if not cand:
            continue
        try:
            res = classification.classify_sheet(sheet_number or "", cand)
            disc_name = res.get("discipline", "Unknown")
            if disc_name in _DISC_NAME_TO_CODES:
                return _DISC_NAME_TO_CODES[disc_name][0]
        except Exception:
            pass

    combined = u"{} {}".format(_to_str(sheet_name), pv_name).lower()
    if "cover" in combined or "title sheet" in combined:
        return "CS"
    for kw in (
        "project info",
        "project information",
        "general notes",
        "code analysis",
        "drawing index",
        "sheet index",
        "abbreviations",
        "symbols",
        "admin",
    ):
        if kw in combined:
            return "G"

    return "A"


def detect_sheet_type(sheet_number, sheet_name, views_info):
    """Detect NCS sheet type digit ('0'..'9') deterministically."""
    pv = get_primary_view(views_info)
    pv_type = _to_str(_vget(pv, ("view_type", "ViewType"), "")) if pv else u""
    pv_title = _to_str(_vget(pv, ("title", "TitleOnSheet", "OriginalTitle", "name", "ViewName", "Name"), "")) if pv else u""

    combined = u"{} {}".format(_to_str(sheet_name), clean_view_title(pv_title)).lower()

    # 1. Cover / General keywords -> "0"
    cover_kws = (
        "cover", "title sheet", "drawing index", "sheet index",
        "general notes", "abbreviations", "symbols", "code analysis",
        "project info", "project information"
    )
    for kw in cover_kws:
        if kw in combined:
            return "0"

    # 2. Enlarged keywords -> "4"
    enlarged_kws = ("enlarged", "callout", "partial", "sector", "quadrant")
    for kw in enlarged_kws:
        if kw in combined:
            return "4"

    # 3. Deterministic primary view ViewType
    view_type_map = {
        "FloorPlan": "1",
        "CeilingPlan": "1",
        "EngineeringPlan": "1",
        "AreaPlan": "1",
        "Elevation": "2",
        "Section": "3",
        "Detail": "5",
        "DraftingView": "5",
        "Schedule": "6",
        "PanelSchedule": "6",
        "ColumnSchedule": "6",
        "ThreeD": "9",
        "Rendering": "9",
        "Walkthrough": "9",
    }
    if pv_type in view_type_map:
        return view_type_map[pv_type]

    # 4. Fallback to parsed type_digit (0-9)
    _prefix, type_digit, _seq, _suf = parse_sheet_number(sheet_number)
    if type_digit and len(type_digit) == 1 and type_digit in "0123456789":
        return type_digit

    # 5. Keyword fallback
    if any(k in combined for k in ("schedule", "diagram", "riser", "one-line")):
        return "6"
    if any(k in combined for k in ("detail", "dtl")):
        return "5"
    if any(k in combined for k in ("section", "sect")):
        return "3"
    if any(k in combined for k in ("elevation", "elev")):
        return "2"
    if any(k in combined for k in ("3d", "perspective", "axon", "rendering")):
        return "9"
    if any(k in combined for k in ("plan", "rcp", "roof", "site", "demolition", "demo")):
        return "1"

    return "1"


def detect_level(sheet_name, views_info, ordered_levels):
    """Detect (matched_level_name, level_rank) using primary view level then name matching."""
    if not ordered_levels:
        return ("", 999)

    level_names = []
    for lvl in ordered_levels:
        if isinstance(lvl, _STR_TYPES):
            level_names.append(lvl)
        else:
            level_names.append(_to_str(_vget(lvl, ("name", "Name"), "")))

    # Build normalized lookup
    lower_to_idx = {}
    norm_to_idx = {}
    for idx, lname in enumerate(level_names):
        if not lname:
            continue
        low = lname.strip().lower()
        if low not in lower_to_idx:
            lower_to_idx[low] = idx
        norm = _normalize_text(lname)
        if norm and norm not in norm_to_idx:
            norm_to_idx[norm] = idx

    # Priority 1: Primary view level_name
    pv = get_primary_view(views_info)
    if pv is not None:
        pv_lvl = _to_str(_vget(pv, ("level_name", "LevelName"), "")).strip()
        if pv_lvl:
            pv_low = pv_lvl.lower()
            if pv_low in lower_to_idx:
                idx = lower_to_idx[pv_low]
                return (level_names[idx], idx)
            pv_norm = _normalize_text(pv_lvl)
            if pv_norm in norm_to_idx:
                idx = norm_to_idx[pv_norm]
                return (level_names[idx], idx)

    # Priority 2: Normalized sheet_name / primary view title matched against ordered_levels
    pv_title = _to_str(_vget(pv, ("title", "TitleOnSheet", "OriginalTitle", "name", "ViewName", "Name"), "")) if pv else u""
    haystack_raw = u"{} {}".format(_to_str(sheet_name), clean_view_title(pv_title)).lower()
    haystack_norm = _normalize_text(haystack_raw)

    best_idx = None
    best_score = -1

    for idx, lname in enumerate(level_names):
        if not lname:
            continue
        l_low = lname.strip().lower()
        l_norm = _normalize_text(lname)

        # Exact word-boundary match in raw text
        if l_low and re.search(r'(?:^|\b)' + re.escape(l_low) + r'(?:\b|$)', haystack_raw):
            score = 1000 + len(l_low)
            if score > best_score:
                best_score = score
                best_idx = idx

        # Exact token-boundary match in normalized text
        if l_norm and re.search(r'(?:^|\b)' + re.escape(l_norm) + r'(?:\b|$)', haystack_norm):
            score = 500 + len(l_norm)
            if score > best_score:
                best_score = score
                best_idx = idx

    if best_idx is not None:
        return (level_names[best_idx], best_idx)

    return ("", 999)


def is_level_scoped_modifier(modifier_name, sheet_type):
    """Return True for plans/enlarged sheets unless modifier is inherently non-level-scoped."""
    if str(sheet_type) not in ("1", "4"):
        return False
    low = _to_str(modifier_name).lower()
    for kw in _NON_LEVEL_SCOPED_KEYWORDS:
        if kw in low:
            return False
    return True


def _title_word(word):
    if not word:
        return word
    upper = word.upper()
    if upper in _PRESERVE_ACRONYMS:
        return upper
    if "-" in word:
        return "-".join(_title_word(part) for part in word.split("-"))
    if "/" in word:
        return "/".join(_title_word(part) for part in word.split("/"))
    return word[0].upper() + word[1:].lower()


def apply_casing(text, case_mode):
    """Apply UPPER, Title (preserving acronyms), or Keep casing."""
    s = _to_str(text)
    if not s:
        return u""
    mode = _to_str(case_mode).strip()
    low_mode = mode.lower()
    if low_mode == "keep":
        return s
    if low_mode == "upper":
        return s.upper()
    if low_mode == "title":
        tokens = s.split(" ")
        return u" ".join(_title_word(t) if t else u"" for t in tokens)
    return s


def _combine_modifier_and_level(modifier, level_name, sheet_type, order_mode):
    mod = _to_str(modifier).strip()
    lvl = _to_str(level_name).strip()
    if not lvl or not is_level_scoped_modifier(mod, sheet_type):
        return mod

    # Avoid redundant duplication (e.g. Roof Plan + Roof -> Roof Plan)
    mod_tokens = set(normalize_tokens(mod))
    lvl_tokens = set(normalize_tokens(lvl))
    if lvl_tokens and lvl_tokens.issubset(mod_tokens):
        return mod
    if lvl.lower() in mod.lower():
        return mod

    if order_mode == "Level - Modifier":
        return u"{} - {}".format(lvl, mod)
    return u"{} - {}".format(mod, lvl)


def build_name_candidates(disc_code, sheet_type, level_name, current_name, views_info, name_order, case_mode):
    """Rank modifiers and produce (best_name, candidates_list)."""
    modifiers = get_modifiers_for(disc_code, sheet_type)
    pv = get_primary_view(views_info)
    pv_type = _to_str(_vget(pv, ("view_type", "ViewType"), "")) if pv else u""
    pv_raw_title = _to_str(_vget(pv, ("title", "TitleOnSheet", "OriginalTitle", "name", "ViewName", "Name"), "")) if pv else u""
    pv_title = clean_view_title(pv_raw_title)
    cur_clean = clean_view_title(current_name) or _to_str(current_name).strip()

    cur_tokens = set(normalize_tokens(cur_clean))
    pv_tokens = set(normalize_tokens(pv_title))
    combined_tokens = cur_tokens | pv_tokens
    cur_norm = _normalize_text(cur_clean)
    pv_norm = _normalize_text(pv_title)
    lvl_low = _to_str(level_name).strip().lower()

    scored = []
    for idx, mod in enumerate(modifiers):
        score = 0.0
        mod_tokens = set(normalize_tokens(mod))
        mod_norm = _normalize_text(mod)
        mod_low = mod.lower()

        # Token overlap with current name and primary view title
        if mod_norm and (mod_norm == cur_norm or mod_norm == pv_norm):
            score += 100.0
        elif mod_norm and (mod_norm in cur_norm or mod_norm in pv_norm):
            score += 55.0

        overlap_cur = len(mod_tokens & cur_tokens)
        overlap_pv = len(mod_tokens & pv_tokens)
        score += overlap_cur * 18.0 + overlap_pv * 14.0

        # ViewType semantic boosts
        if pv_type == "CeilingPlan":
            if "ceiling" in mod_low or "rcp" in mod_low:
                score += 45.0
            elif "floor plan" in mod_low:
                score -= 15.0
        elif pv_type == "FloorPlan":
            if "roof" in lvl_low and "roof" in mod_low:
                score += 45.0
            elif mod_low == "floor plan":
                score += 25.0
            elif "ceiling" in mod_low and "ceiling" not in combined_tokens:
                score -= 20.0
        elif pv_type == "AreaPlan":
            if any(k in mod_low for k in ("area", "occupancy", "life safety", "egress")):
                score += 30.0
        elif pv_type == "Elevation":
            if "interior" in combined_tokens and "interior" in mod_low:
                score += 30.0
            elif "exterior" in mod_low:
                score += 20.0
        elif pv_type == "Section":
            if "building" in mod_low:
                score += 15.0

        # Preserve catalog priority tie-breaker
        score -= idx * 0.05
        scored.append((score, idx, mod))

    scored.sort(key=lambda item: (-item[0], item[1]))
    ranked_mods = [item[2] for item in scored]
    top_mod = ranked_mods[0] if ranked_mods else u"Floor Plan"

    selected_order = _to_str(name_order).strip()
    if selected_order not in NAME_ORDER_OPTIONS:
        selected_order = NAME_ORDER_OPTIONS[0]

    primary_order = "Level - Modifier" if selected_order == "Level - Modifier" else "Modifier - Level"
    opposite_order = "Modifier - Level" if primary_order == "Level - Modifier" else "Level - Modifier"

    raw_candidates = []

    top_primary = _combine_modifier_and_level(top_mod, level_name, sheet_type, primary_order)
    top_opposite = _combine_modifier_and_level(top_mod, level_name, sheet_type, opposite_order)

    if selected_order == "Primary View Title":
        best_raw = pv_title or cur_clean or top_primary
    elif selected_order == "Keep Current Name":
        best_raw = _to_str(current_name).strip() or pv_title or top_primary
    else:
        best_raw = top_primary

    raw_candidates.append(best_raw)
    raw_candidates.append(top_primary)
    raw_candidates.append(top_opposite)

    for mod in ranked_mods[1:6]:
        raw_candidates.append(_combine_modifier_and_level(mod, level_name, sheet_type, primary_order))

    if pv_title:
        raw_candidates.append(pv_title)
    if _to_str(current_name).strip():
        raw_candidates.append(_to_str(current_name).strip())

    # Apply casing (preserving Keep Current Name raw when case_mode is Keep)
    cased_candidates = []
    seen = set()
    for idx, cand in enumerate(raw_candidates):
        if not cand:
            continue
        if idx == 0 and selected_order == "Keep Current Name" and _to_str(case_mode).strip().lower() == "keep":
            formatted = cand
        else:
            formatted = apply_casing(cand, case_mode)
        if not formatted:
            continue
        if formatted not in seen:
            seen.add(formatted)
            cased_candidates.append(formatted)

    best_name = cased_candidates[0] if cased_candidates else apply_casing(top_mod, case_mode)
    return (best_name, cased_candidates)


# ---------------------------------------------------------------------------
# Formatting & Sequencing
# ---------------------------------------------------------------------------

def _resolve_number_format(number_format):
    s = _to_str(number_format).strip().lower()
    if "compact" in s:
        return "Compact"
    if "type-dash" in s or "typedash" in s:
        return "TypeDash"
    if "hyphen" in s:
        return "HyphenAll"
    return "NCS"


def format_sheet_number(disc_code, sheet_type, seq_int, suffix="", number_format=u"NCS (A-101 / AD101)"):
    """Format a sheet number according to NCS, Compact, Type-Dash, or Hyphen All rules."""
    d_code = _to_str(disc_code or "A").strip().upper()
    s_type = _to_str(sheet_type if sheet_type is not None else "1").strip()
    if not s_type:
        s_type = "1"
    s_int = int(seq_int) if seq_int is not None else 1
    if s_int < 0:
        s_int = 1
    suf = _to_str(suffix or "").strip().upper()
    fmt = _resolve_number_format(number_format)

    if fmt == "Compact":
        return u"{}{}{:02d}{}".format(d_code, s_type, s_int, suf)
    if fmt == "TypeDash":
        return u"{}{}-{:02d}{}".format(d_code, s_type, s_int, suf)
    if fmt == "HyphenAll":
        return u"{}-{}{:02d}{}".format(d_code, s_type, s_int, suf)
    # Default: NCS
    if len(d_code) == 1:
        return u"{}-{}{:02d}{}".format(d_code, s_type, s_int, suf)
    return u"{}{}{:02d}{}".format(d_code, s_type, s_int, suf)


def _modifier_rank_for_sheet(item, disc_code, sheet_type):
    mods = get_modifiers_for(disc_code, sheet_type)
    target = _to_str(_vget(item, ("ProposedName", "OriginalName", "sheet_name"), ""))
    target_norm = _normalize_text(target)
    target_tokens = set(normalize_tokens(target))
    if not target_norm:
        return 999

    best_idx = 999
    best_len = -1
    for idx, mod in enumerate(mods):
        m_norm = _normalize_text(mod)
        if not m_norm:
            continue
        if target_norm == m_norm or target_norm.startswith(m_norm):
            return idx
        m_tokens = set(normalize_tokens(mod))
        if m_tokens and m_tokens.issubset(target_tokens) and len(m_norm) > best_len:
            best_len = len(m_norm)
            best_idx = idx
    return best_idx


def resequence_sheets(sheet_items, number_format, auto_sequence=True):
    """Group by (SheetCollection, DisciplineCode, SheetTypeCode) and assign sequential numbers."""
    if not sheet_items:
        return

    groups = {}
    for item in sheet_items:
        coll = _to_str(_vget(item, ("SheetCollection", "sheet_collection"), "Default")) or u"Default"
        disc = _to_str(_vget(item, ("DisciplineCode", "discipline_code"), "A")).strip().upper() or "A"
        stype = _to_str(_vget(item, ("SheetTypeCode", "sheet_type_code"), "1")).strip() or "1"
        key = (coll, disc, stype)
        if key not in groups:
            groups[key] = []
        groups[key].append(item)

    for (coll, disc, stype), items in groups.items():
        reserved = set()
        unlocked = []

        for item in items:
            is_checked = _vget(item, ("IsChecked",), True)
            is_manual = bool(_vget(item, ("IsNumberManual",), False))
            orig_num = _to_str(_vget(item, ("OriginalNumber", "sheet_number"), "")).strip()
            prop_num = _to_str(_vget(item, ("ProposedNumber",), orig_num)).strip()

            if not is_checked:
                if orig_num:
                    reserved.add(orig_num.lower())
                continue

            if is_manual:
                locked_num = prop_num or orig_num
                if locked_num:
                    reserved.add(locked_num.lower())
                continue

            unlocked.append(item)

        if not auto_sequence:
            for item in unlocked:
                orig_num = _to_str(_vget(item, ("OriginalNumber", "sheet_number"), "")).strip()
                _p, _t, orig_seq, orig_suf = parse_sheet_number(orig_num)
                enl_suf = _to_str(_vget(item, ("EnlargementSuffix",), "")).strip().upper() or orig_suf
                seq_val = orig_seq if orig_seq > 0 else 1
                formatted = format_sheet_number(disc, stype, seq_val, enl_suf, number_format)
                _vset(item, "ProposedNumber", formatted)
            continue

        def _sort_key(it):
            mod_rank = _modifier_rank_for_sheet(it, disc, stype)
            lvl_rank = _vget(it, ("LevelRank",), 999)
            if lvl_rank is None:
                lvl_rank = 999
            orig_num = _to_str(_vget(it, ("OriginalNumber", "sheet_number"), ""))
            _p, _t, orig_seq, orig_suf = parse_sheet_number(orig_num)
            enl_suf = _to_str(_vget(it, ("EnlargementSuffix",), "")).strip().upper() or orig_suf
            eid = _vget(it, ("ElementIdInt", "sheet_id_int"), 0) or 0
            return (mod_rank, int(lvl_rank), orig_seq, enl_suf, int(eid))

        unlocked.sort(key=_sort_key)

        next_seq = 1
        last_overall_level = None
        last_overall_seq = None

        for item in unlocked:
            lvl_rank = _vget(item, ("LevelRank",), 999)
            if lvl_rank is None:
                lvl_rank = 999
            enl_suf = _to_str(_vget(item, ("EnlargementSuffix",), "")).strip().upper()

            if stype == "1" and enl_suf and last_overall_level is not None and lvl_rank == last_overall_level:
                candidate = format_sheet_number(disc, stype, last_overall_seq, enl_suf, number_format)
                if candidate.lower() not in reserved:
                    reserved.add(candidate.lower())
                    _vset(item, "ProposedNumber", candidate)
                    continue

            while True:
                candidate = format_sheet_number(disc, stype, next_seq, enl_suf, number_format)
                if candidate.lower() not in reserved:
                    reserved.add(candidate.lower())
                    _vset(item, "ProposedNumber", candidate)
                    if stype == "1" and not enl_suf:
                        last_overall_level = lvl_rank
                        last_overall_seq = next_seq
                    elif stype == "1" and enl_suf:
                        # Stand-alone enlarged sheet without preceding overall resets overall tracker
                        last_overall_level = None
                        last_overall_seq = None
                    next_seq += 1
                    break
                next_seq += 1


# ---------------------------------------------------------------------------
# View Proposals & Batch Validation
# ---------------------------------------------------------------------------

def _short_collection_prefix(collection_name):
    cleaned = re.sub(r'[^A-Za-z0-9]+', '', _to_str(collection_name))
    return cleaned[:4].upper()


def compute_view_proposals(sheet_item, view_sync_mode, case_mode, has_multi_collections=False):
    """Compute ProposedTitle and ProposedViewName for views on a sheet safely."""
    views = _vget(sheet_item, ("Views", "views"), []) or []
    if not views:
        return

    mode = _to_str(view_sync_mode).strip()
    sync_title = mode in (VIEW_SYNC_OPTIONS[0], VIEW_SYNC_OPTIONS[1])
    sync_browser = mode in (VIEW_SYNC_OPTIONS[1], VIEW_SYNC_OPTIONS[2])
    dont_rename = (mode == VIEW_SYNC_OPTIONS[3])

    non_shared_views = [v for v in views if not _is_view_shared(v)]
    is_single_non_shared = (len(non_shared_views) == 1)

    sheet_num = _to_str(_vget(sheet_item, ("ProposedNumber", "OriginalNumber"), "")).strip()
    sheet_name = _to_str(_vget(sheet_item, ("ProposedName", "OriginalName"), "")).strip()
    coll_name = _to_str(_vget(sheet_item, ("SheetCollection", "sheet_collection"), "")).strip()
    coll_prefix = _short_collection_prefix(coll_name) if (has_multi_collections and coll_name.lower() not in ("", "default", "undefined")) else ""

    used_view_names = set()

    for idx, v in enumerate(views, 1):
        shared = _is_view_shared(v)
        orig_title = _to_str(_vget(v, ("OriginalTitle", "title"), ""))
        orig_vname = _to_str(_vget(v, ("OriginalViewName", "name"), ""))
        is_title_manual = bool(_vget(v, ("IsTitleManual",), False))
        is_vname_manual = bool(_vget(v, ("IsViewNameManual",), False))

        if dont_rename:
            if not is_title_manual:
                _vset(v, "ProposedTitle", orig_title)
            if not is_vname_manual:
                _vset(v, "ProposedViewName", orig_vname)
            continue

        # 1. Title on Sheet
        if not is_title_manual:
            if sync_title and (not shared) and is_single_non_shared and sheet_name:
                _vset(v, "ProposedTitle", apply_casing(sheet_name, case_mode))
            else:
                _vset(v, "ProposedTitle", orig_title)

        # 2. Browser View Name (NEVER overwrite IsSharedView browser names)
        if shared:
            _vset(v, "ProposedViewName", orig_vname)
            continue

        if is_vname_manual:
            manual_vname = _to_str(_vget(v, ("ProposedViewName",), orig_vname))
            if manual_vname:
                used_view_names.add(manual_vname.lower())
            continue

        if sync_browser and sheet_num:
            det = _to_str(_vget(v, ("DetailNumber", "detail_number"), "")).strip() or str(idx)
            prop_title = _to_str(_vget(v, ("ProposedTitle",), "")).strip()
            raw_title = prop_title or clean_view_title(orig_title or orig_vname) or sheet_name
            cased_title = apply_casing(raw_title, case_mode)

            if coll_prefix:
                base_vname = u"{}-{}-{} {}".format(coll_prefix, sheet_num, det, cased_title).strip()
            else:
                base_vname = u"{}-{} {}".format(sheet_num, det, cased_title).strip()

            base_vname = ILLEGAL_REVIT_CHARS_RE.sub("", base_vname)
            base_vname = re.sub(r'\s{2,}', ' ', base_vname).strip()

            candidate_vname = base_vname
            dup_counter = 2
            while candidate_vname.lower() in used_view_names:
                candidate_vname = u"{} ({})".format(base_vname, dup_counter)
                dup_counter += 1
            used_view_names.add(candidate_vname.lower())
            _vset(v, "ProposedViewName", candidate_vname)
        else:
            _vset(v, "ProposedViewName", orig_vname)


def validate_batch(sheet_items, all_project_view_names):
    """Validate sheet numbers, names, and view browser names across the batch.

    Returns (has_conflicts, staged_sheets_count, staged_views_count).
    """
    project_views_lower = set(
        _to_str(n).strip().lower() for n in (all_project_view_names or []) if _to_str(n).strip()
    )

    checked_num_counts = {}
    unchecked_nums = set()
    vacated_view_names = set()
    batch_view_name_counts = {}

    for s in (sheet_items or []):
        is_checked = bool(_vget(s, ("IsChecked",), True))
        coll = _to_str(_vget(s, ("SheetCollection", "sheet_collection"), "Default")) or u"Default"
        orig_num = _to_str(_vget(s, ("OriginalNumber", "sheet_number"), "")).strip()
        prop_num = _to_str(_vget(s, ("ProposedNumber",), orig_num)).strip()

        if not is_checked:
            if orig_num:
                unchecked_nums.add((coll, orig_num.lower()))
            continue

        if prop_num:
            n_key = (coll, prop_num.lower())
            checked_num_counts[n_key] = checked_num_counts.get(n_key, 0) + 1

        views = _vget(s, ("Views", "views"), []) or []
        for v in views:
            if _is_view_shared(v):
                continue
            orig_vname = _to_str(_vget(v, ("OriginalViewName", "name"), "")).strip()
            prop_vname = _to_str(_vget(v, ("ProposedViewName",), orig_vname)).strip()
            if orig_vname and prop_vname and prop_vname.lower() != orig_vname.lower():
                vacated_view_names.add(orig_vname.lower())
            if prop_vname and prop_vname != orig_vname:
                vk = prop_vname.lower()
                batch_view_name_counts[vk] = batch_view_name_counts.get(vk, 0) + 1

    remaining_project_views = project_views_lower - vacated_view_names

    has_conflicts = False
    staged_sheets_count = 0
    staged_views_count = 0

    for s in (sheet_items or []):
        is_checked = bool(_vget(s, ("IsChecked",), True))
        coll = _to_str(_vget(s, ("SheetCollection", "sheet_collection"), "Default")) or u"Default"
        orig_num = _to_str(_vget(s, ("OriginalNumber", "sheet_number"), "")).strip()
        prop_num = _to_str(_vget(s, ("ProposedNumber",), orig_num)).strip()
        orig_name = _to_str(_vget(s, ("OriginalName", "sheet_name"), "")).strip()
        prop_name = _to_str(_vget(s, ("ProposedName",), orig_name)).strip()
        views = _vget(s, ("Views", "views"), []) or []

        if not is_checked:
            _vset(s, "StatusCode", "OK")
            _vset(s, "StatusText", "Skipped")
            _vset(s, "ValidationWarning", u"")
            _vset(s, "WarningText", u"")
            for v in views:
                _vset(v, "WarningText", u"")
            continue

        warnings = []
        if not prop_num:
            warnings.append(u"Sheet number is empty")
        elif ILLEGAL_REVIT_CHARS_RE.search(prop_num):
            warnings.append(u"Illegal Revit characters in sheet number")

        if not prop_name:
            warnings.append(u"Sheet name is empty")
        elif ILLEGAL_REVIT_CHARS_RE.search(prop_name):
            warnings.append(u"Illegal Revit characters in sheet name")

        if prop_num:
            n_key = (coll, prop_num.lower())
            if checked_num_counts.get(n_key, 0) > 1:
                warnings.append(u"Duplicate sheet number '{}' in '{}'".format(prop_num, coll))
            elif n_key in unchecked_nums:
                warnings.append(u"Collides with unchecked sheet '{}' in '{}'".format(prop_num, coll))

        sheet_changed = (prop_num != orig_num) or (prop_name != orig_name)
        any_view_changed = False

        for v in views:
            shared = _is_view_shared(v)
            orig_title = _to_str(_vget(v, ("OriginalTitle", "title"), ""))
            prop_title = _to_str(_vget(v, ("ProposedTitle",), orig_title))
            orig_vname = _to_str(_vget(v, ("OriginalViewName", "name"), "")).strip()
            prop_vname = _to_str(_vget(v, ("ProposedViewName",), orig_vname)).strip()

            v_warnings = []
            title_changed = (prop_title != orig_title)
            vname_changed = (not shared) and (prop_vname != orig_vname)

            if vname_changed:
                if not prop_vname:
                    v_warnings.append(u"View name is empty")
                elif ILLEGAL_REVIT_CHARS_RE.search(prop_vname):
                    v_warnings.append(u"Illegal Revit characters in view name")
                else:
                    vk = prop_vname.lower()
                    is_case_only_self_rename = (
                        bool(orig_vname)
                        and prop_vname.lower() == orig_vname.lower()
                        and prop_vname != orig_vname
                    )
                    if batch_view_name_counts.get(vk, 0) > 1:
                        v_warnings.append(u"Duplicate staged view name '{}'".format(prop_vname))
                    elif (not is_case_only_self_rename) and (vk in remaining_project_views):
                        v_warnings.append(u"View name '{}' already exists in project".format(prop_vname))

            v_warn_str = u"; ".join(v_warnings)
            _vset(v, "WarningText", v_warn_str)
            if v_warnings:
                warnings.extend(v_warnings)

            if title_changed or vname_changed:
                any_view_changed = True
                staged_views_count += 1

        if warnings:
            warn_text = u"; ".join(_dedupe_preserve_order(warnings))
            _vset(s, "StatusCode", "CONFLICT")
            _vset(s, "StatusText", "Conflict")
            _vset(s, "ValidationWarning", warn_text)
            _vset(s, "WarningText", warn_text)
            has_conflicts = True
        elif sheet_changed or any_view_changed:
            _vset(s, "StatusCode", "CHANGED")
            _vset(s, "StatusText", "Staged")
            _vset(s, "ValidationWarning", u"")
            _vset(s, "WarningText", u"")
            if sheet_changed:
                staged_sheets_count += 1
        else:
            _vset(s, "StatusCode", "OK")
            _vset(s, "StatusText", "Aligned")
            _vset(s, "ValidationWarning", u"")
            _vset(s, "WarningText", u"")

    return (has_conflicts, staged_sheets_count, staged_views_count)
