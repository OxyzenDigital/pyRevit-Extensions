# -*- coding: utf-8 -*-
"""Auto Dimension presets (decided 2026-12-11): every setting the engine uses, shown in the window in groups, and
saved by name in the project (presets_io: Extensible Storage on Project Information). Pure Python.

A preset is a dict:
    {"name": u"Office", "values": {attr: value}, "rules": {discipline: [rule keys on]}, "window": {...}}
values hold only what differs from the rule set's own defaults; applied() makes a rule set with them.
"""
import copy
from odishared import jsontext as json

from autodim import rules as R

IN, CHOICE, BOOL, TEXT, RATIO = "in", "choice", "bool", "text", "ratio"

# (group, attr, label, kind, tip, choices). attr "tb_margins_in.k" is item k of that tuple.
FIELDS = [
    ("Strings", "first_string_in", u"First string from the building", IN,
     u"Exterior finish face to the first (innermost) string, on paper", None),
    ("Strings", "string_gap_in", u"Between parallel strings", IN, u"Space between parallel strings, on paper",
     None),
    ("Strings", "min_gap_in", u"On the grid within", IN,
     u"An element closer than this to its grid (on paper) is on the grid and gets no string", None),
    ("Strings", "round_in", u"Round dimensions to", IN, u"AIA: 1/2\", never finer than 1/4\"", None),
    ("Strings", "finish_note", u"Finish face note", TEXT,
     u"The note on a string that measures to finish faces", None),
    ("Strings", "dim_type", u"Dimension type (name)", TEXT,
     u"Blank: the type picked in the window, else the project's default (structural: its STRUCT type)", None),
    ("Walls", "wall_face", u"New walls measured to", CHOICE,
     u"Construction plans: the core face (ODI default) or the finish face. Existing walls: always finish",
     [("core", u"Core face"), ("finish", u"Finish face")]),
    ("Walls", "reach_in", u"Short strings past", IN,
     u"An exterior wall more than this behind its side's outermost face gets its own short strings", None),
    ("Walls", "defer_to_enlarged", u"Leave to enlarged plans", BOOL,
     u"What an enlarged plan on a sheet shows is dimensioned there, not here", None),
    ("Grids", "grid_clear_in", u"Grid ends past the strings", IN,
     u"Grid ends reach this far past the outermost string (host grids only; linked grids are reported)", None),
    ("Grids", "bubble_in", u"Grid bubble", IN, u"Grid bubble diameter, on paper", None),
    ("Sheet", "tb_margins_in.0", u"Title block margin, left", IN, u"Inside the title block's drawing area", None),
    ("Sheet", "tb_margins_in.1", u"Title block margin, bottom", IN, u"", None),
    ("Sheet", "tb_margins_in.2", u"Title block margin, right", IN, u"A title strip goes in here", None),
    ("Sheet", "tb_margins_in.3", u"Title block margin, top", IN, u"", None),
    ("Sheet", "min_spacing_ratio", u"Squeeze strings to", RATIO,
     u"When they do not fit the title block, strings may be squeezed to this share of their spacing", None),
    ("Tags and text", "path_half_in", u"String band, half width", IN,
     u"Half the band a string's line and text take up; tags in it are moved", None),
    ("Tags and text", "path_end_in", u"Band past the string ends", IN, u"", None),
    ("Tags and text", "clear_margin_in", u"Moved tags stop clear by", IN, u"", None),
]
GROUPS = ["Strings", "Walls", "Grids", "Sheet", "Tags and text"]

# what the window keeps with a preset, besides the rule set's values
WINDOW_DEFAULTS = {"theme": "lean", "underlay": False, "others": True}


def get(rs, attr):
    if "." in attr:
        a, k = attr.split(".")
        return getattr(rs, a)[int(k)]
    return getattr(rs, attr)


def _set(rs, attr, v):
    if "." in attr:
        a, k = attr.split(".")
        t = list(getattr(rs, a))
        t[int(k)] = v
        setattr(rs, a, tuple(t))
    else:
        setattr(rs, attr, v)


def _ok(kind, v):
    if kind in (IN, RATIO):
        return isinstance(v, (int, float)) and not isinstance(v, bool) and v >= 0 and (kind != RATIO or v <= 1)
    if kind == BOOL:
        return isinstance(v, bool)
    return isinstance(v, (str, type(u"")))


def defaults(disc):
    """{attr: value} of the discipline's rule set as built."""
    rs = R.RULESETS[disc]
    return dict((f[1], get(rs, f[1])) for f in FIELDS)


def applied(rs, values):
    """A copy of the rule set with a preset's values (unknown or bad values are ignored)."""
    if not values:
        return rs
    out = copy.copy(rs)
    kinds = dict((f[1], (f[3], f[5])) for f in FIELDS)
    for attr, v in values.items():
        k = kinds.get(attr)
        if k is None or not _ok(k[0], v):
            continue
        if k[0] == CHOICE and v not in [c[0] for c in k[1]]:
            continue
        _set(out, attr, v)
    return out


def diff(disc, values):
    """Only what differs from the discipline's defaults (what a preset keeps)."""
    d = defaults(disc)
    return dict((k, v) for k, v in values.items() if k in d and d[k] != v)


class Holder(object):
    """What the window's Form edits: one attribute per field (dots become __), starting from values over the
    defaults."""

    def __init__(self, disc, values=None):
        vals = defaults(disc)
        vals.update(values or {})
        for f in FIELDS:
            setattr(self, f[1].replace(".", "__"), vals[f[1]])

    def values(self):
        return dict((f[1], getattr(self, f[1].replace(".", "__"))) for f in FIELDS)


def new_preset(name, values=None, rules=None, window=None):
    w = dict(WINDOW_DEFAULTS)
    w.update(window or {})
    return {"name": name, "values": dict(values or {}), "rules": dict(rules or {}), "window": w}


def dumps(store):
    """The project's presets {"presets": [...], "active": name} as the text kept in the project."""
    return json.dumps(store, sort_keys=True)


def loads(text):
    """The text kept in the project -> {"presets": [...], "active": name or None}; bad text gives none."""
    try:
        d = json.loads(text) if text else {}
    except Exception:
        d = {}
    ps = [p for p in d.get("presets", []) if isinstance(p, dict) and p.get("name")]
    for p in ps:
        for k, v in new_preset(p["name"]).items():
            p.setdefault(k, v)
    active = d.get("active")
    if active not in [p["name"] for p in ps]:
        active = None
    return {"presets": ps, "active": active}


def find(store, name):
    for p in store.get("presets", []):
        if p["name"] == name:
            return p
    return None


def put(store, preset):
    """Add or replace a preset by name; it becomes the active one."""
    store["presets"] = [p for p in store.get("presets", []) if p["name"] != preset["name"]] + [preset]
    store["active"] = preset["name"]
    return store


def take_out(store, name):
    store["presets"] = [p for p in store.get("presets", []) if p["name"] != name]
    if store.get("active") == name:
        store["active"] = None
    return store
