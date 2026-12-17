# -*- coding: utf-8 -*-
"""Pure-Python helpers for editing a placed restroom (no Revit imports; CPython-testable).

Row geometry is 1-D along the row axis A (feet or inches, caller's choice):
each room occupies its base-wall box [a0, a1]. When updated boxes grow, the
boxes after them shift so partitions keep their thickness.
"""

import json

SETTINGS_VERSION = 1
ROW_GAP_MAX = 24.0            # inches: boxes further apart than this are not one row
MOVE_TOL = 1.0                # inches: an item further than this from its built spot was moved by hand

# item key (= element role) -> accessory checkbox key in the dialog
ROLE_TO_ACC = {
    "grab_vert": "grab_vert", "napkin": "napkin", "seat_cover": "seat_cover", "mirror": "mirror",
    "soap": "soap", "towel": "towel", "dryer": "dryer", "hook": "hook", "baby": "baby", "switch": "switch",
    "occ_ceiling": "occ_ceiling", "gfci": "gfci", "sign": "sign", "strobe": "strobe", "emergency": "emergency",
    "supply_grille": "supply",
}


def dumps(d):
    return json.dumps(d, sort_keys=True, ensure_ascii=False)     # IronPython fails to escape é, ½, °


def loads(s):
    try:
        d = json.loads(s) if s else None
    except Exception:
        return None
    return d if isinstance(d, dict) else None


def acc_from_roles(roles):
    """Accessory keys present in a restroom, from its element roles."""
    return sorted(set(ROLE_TO_ACC[r] for r in roles if r in ROLE_TO_ACC))


def room_type_from_roles(roles):
    roles = set(roles)
    if "urinal" in roles:
        return "men"
    if "napkin" in roles:
        return "unisex"
    return None


def audit(expected, found, tol=MOVE_TOL):
    """expected / found: {role: (u, v, z)} in inches (found may lack roles).

    Returns (missing roles, [(role, distance)] moved further than tol)."""
    missing = sorted(r for r in expected if r not in found)
    moved = []
    for r, p in sorted(expected.items()):
        q = found.get(r)
        if q is None or p is None:
            continue
        d = sum((a - b) ** 2 for a, b in zip(p, q)) ** 0.5
        if d > tol:
            moved.append((r, d))
    return missing, moved


def rows(boxes, gap_max=ROW_GAP_MAX):
    """Split boxes [{'a0', 'a1', ...}] (already on one wet-wall line) into contiguous rows, sorted."""
    out, cur = [], []
    for b in sorted(boxes, key=lambda b: b["a0"]):
        if cur and b["a0"] - cur[-1]["a1"] > gap_max:
            out.append(cur)
            cur = []
        cur.append(b)
    if cur:
        out.append(cur)
    return out


def row_shifts(row, gap_max=ROW_GAP_MAX):
    """For one contiguous row of boxes with 'grow' (change of box length along A):
    sets b['shift'] (how far the box start moves) and returns shift_at(x), the move for
    a wall whose centreline sits at x (old position) next to the row.
    The first box's start stays put."""
    shift = 0.0
    edges = []                     # (old box end, cumulative shift after it)
    for b in row:
        b["shift"] = shift
        shift += b.get("grow", 0.0)
        edges.append((b["a1"], shift))
    start = row[0]["a0"] if row else 0.0
    end = row[-1]["a1"] if row else 0.0

    def shift_at(x):
        if x < start - gap_max or x > end + gap_max:
            return None             # not part of this row
        s = 0.0
        for a1, sh in edges:
            if x >= a1 - 0.01:
                s = sh
        return s
    return shift_at


def new_origin_along(a0, a1, shift, grow, mirrored):
    """New position (along A) of a room's frame origin: the box start, or the box end when the
    room is mirrored (its WC side wall is the far end)."""
    return (a1 + shift + grow) if mirrored else (a0 + shift)


# ---------------------------------------------------------------------------
# Which restroom an element belongs to, and what was changed since it was placed
# ---------------------------------------------------------------------------
TURN_TOL = 2.0                # degrees


def dist(p, q):
    return sum((a - b) ** 2 for a, b in zip(p, q)) ** 0.5


def nearest(places, at):
    """Which of several restrooms with the same ID (you copied one) an element belongs to. places: where the
    element is now in each one's frame; at: where it was placed (None: unknown). Returns the index."""
    if at is None:
        return 0
    return min(range(len(places)), key=lambda k: dist(places[k], at))


def turned(a, b):
    """Angle between two directions (degrees), 0..180."""
    return abs((a - b + 180.0) % 360.0 - 180.0)


def change(rec, at, turn, family, type_name):
    """What was done to one element since it was placed (u"" : nothing). rec: its record."""
    if not rec:
        return u""
    if rec.get("mine"):                       # kept by an earlier update as you had made it
        return rec["mine"]
    bits = []
    if rec.get("at") is not None and at is not None:
        d = dist(rec["at"], at)
        if d > MOVE_TOL:
            bits.append(u'moved {0:g}"'.format(round(d, 1)))
    if rec.get("turn") is not None and turn is not None and turned(rec["turn"], turn) > TURN_TOL:
        bits.append(u"turned")
    if rec.get("fam") and family and rec["fam"] != family:
        bits.append(u"swapped for {0}".format(family))
    elif rec.get("typ") and type_name and rec["typ"] != type_name:
        bits.append(u"type changed to {0}".format(type_name))
    return u", ".join(bits)


def deleted(built, present):
    """Roles that were placed and are gone. built: {role: ...} or a list of roles."""
    return sorted(r for r in (built or ()) if r not in present)
