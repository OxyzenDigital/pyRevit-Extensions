# -*- coding: utf-8 -*-
"""Your own families as the ODI standard: which vendor family stands in for which ODI item, and how it fits.

_Resources/Standards/standards.json holds one record per ODI family ("slot"); the prepared .rfa files are beside it, so
every project gets them. apply() puts their real sizes into the catalog: the layout is planned for the product you use,
not for the ODI default. prepare.py makes the records. (Pure Python; inches.)

Record: family, type, file; mount 'level' (stands on the floor / level), 'wall' (face-based on the wall) or 'host' (hosted
by a wall); turn (degrees to turn it so its back is to the wall); w, d, h (across, out from the wall, tall); bottom (AFF
when mounted); face (height of the rim / seat AFF, fixtures only)."""

import io
import json
import os

from adarestroom import catalog as C
from adarestroom import layout as L
from adarestroom import sprites as SP

FOLDER, FILE = "Standards", "standards.json"
CEILING = (C.EXHAUST_FAN, C.SUPPLY_GRILLE, C.OCC_SENSOR_CEILING)
TROFFER = C.Option("light", u"Ceiling light 2x2", family="ODI - LED Troffer 2x2", width=24.0, length=24.0, height=4.0)
FACE = {"wc": "seat", "lav": "rim", "urinal": "rim"}               # the height that matters, by item
FACE_LABEL = {"wc": u"Seat height", "lav": u"Rim height", "urinal": u"Rim height"}
NEAR = 3.0          # inches: modelled this close to the planned height, it stays where it is


class Slot(object):
    def __init__(self, name, key, opts, kind):
        self.name, self.key, self.opts, self.kind = name, key, opts, kind     # kind: fixture | floor | wall | bar | ceiling
        self.Label = name.replace("ODI - ", "")

    @property
    def item_keys(self):
        """Item keys of placed elements of this slot."""
        return {"grab": ("grab_side", "grab_rear"), "exhaust": ("exhaust_fan",)}.get(self.key, (self.key,))


def _slots():
    out = []
    for key, opts in (("wc", C.WATER_CLOSETS), ("lav", C.LAVATORIES), ("urinal", C.URINALS)):
        out += [Slot(o.family, key, [o], "fixture") for o in opts]
    out.append(Slot(C.FLOOR_DRAIN.family, "floor_drain", [C.FLOOR_DRAIN], "floor"))
    out.append(Slot(C.ACC["grab_side"].family, "grab", [C.ACC["grab_side"], C.ACC["grab_rear"]], "bar"))
    for key in sorted(C.ACC):
        if key not in ("grab_side", "grab_rear"):
            out.append(Slot(C.ACC[key].family, key, [C.ACC[key]], "bar" if key == "grab_vert" else "wall"))
    out += [Slot(o.family, o.Key, [o], "ceiling") for o in CEILING + (TROFFER,)]
    return out


SLOTS = _slots()
BY_NAME = dict((s.name, s) for s in SLOTS)
_ORIG = dict((id(o), dict(o.__dict__)) for s in SLOTS for o in s.opts)
_state = {"stamp": None, "data": {}}


def original(opt):
    """The ODI default of a catalog option, whatever the standard is."""
    return C.Option(**dict((("key" if k == "Key" else "label" if k == "Label" else k), v)
                           for k, v in _ORIG[id(opt)].items()))


# ---------------------------------------------------------------------------
# File
# ---------------------------------------------------------------------------
def folder(resources_dir):
    return os.path.join(resources_dir, FOLDER)


def _path(resources_dir):
    return os.path.join(folder(resources_dir), FILE)


def load(resources_dir):
    try:
        with io.open(_path(resources_dir), encoding="utf-8") as f:
            data = json.load(f)
    except (IOError, OSError, ValueError):
        return {}
    return dict((k, v) for k, v in data.items() if k in BY_NAME and isinstance(v, dict) and v.get("family"))


def save(resources_dir, data):
    d = folder(resources_dir)
    if not os.path.isdir(d):
        os.makedirs(d)
    text = json.dumps(data, indent=1, sort_keys=True, ensure_ascii=False)      # escaping fails in IronPython: see editmath.dumps
    if isinstance(text, bytes):
        text = text.decode("utf-8")
    with io.open(_path(resources_dir), "w", encoding="utf-8") as f:
        f.write(text)
    _state["stamp"] = None


def put(resources_dir, slot_name, rec):
    """Set (rec None: take away) the standard of a slot, and use it from now on."""
    data = load(resources_dir)
    data.pop(slot_name, None)
    if rec is not None:
        data[slot_name] = rec
    save(resources_dir, data)
    sync(resources_dir)


def sync(resources_dir):
    """Bring the catalog up to the file (cheap when nothing changed). True: something changed."""
    try:
        p = _path(resources_dir)
        stamp = (p, os.path.getmtime(p), os.path.getsize(p))
    except (OSError, TypeError):
        stamp = "none"
    if stamp == _state["stamp"]:
        return False
    _state["stamp"] = stamp
    apply(load(resources_dir) if stamp != "none" else {})
    return True


# ---------------------------------------------------------------------------
# Catalog
# ---------------------------------------------------------------------------
def current():
    """{slot name: record} in use."""
    return _state["data"]


def title(rec):
    return u"{0} : {1}".format(rec["family"], rec["type"])


def apply(data):
    """Put the sizes of the standards into the catalog (the others back to the ODI defaults)."""
    _state["data"] = dict(data)
    for s in SLOTS:
        rec = data.get(s.name)
        for o in s.opts:
            o.__dict__.clear()
            o.__dict__.update(_ORIG[id(o)])
            if rec is not None:
                o.__dict__.update(_sizes(s, o, rec))
    C.REVISION[0] += 1                  # searches under way finish under their old number
    L._CACHE.clear()
    L._VIEW_MAP.clear()
    SP._SPRITES.clear()


def _sizes(slot, o, rec):
    """Catalog values a record changes."""
    out = {"Label": u"{0}  (your standard)".format(title(rec))}
    w, d, h = float(rec["w"]), float(rec["d"]), float(rec["h"])
    if slot.kind == "fixture":
        out.update(width=w, depth=d)
        f = FACE[slot.key]
        if rec.get("face"):
            out[f] = float(rec["face"])
            if hasattr(o, "knee"):
                out["knee"] = o.knee + out[f] - o.rim
    elif slot.kind == "floor":
        out.update(width=w, depth=d)
    elif slot.kind == "ceiling":
        out.update(width=w, length=d)
    elif slot.kind == "wall":
        z0 = float(rec["bottom"]) if rec.get("bottom") is not None else o.z0
        out.update(width=w, z0=z0)
        if slot.key == "baby":                      # modelled folded or open
            out["proj" if d <= 8.0 else "proj_open"] = d
            if d > 8.0:
                return out
        else:
            out["proj"] = d
        out["z1"] = z0 + h
        if o.oper is not None:
            out["oper"] = min(max(o.oper + z0 - o.z0, z0), z0 + h)
    return out                                      # bar: its length is the code's, the family stretches


# ---------------------------------------------------------------------------
# Measuring a family: pts are its geometry in its own axes (x, y, z) inches from its origin
# ---------------------------------------------------------------------------
def seen(pts, mount, turn=0):
    """The points as (along the wall, out from the wall, up) for how it is mounted. 'level': its front is -Y, turned
    by `turn`; 'wall': the family's Z comes out of the wall and Y is up; 'host': Y comes out of the wall."""
    if mount == "wall":
        return [(x, z, y) for x, y, z in pts]
    if mount == "host":
        return [(x, y, z) for x, y, z in pts]
    c, s = {0: (1, 0), 90: (0, 1), 180: (-1, 0), 270: (0, -1)}[int(turn) % 360]
    return [(c * x - s * y, -(s * x + c * y), z) for x, y, z in pts]


def unseen(v, mount, turn=0):
    """The other way round from seen(), for a point or direction (along, out, up), along to the right as ODI's X: the
    family's own (x, y, z)."""
    a, b, z = v
    if mount == "wall":
        return a, z, b
    if mount == "host":
        return -a, b, z                     # its Y comes out of the wall: X runs the other way
    c, s = {0: (1, 0), 90: (0, 1), 180: (-1, 0), 270: (0, -1)}[int(turn) % 360]
    return c * a - s * b, -s * a - c * b, z


def rough_in(prims, connectors, pts, rec, host_face=None):
    """[(system, size, point, direction)] in the vendor family's own axes: the pipe connectors of the ODI family
    (families.FamSpec prims / connectors, front to -Y) where they come when the vendor family is placed (builder._fit:
    centred on its width, back on the wall, bottom at rec['bottom'])."""
    q = seen(pts, rec["mount"], rec["turn"])
    a = [p[0] for p in q]
    mid = (min(a) + max(a)) / 2.0 * (-1.0 if rec["mount"] == "host" else 1.0)
    _w, _d, _h, zmin = extents(q, rec["mount"], host_face)
    back = 0.0 if rec["mount"] == "wall" else (host_face if host_face is not None else min(p[1] for p in q))
    out = []
    for system, dia, i, n in connectors:
        p = prims[i]
        if not dia or p[0] not in ("box", "cylz"):
            continue
        if p[0] == "box":
            lo, hi = (p[1], p[3], p[5]), (p[2], p[4], p[6])
        else:
            lo, hi = (p[1] - p[3], p[2] - p[3], p[4]), (p[1] + p[3], p[2] + p[3], p[5])
        x, y, z = [(hi[k] if n[k] > 0 else lo[k]) if n[k] else (lo[k] + hi[k]) / 2.0 for k in range(3)]
        out.append((system, dia, unseen((mid + x, back - y, zmin + z - (rec["bottom"] or 0.0)), rec["mount"], rec["turn"]),
                    unseen((n[0], -n[1], n[2]), rec["mount"], rec["turn"])))
    return out


def guess_turn(pts):
    """Turn (degrees) that puts the back of a level-based family to the wall: the tallest part (tank, flush valve,
    faucet, backsplash) is at the back."""
    xs, ys, zs = [[p[i] for p in pts] for i in range(3)]
    top = max(zs) - 0.2 * (max(zs) - min(zs))
    hi = [p for p in pts if p[2] >= top]
    if not hi:
        return 0
    ex, ey = max(max(xs) - min(xs), 0.1), max(max(ys) - min(ys), 0.1)
    dx = ((min(p[0] for p in hi) + max(p[0] for p in hi)) - (min(xs) + max(xs))) / 2.0 / ex
    dy = ((min(p[1] for p in hi) + max(p[1] for p in hi)) - (min(ys) + max(ys))) / 2.0 / ey
    if max(abs(dx), abs(dy)) < 0.1:
        return 0
    if abs(dy) >= abs(dx):
        return 0 if dy > 0 else 180
    return 90 if dx > 0 else 270


def extents(q, mount, host_face=None):
    """(w, d, h, zmin) of seen() points: d from the wall face to the front."""
    a, b, z = [[p[i] for p in q] for i in range(3)]
    back = 0.0 if mount == "wall" else (host_face if host_face is not None else min(b))
    return max(a) - min(a), max(b) - back, max(z) - min(z), min(z)


def face_height(q, key):
    """Height (same zero as q) of the rim or seat: lavatory - the highest level that is most of its width; WC and
    urinal - the top of the part in front."""
    a, b, z = [[p[i] for p in q] for i in range(3)]
    if key == "lav":
        need = 0.6 * (max(a) - min(a))
        for top in sorted(set(round(v, 1) for v in z), reverse=True):
            band = [p[0] for p in q if abs(p[2] - top) <= 0.5]
            if max(band) - min(band) >= need:
                return top
        return max(z)
    cut = min(b) + (0.55 if key == "wc" else 0.75) * (max(b) - min(b))
    return max([p[2] for p in q if p[1] >= cut] or z)


def fit(slot, pts, mount, turn=0, aff=None, host_face=None):
    """Record fields of a family for a slot. aff: height of the family's origin above the floor as placed in the model
    (None: not placed). A height within NEAR of the planned one stays; else it is mounted at the planned height."""
    q = seen(pts, mount, turn)
    w, d, h, zmin = extents(q, mount, host_face)
    o = original(slot.opts[0])
    rec = dict(mount=mount, turn=int(turn), w=round(w, 2), d=round(d, 2), h=round(h, 2), bottom=None, face=None)
    if slot.kind == "fixture":
        want = getattr(o, FACE[slot.key])
        top = face_height(q, slot.key)
        at = top + (aff or 0.0)
        if slot.key == "wc" and mount == "level":
            rec.update(face=round(top - zmin, 2), bottom=0.0)               # stands on the floor
        else:
            face = at if abs(at - want) <= NEAR else want
            rec.update(face=round(face, 2), bottom=round(face - (top - zmin), 2))
    elif slot.kind == "wall":
        rec["bottom"] = o.z0
    return rec


def remarks(slot, rec, connectors=()):
    """What to look at before using it: [text]. connectors: system names of the family's connectors
    (None: it gets the ODI ones)."""
    out = []
    f = rec.get("face")
    if slot.key == "wc" and f and not C.WC_SEAT_MIN <= f <= C.WC_SEAT_MAX:
        out.append(u'Seat {0:g}" AFF: ADA 604.4 asks for 17" to 19".'.format(f))
    if slot.key == "lav" and f and f > 34.0:
        out.append(u'Rim {0:g}" AFF: ADA 606.3 allows 34" at most.'.format(f))
    if slot.key == "urinal" and f and f > 17.0:
        out.append(u'Rim {0:g}" AFF: ADA 605.2 allows 17" at most.'.format(f))
    if slot.key == "urinal" and rec["d"] < 13.5:
        out.append(u'{0:g}" deep: ADA 605.2 asks for 13-1/2" at least.'.format(rec["d"]))
    if slot.kind == "wall" and slot.key != "baby" and rec["d"] > C.PROTRUSION_MAX and (rec["bottom"] or 0.0) < 80.0 \
            and (rec["bottom"] or 0.0) + rec["h"] > 27.0:
        out.append(u'Sticks out {0:g}": ADA 307.2 allows 4" between 27" and 80" AFF (recess it, or pick another).'.format(
            rec["d"]))
    if out:
        out.append(u"A restroom with it fails at any size, unless the number above is measured wrong: correct it here.")
    o = original(slot.opts[0])
    if slot.kind == "fixture" and connectors is not None:
        have = set(connectors)
        need = [("Sanitary", u"drain"), ("DomesticColdWater", u"cold water")]
        if getattr(o, "hw", None):
            need.append(("DomesticHotWater", u"hot water"))
        gone = [t for n, t in need if n not in have]
        if gone:
            out.append(u"No {0} connector in the family: those pipes end at the wall instead of on the fixture.".format(
                u" / ".join(gone)))
    return out
