# -*- coding: utf-8 -*-
"""Arranging a cooler by hand in the window (docs/UI_STANDARD.md section 4: select, step, take out, undo).

The arrangement is kept on the view model (vm.Arrangement, stored with the unit): how far each item moved from where
the tool puts it, and which items were taken out. The plan (layout.py) and the builder read it through arranged(), so
the model is built as the window shows it. Every step is tried on a new plan first: a step that breaks a rule is
refused with the reason; a shelf or unit cooler pushes its neighbours along the wall as far as they can go.

Items, by key ("<kind>:<wing>:<index>"; positions in the wing's own frame, feet):
    light:k:i      a ceiling light: along the wing and across it, over the aisle, not under a unit cooler
    shelf:k:i      a back-wall wire shelving unit: along the back wall, inside the shelving row
    camshelf:k:i   the Camshelving unit behind a display door: take out only (it stands behind its door)
    evap:k:j       a unit cooler: along the wall it hangs on, clear of the end walls and the other unit
    entry          the entry door: along its end wall, opening onto the aisle (sets Entry door place)
Pure Python (no Revit)."""

import copy

STEP_IN = 6.0                   # one arrow-key step
FINE_IN = 1.0                   # with Shift
WALL_CLEAR_FT = 0.5             # a unit cooler's end clear of an end wall
OVERLAP_FT2 = 0.01
PUSHES = 12

KIND_NAMES = {"light": u"ceiling light", "shelf": u"wire shelving unit", "camshelf": u"Camshelving unit",
              "evap": u"unit cooler", "entry": u"entry door"}


def empty():
    return {"moves": {}, "out": []}


def state(s):
    """The arrangement of view model s (a copy-safe dict)."""
    a = getattr(s, "Arrangement", None) or {}
    return {"moves": dict((k, list(v)) for k, v in (a.get("moves") or {}).items()), "out": list(a.get("out") or [])}


def ref(kind, k=None, i=None):
    return kind if kind == "entry" else u"{0}:{1}:{2}".format(kind, k, i)


def kind_of(key):
    """The kind of a plan item key ('light', 'shelf', ...), or None when the item is not one that is arranged."""
    if not key:
        return None
    head = key.split(":")[0]
    return head if head in KIND_NAMES else None


def is_changed(s):
    a = state(s)
    return bool(a["moves"] or a["out"])


def arranged(s, kind, k, pts):
    """[(key, (a, b))] of wing k's items of `kind` at their default places pts: moved as arranged, the ones taken
    out left out."""
    a = state(s)
    out = []
    for i, (x, y) in enumerate(pts):
        key = ref(kind, k, i)
        if key in a["out"]:
            continue
        dx, dy = a["moves"].get(key) or (0.0, 0.0)
        out.append((key, (x + dx, y + dy)))
    return out


def offset(s, key):
    return tuple(state(s)["moves"].get(key) or (0.0, 0.0))


def taken_out(s, key):
    return key in state(s)["out"]


# ---------------------------------------------------------------------------------------------------------------------
# Rules, on a plan made with the arrangement tried
# ---------------------------------------------------------------------------------------------------------------------
def _overlap(r, q):
    w = min(r.u1, q.u1) - max(r.u0, q.u0)
    d = min(r.v1, q.v1) - max(r.v0, q.v0)
    return w * d if w > 0 and d > 0 else 0.0


def _inside(r, q, tol=1e-6):
    return r.u0 >= q.u0 - tol and r.v0 >= q.v0 - tol and r.u1 <= q.u1 + tol and r.v1 <= q.v1 + tol


def problem(s, plan, key):
    """Why item `key` can't stand where plan has it (a sentence), or None. Also the items it pushes into: the
    (key, other key) of a same-kind overlap comes back as the second value."""
    from walkincooler import layout as LY
    it = plan.item(key)
    if it is None:
        return None, None
    kind = kind_of(key)
    w = plan.wings[it.extra.get("wing", 0)]
    r = w.rect_ab(it.rect)
    t = w.t
    inner = LY.Rect(t, t, w.length - t, w.depth - t)
    why = _rule(s, plan, it, kind, w, r)
    if why:
        return why, None
    if kind != "entry" and not _inside(r, inner):
        return u"The {0} would go through the box wall.".format(KIND_NAMES[kind]), None
    if kind in ("shelf", "evap"):
        for o in plan.items:
            if o is it or kind_of(o.key) != kind or o.extra.get("wing") != it.extra.get("wing"):
                continue
            if _overlap(r, w.rect_ab(o.rect)) > OVERLAP_FT2:
                return u"It runs into the next {0}.".format(KIND_NAMES[kind]), o.key
    return None, None


def _rule(s, plan, it, kind, w, r):
    """The kind's own rule broken where it stands (a sentence), or None."""
    from walkincooler import layout as LY
    t = w.t
    if kind == "light":
        for o in plan.items:
            if o.kind == "evap" and o.extra.get("wing") == it.extra.get("wing") and \
                    _overlap(r, w.rect_ab(o.rect)) > OVERLAP_FT2:
                return u"A ceiling light can't hang under the unit cooler."
        if s.AddDoorShelving or s.AddBackShelving:
            b0, b1 = LY.aisle_band(w, s)
            cy = 0.5 * (r.v0 + r.v1)
            if not (b0 - 1e-6 <= cy <= b1 + 1e-6):
                return u"Keep the ceiling lights over the aisle: over the shelving they light the shelf tops, not " \
                       u"the product."
    elif kind == "shelf":
        r0, r1 = LY.back_row(w, s)
        if r.u0 < r0 - 1e-6 or r.u1 > r1 + 1e-6:
            return u"The shelving row ends there: the corner and the entry door keep their space."
    elif kind == "evap":
        side = it.extra.get("wall")
        if side == "Back" and (r.u0 < t + WALL_CLEAR_FT - 1e-6 or r.u1 > w.length - t - WALL_CLEAR_FT + 1e-6):
            return u"A unit cooler needs 6 in clear of the end walls for service."
        if side in ("Left", "Right") and (r.v0 < t + WALL_CLEAR_FT - 1e-6 or r.v1 > w.depth - t - WALL_CLEAR_FT + 1e-6):
            return u"A unit cooler needs 6 in clear of the front and back walls for service."
    elif kind == "entry":
        b0, b1 = LY.aisle_band(w, s)
        cy = 0.5 * (r.v0 + r.v1)
        if not (b0 - 1e-6 <= cy <= b1 + 1e-6) or r.v0 < t + 1.0 - 1e-6 or r.v1 > w.depth - t - 1.0 + 1e-6:
            return u"The entry door has to open onto the aisle, not into the shelving."
    return None


# ---------------------------------------------------------------------------------------------------------------------
# Edits: each gives back (new arrangement, None) or (None, why not)
# ---------------------------------------------------------------------------------------------------------------------
class _Try(object):
    """Set an arrangement on s for a moment (and the entry door place)."""

    def __init__(self, s, arr, entry_at=None):
        self.s, self.arr, self.entry_at = s, arr, entry_at

    def __enter__(self):
        self.was = getattr(self.s, "Arrangement", None), getattr(self.s, "EntryAt", None)
        self.s.Arrangement = self.arr
        if self.entry_at is not None:
            self.s.EntryAt = self.entry_at
        return self

    def __exit__(self, *exc):
        self.s.Arrangement = self.was[0]
        if self.entry_at is not None:
            self.s.EntryAt = self.was[1]
        return False


def _along(plan, key):
    """(dx, dy) of one step 'right' for the item: along the wall it stands on (a unit cooler on an end wall moves along
    that wall)."""
    it = plan.item(key)
    if it is not None and kind_of(key) == "evap" and it.extra.get("wall") in ("Left", "Right"):
        return (0.0, 1.0)
    return (1.0, 0.0)


def step(s, plan_fn, key, along=0.0, across=0.0):
    """Item `key` moved along its wall (and, a light, across the wing) by the given feet. plan_fn(s) -> layout.Plan.
    Returns (arrangement, entry place or None, note) or (None, None, why not)."""
    kind = kind_of(key)
    if kind is None:
        return None, None, u"That item stays where the design puts it."
    plan = plan_fn(s)
    if plan is None or plan.item(key) is None:
        return None, None, u"Select an item in the plan first."
    if kind == "camshelf":
        return None, None, u"A Camshelving unit stands behind its door: it moves with the doors (Doors shift)."
    if kind == "entry":
        it = plan.item(key)
        w = plan.wings[it.extra.get("wing", 0)]
        b = w.entry_b + along
        at = {"from": "front", "along": round(b * 12.0, 2), "back": None}
        with _Try(s, getattr(s, "Arrangement", None), at):
            why, _o = problem(s, plan_fn(s), key)
        if why:
            return None, None, why
        return state(s), at, None
    if kind != "light":
        across = 0.0
    ax = _along(plan, key)
    d = (ax[0] * along, ax[1] * along + across)
    arr = state(s)
    m = arr["moves"].setdefault(key, [0.0, 0.0])
    m[0], m[1] = m[0] + d[0], m[1] + d[1]
    pushed = []
    for _ in range(PUSHES):
        with _Try(s, arr):
            p = plan_fn(s)
            why, other = problem(s, p, key)
            if why is None:
                for k2 in pushed:
                    why, other = problem(s, p, k2)
                    if why:
                        break
        if why is None:
            note = u"Moved; the next {0} moved along with it.".format(KIND_NAMES[kind]) if pushed else None
            return arr, None, note
        if other is None or other in pushed + [key]:
            return None, None, why
        o = arr["moves"].setdefault(other, [0.0, 0.0])          # the neighbour gives way, the same way
        o[0], o[1] = o[0] + d[0], o[1] + d[1]
        pushed.append(other)
    return None, None, u"No room along that wall."


def take_out(s, plan_fn, key):
    """(arrangement, None, note) with `key` taken out, or (None, None, why not)."""
    kind = kind_of(key)
    if kind == "evap":
        return None, None, u"The unit coolers are sized to the load: change Max unit coolers or the box instead."
    if kind == "entry":
        return None, None, u"The cooler needs its entry door."
    if kind is None:
        return None, None, u"That item stays where the design puts it."
    arr = state(s)
    if key not in arr["out"]:
        arr["out"].append(key)
    arr["moves"].pop(key, None)
    note = u"Taken out. The light level on Checks counts the lights left." if kind == "light" else u"Taken out."
    return arr, None, note


def arrange_for_me():
    """A new arrangement: everything where the tool puts it (and the entry door at its own place)."""
    return empty(), {"from": "auto", "along": None, "back": None}


def summary(s):
    """A line for the window: how much was arranged by hand."""
    a = state(s)
    if not a["moves"] and not a["out"]:
        return u""
    parts = []
    if a["moves"]:
        parts.append(u"{0} moved".format(len(a["moves"])))
    if a["out"]:
        parts.append(u"{0} taken out".format(len(a["out"])))
    return u"Arranged by hand: " + u", ".join(parts) + u"."


def copy_state(s):
    return copy.deepcopy(state(s))
