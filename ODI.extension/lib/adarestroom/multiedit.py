# -*- coding: utf-8 -*-
"""Arranging a multi-stall room by hand (docs/UI_STANDARD.md section 4: select, step, take out, undo). Every edit
takes a state (multistall.start_state) and gives back a new one with only what was asked changed: nothing is
re-planned. When an edit leaves something in the way, fixes() works out the smallest moves that clear it - each a
suggestion the window shows as a button - and make_room() takes them all. Pure Python, inches.

What moves how:
    stallN        along the back wall (its WC, partitions, door and grab bars with it)
    urinalN       along the back wall
    lavN          along its wall, or to another wall
    door          the entry door: along its wall, to another wall, hinge end, swing
Take out: a lavatory, a urinal, a stall that is not the accessible one. Add: a lavatory, a urinal, a stall."""

import copy

from adarestroom import multistall as M
from adarestroom import rules as R

WALLS = ("back", "front", "left", "right")
STEP = 6.0                   # one arrow-key step, inches
MAX_PUSH = 144.0             # a fix moves something at most this far


def kind_of(key):
    """'stall' | 'urinal' | 'lav' | 'door' | None for the key of something in the plan (a stall's parts give
    'stall')."""
    o = M.owner(key or "")
    if o is None:
        return None
    for k in ("stall", "urinal", "lav"):
        if o.startswith(k):
            return k
    return o if o in ("door", "baby") else None


def _find(state, key):
    o = M.owner(key)
    k = kind_of(key)
    if k in ("door", "baby"):
        return state.get(k)
    lst = {"stall": "stalls", "urinal": "urinals", "lav": "lavs"}.get(k)
    for x in state.get(lst, ()) if lst else ():
        if x["key"] == o:
            return x
    return None


def wall_of(state, key):
    """The wall `key` moves along."""
    k = kind_of(key)
    if k in ("stall", "urinal"):
        return "back"
    x = _find(state, key)
    return x["wall"] if x is not None else None


def position(state, key):
    """Where it is along its wall (a stall: its left edge; the others: their centreline)."""
    x = _find(state, key)
    if x is None:
        return None
    k = kind_of(key)
    return x["u0"] if k == "stall" else (x["u"] if k == "urinal" else x["along"])


def _width(state, key):
    """How much of its wall it takes (for keeping it inside the room)."""
    k = kind_of(key)
    x = _find(state, key)
    if k == "stall":
        return x["w"]
    if k == "door":
        return x["leaf"]
    from adarestroom import catalog as C
    if k == "baby":
        return C.ACC["baby"].width
    if k == "urinal":
        return C.by_key(C.URINALS, state.get("urinal"), C.URINALS[0]).width
    return C.by_key(C.LAVATORIES, state.get("lav"), C.LAVATORIES[0]).width


def _clamp(state, key, at):
    """Keep it inside its wall's length."""
    w = _width(state, key)
    L_ = M.wall_len(wall_of(state, key), state["W"], state["D"])
    if kind_of(key) == "stall":
        return max(0.0, min(at, L_ - w))
    return max(w / 2.0, min(at, L_ - w / 2.0))


def move_to(state, key, at):
    """`key` set at `at` along its wall (clamped to the wall). Returns a new state."""
    st = copy.deepcopy(state)
    x = _find(st, key)
    if x is None:
        return st
    at = _clamp(st, key, float(at))
    k = kind_of(key)
    if k == "stall":
        x["u0"] = at
    elif k == "urinal":
        x["u"] = at
    else:
        x["along"] = at
    return st


def move(state, key, d):
    """`key` moved d inches along its wall."""
    p = position(state, key)
    return copy.deepcopy(state) if p is None else move_to(state, key, p + d)


def to_wall(state, key, wall):
    """A lavatory or the entry door onto another wall, where it is least in the way (fewest conflicts, then
    nearest the wall's middle)."""
    k = kind_of(key)
    if k not in ("lav", "door", "baby") or wall not in WALLS:
        return copy.deepcopy(state)
    st = copy.deepcopy(state)
    _find(st, key)["wall"] = wall
    L_ = M.wall_len(wall, st["W"], st["D"])
    w = _width(st, key)
    best = None
    a = w / 2.0
    while a <= L_ - w / 2.0 + 1e-6:
        cand = move_to(st, key, a)
        n = _conflicts_of(cand, key)
        score = (n, abs(a - L_ / 2.0))
        if best is None or score < best[0]:
            best = (score, cand)
        a += 4.0
    # of the spots clear of everything, the one where the fewest checks fail (the door's pull side, the turning
    # space), nearest the middle
    if best is not None and best[0][0] == 0:
        good = []
        a = w / 2.0
        while a <= L_ - w / 2.0 + 1e-6:
            cand = move_to(st, key, a)
            if _conflicts_of(cand, key) == 0:
                good.append((abs(a - L_ / 2.0), cand))
            a += 4.0
        good.sort(key=lambda x: x[0])
        scored = [(_bad(c), dm, c) for dm, c in good[:12]]
        scored.sort(key=lambda x: (x[0], x[1]))
        return scored[0][2]
    return best[1] if best else st


def remove(state, key):
    """Take it out (not the accessible stall, not the entry door)."""
    k = kind_of(key)
    st = copy.deepcopy(state)
    o = M.owner(key)
    if k == "stall":
        if any(s["key"] == o and s["kind"] == "accessible" for s in st["stalls"]):
            return st
        st["stalls"] = [s for s in st["stalls"] if s["key"] != o]
    elif k == "urinal":
        st["urinals"] = [u for u in st["urinals"] if u["key"] != o]
    elif k == "lav":
        st["lavs"] = [x for x in st["lavs"] if x["key"] != o]
    elif k == "baby":
        st["baby"] = None
    return st


def can_remove(state, key):
    k = kind_of(key)
    if k in ("urinal", "lav", "baby"):
        return True
    if k == "stall":
        x = _find(state, key)
        return x is not None and x["kind"] != "accessible"
    return False


def _next_key(st, kind):
    n = st.setdefault("n", {})
    lst = {"stall": "stalls", "urinal": "urinals", "lav": "lavs"}[kind]
    have = set(x["key"] for x in st[lst])
    i = max(n.get(kind, 0), len(st[lst]))
    while True:
        i += 1
        key = "{0}{1}".format(kind, i)
        if key not in have:
            n[kind] = i
            return key


COUNT_REF = M.COUNT_REF


def _fail_ids(lay):
    return set((c.ref, tuple(sorted(c.keys or ()))) for c in lay.failures if c.ref != COUNT_REF)


def _new_failures(state, base):
    """Checks failing in `state` that do not fail in the arrangement before (ids `base`)."""
    return [c for c in M.realize(state).failures
            if c.ref != COUNT_REF and (c.ref, tuple(sorted(c.keys or ()))) not in base]


def _spots(st, key, kind, walls, mates, step):
    """[(conflicts, distance to the nearest of its kind, state)] of every spot on these walls, best first. The grid
    lines up with the others of its kind, so a spot exactly a spacing from one of them is on it."""
    spots, seen = [], set()
    for wall in walls:
        s0 = st
        if kind == "lav":
            s0 = copy.deepcopy(st)
            _find(s0, key)["wall"] = wall
            on = [al for wl, al in mates if wl == wall]
        else:
            on = list(mates)
        L_ = M.wall_len(wall, st["W"], st["D"])
        a = (on[0] % step) if on else 0.0
        while a <= L_ + 1e-6:
            cand = move_to(s0, key, a)
            p = round(position(cand, key), 1)
            if (wall, p) not in seen:
                seen.add((wall, p))
                near = min([abs(p - m) for m in on]) if on else abs(p - L_ / 2.0)
                if near < 1.0:                       # on top of one of its kind: last
                    near = 1000.0
                spots.append((_conflicts_of(cand, key), near, cand))
            a += step
    spots.sort(key=lambda x: (x[0], x[1]))
    return spots


def place_new(state, kind, stall_kind="standard", step=6.0, tries=4, rooms=1):
    """A new lavatory, urinal or stall at a spot where no check fails that did not fail before: on its wall (a
    lavatory on any wall), nearest the others of its kind. When no spot is free, the others give way as little as
    it takes (make_room, never the new one). Returns (state, key, why): key None and why the reason when there is
    no room for it."""
    base = _fail_ids(M.realize(state))
    st = copy.deepcopy(state)
    key = _next_key(st, kind)
    if kind == "stall":
        w = {"ambulatory": M.AMB_W, "accessible": M.ACC_W}.get(
            stall_kind, ([s["w"] for s in state["stalls"] if s["kind"] == "standard"] or [M.STD_W])[0])
        st["stalls"].append({"key": key, "kind": stall_kind, "u0": 0.0, "w": w, "hand": "left",
                             "depth": max([s["depth"] for s in state["stalls"]] or [M.STALL_D])})
        mates = [x["u0"] + x["w"] for x in state["stalls"]] + [x["u0"] - w for x in state["stalls"]]
    elif kind == "urinal":
        st["urinals"].append({"key": key, "u": 0.0})
        if not st.get("urinal"):
            from adarestroom import catalog as C
            st["urinal"] = C.URINALS[0].Key
        mates = [x["u"] for x in state["urinals"]] or [x["u0"] + x["w"] for x in state["stalls"]]
    else:
        st["lavs"].append({"key": key, "wall": "front", "along": 0.0})
        mates = [(x["wall"], x["along"]) for x in state["lavs"]]
    if kind == "lav":                  # the walls with lavatories first, the others only when those have no room
        have = [w_ for w_ in WALLS if any(wl == w_ for wl, _a in mates)]
        groups = [tuple(have), tuple(w_ for w_ in WALLS if w_ not in have)] if have else [WALLS]
    else:
        groups = [(wall_of(st, key),)]
    worst, best_spot = None, None
    for walls in groups:
        # a 6" grid lined up with the neighbours (stall widths and the 30" urinal spacing are 6" multiples), and 3"
        # either side of the best spots
        spots = _spots(st, key, kind, walls, mates, step)
        if best_spot is None and spots:
            best_spot = spots[0][2]
        for i, (n, _near, cand) in enumerate(spots[:tries]):
            if n:                            # in the way of something: a check fails there for sure
                break
            for d in ((0.0, -3.0, 3.0) if i < 2 else (0.0,)):     # a tight fit between two grid spots
                c2 = cand if d == 0.0 else move(cand, key, d)
                new = _new_failures(c2, base)
                if not new:
                    return c2, key, None
                if worst is None or len(new) < len(worst[0]):
                    worst = (new, c2)
    if best_spot is not None:                # the others give way, once, for the best spot
        moved, _labels = make_room(best_spot, key, rounds=rooms, keep=key)
        new = _new_failures(moved, base)
        if not new:
            return moved, key, None
        if worst is None:                    # why: what fails at the best spot itself
            worst = (_new_failures(best_spot, base), best_spot)
    why = u"it does not fit on the wall"
    if worst:
        own = [c for c in worst[0] if key in (c.keys or ()) or M.owner(key) in [M.owner(k) for k in (c.keys or ())]]
        why = (own or worst[0])[0].text
    return copy.deepcopy(state), None, u"No room for another {0}: {1}".format(
        {"lav": u"lavatory", "urinal": u"urinal", "stall": u"stall"}.get(kind, kind), why)


def add(state, kind, stall_kind="standard"):
    """place_new without the reason: (state, key), key None when there is no room."""
    st, key, _why = place_new(state, kind, stall_kind)
    return st, key


def flip_door(state):
    """The entry door's hinge to the other end of the opening."""
    st = copy.deepcopy(state)
    d = st.get("door")
    if d is not None:
        d["hinge"] = "lo" if d["hinge"] == "hi" else "hi"
    return st


def swing_door(state):
    st = copy.deepcopy(state)
    d = st.get("door")
    if d is not None:
        d["swing"] = "out" if d["swing"] == "in" else "in"
    return st


def flip_stall(state, key):
    """The WC (and grab bar side) of a stall that touches no room wall to its other side."""
    st = copy.deepcopy(state)
    x = _find(st, key)
    if x is not None and kind_of(key) == "stall":
        x["hand"] = "right" if x.get("hand", "left") == "left" else "left"
    return st


def resize(state, W=None, D=None):
    """The room at another size; what stands on the far walls stays on them."""
    st = copy.deepcopy(state)
    if W:
        st["W"] = float(W)
    if D:
        st["D"] = float(D)
    return st


# -- what is in the way, and the smallest moves that clear it ---------------------------------------------------
def _conflicts(state):
    return M.conflicts(M.realize(state, quick=True))


def _all_conflicts(state):
    return len(_conflicts(state))


def _conflicts_of(state, key):
    o = M.owner(key)
    return sum(1 for a, b, _t in _conflicts(state) if M.owner(a) == o or M.owner(b) == o)


def door_held(state):
    """The entry door stands in the room already: nothing moves it."""
    return bool(state.get("door_fixed"))


def _rect_of(lay, key):
    if key.startswith("obstacle:"):
        return ([rc for (n, _t), rc in M.obstacle_rects(lay) if "obstacle:" + n == key] or [None])[0]
    if key == "door":
        return lay.door["man"] if lay.door else None
    it = lay.item(key)
    if it is not None and it.rect is not None:
        return it.rect
    for c in lay.clearances:
        if c.owner == key and c.rect is not None:
            return c.rect
    return None


def _axis(wall):
    """Which rect coordinates run along this wall: (lo index, hi index)."""
    return (0, 2) if wall in ("back", "front") else (1, 3)


class Fix(object):
    """A suggested move: label for the button, the state it gives, what it moves."""

    def __init__(self, label, state, key, d):
        self.label, self.state, self.key, self.d = label, state, key, d

    def __repr__(self):
        return "<Fix {0}>".format(self.label)


def _push(state, mover, other_rect, lay):
    """The two moves of `mover` along its wall that take its parts clear of other_rect: [(d, state)]."""
    wall = wall_of(state, mover)
    lo, hi = _axis(wall)
    o = M.owner(mover)
    rects = [it.rect for it in lay.items if it.rect is not None and M.owner(it.key) == o and "grab" not in it.key]
    rects += [c.rect for c in lay.clearances if c.rect is not None and c.owner and M.owner(c.owner) == o]
    if o == "door" and lay.door is not None:
        rects = [lay.door["man"]]
    hits = [r for r in rects if R.overlaps(r, other_rect)]
    if not hits:
        return []
    up = max(other_rect[hi] - r[lo] for r in hits) + 0.01
    down = max(r[hi] - other_rect[lo] for r in hits) + 0.01
    out = []
    for d in (up, -down):
        if abs(d) > MAX_PUSH:
            continue
        p0 = position(state, mover)
        st = move(state, mover, d)
        if abs(position(st, mover) - (p0 + d)) > 0.05:          # the wall ends first
            continue
        out.append((d, st))
    return out


def _bad(state):
    """How many checks fail in this arrangement."""
    return len(M.realize(state).failures)


def _spacing_moves(state, key, lay):
    """Moves of `key` along its wall, 2" at a time up to 48" each way, for a check that is not an overlap (spacing,
    side distance): the first of each way that makes fewer checks fail."""
    out = []
    n0 = len(lay.failures)
    for sign in (1.0, -1.0):
        for i in range(1, 25):
            st = move(state, key, sign * 2.0 * i)
            if abs(position(st, key) - position(state, key) - sign * 2.0 * i) > 0.05:
                break
            if _bad(st) < n0:
                out.append((sign * 2.0 * i, st))
                break
    return out


def fixes(state, moved=None, limit=5, keep=None):
    """Suggestions for what fails: for each conflict, the smallest move of the thing that was not just moved (or
    of either) that takes it clear; for a spacing check, the smallest move that meets it; a lavatory or the door
    to another wall. Each makes fewer checks fail. One per thing and way, best first. keep: never move this one."""
    full = M.realize(state)
    if full.passed:
        return []
    n0 = len(full.failures)
    lay = M.realize(state, quick=True)
    mo = M.owner(moved) if moved else None
    cands = []                                          # (mover, d, state, label)
    for a, b, _text in M.conflicts(lay):
        for mover, still in ((b, a), (a, b)):
            om = M.owner(mover)
            if om is None or kind_of(om) is None:
                continue
            rs = _rect_of(lay, still)
            if rs is not None:
                for d, st in _push(state, om, rs, lay):
                    cands.append((om, d, st))
    for c in full.failures:
        if c.ref in ("Overlap", "ADA 404.2.4"):
            continue
        for k in c.keys or ():
            om = M.owner(k)
            if om is not None and kind_of(om) in ("stall", "urinal", "lav", "door"):
                for d, st in _spacing_moves(state, om, full):
                    cands.append((om, d, st))
    ko = M.owner(keep) if keep else None
    best = {}
    for om, d, st in cands:
        if om == ko or (om == "door" and door_held(state)):
            continue
        n = _bad(st)
        if n >= n0:
            continue
        k = (om, d > 0)
        score = (n, om == mo, abs(d))                   # the thing you just moved, last
        if k not in best or score < best[k][0]:
            best[k] = (score, om, d, st)
    out = []
    for score, om, d, st in best.values():
        wall = wall_of(state, om)
        way = (u"right" if d > 0 else u"left") if wall in ("back", "front") else \
            (u"toward the front" if d > 0 else u"toward the back")
        out.append((score, Fix(u"Move {0} {1:g}\" {2}".format(M.nice(om), round(abs(d), 1), way), st, om, d)))
    # a lavatory or the door: another wall, where it is least in the way
    keys = set()
    for c in full.failures:
        for k in c.keys or ():
            if kind_of(k) in ("lav", "door"):
                keys.add(M.owner(k))
    for k in sorted(keys):
        if k == ko or (k == "door" and (door_held(state) or state.get("in_room"))):
            continue
        cur = wall_of(state, k)
        for w in WALLS:
            if w in (cur, "back"):
                continue
            st = to_wall(state, k, w)
            n = _bad(st)
            if n < n0:
                out.append(((n, k == mo, 1000.0), Fix(u"Move {0} to the {1} wall".format(M.nice(k), w), st, k, 0.0)))
    out.sort(key=lambda x: x[0])
    return [f for _s, f in out[:limit]]


def make_room(state, moved=None, rounds=6, keep=None):
    """Take the best fix again and again until nothing is in the way (or no fix helps). keep: never move this one
    (what the user just moved). Returns (state, [labels])."""
    st, done = state, []
    for _i in range(rounds):
        fs = fixes(st, moved, 1, keep)
        if not fs:
            break
        st = fs[0].state
        done.append(fs[0].label)
    return st, done


# ---------------------------------------------------------------------------
# Read back (the Check tab): the arrangement as it stands in the model
# ---------------------------------------------------------------------------
MOVED = 0.5          # inches: less than this is where it was put


def nearest_wall(u, v, W, D):
    """(wall, along) of the wall a point stands nearest."""
    d = {"back": v, "front": D - v, "left": u, "right": W - u}
    w = min(d, key=lambda k: d[k])
    return w, (u if w in ("back", "front") else v)


def measured_state(state, at, door=None):
    """The arrangement as found: `state` with what `at` says ({item key: (u, v)} of the WCs, urinals and
    lavatories found; a key not there was deleted) and door (None: deleted, else dict(wall, along, hinge, swing)).
    Returns (state, changes [(key, what)])."""
    st = copy.deepcopy(state)
    lay = M.realize(state, quick=True)
    W, D = float(st["W"]), float(st["D"])
    changes = []
    wc_u = dict((s["key"], s["wc_u"]) for s in lay.stalls)
    keep = []
    for s in st["stalls"]:
        k = s["key"] + "_wc"
        if k not in at:
            changes.append((s["key"], u"its WC was deleted"))
            continue
        du = at[k][0] - wc_u.get(s["key"], at[k][0])
        if abs(du) > MOVED:
            s["u0"] = s["u0"] + du
            changes.append((s["key"], u"moved {0:+.1f}\" along the back wall".format(du)))
        keep.append(s)
    st["stalls"] = keep
    keep = []
    for x in st["urinals"]:
        if x["key"] not in at:
            changes.append((x["key"], u"deleted"))
            continue
        du = at[x["key"]][0] - x["u"]
        if abs(du) > MOVED:
            x["u"] = at[x["key"]][0]
            changes.append((x["key"], u"moved {0:+.1f}\" along the back wall".format(du)))
        keep.append(x)
    st["urinals"] = keep
    keep = []
    for x in st["lavs"]:
        if x["key"] not in at:
            changes.append((x["key"], u"deleted"))
            continue
        wall, along = nearest_wall(at[x["key"]][0], at[x["key"]][1], W, D)
        if wall != x["wall"]:
            changes.append((x["key"], u"now on the {0} wall".format(wall)))
        elif abs(along - x["along"]) > MOVED:
            changes.append((x["key"], u"moved {0:+.1f}\" along the {1} wall".format(along - x["along"], wall)))
        x["wall"], x["along"] = wall, along
        keep.append(x)
    st["lavs"] = keep
    x = st.get("baby")
    if x:
        if "baby" not in at:
            changes.append(("baby", u"deleted"))
            st["baby"] = None
        else:
            wall, along = nearest_wall(at["baby"][0], at["baby"][1], W, D)
            if wall != x["wall"]:
                changes.append(("baby", u"now on the {0} wall".format(wall)))
            elif abs(along - x["along"]) > MOVED:
                changes.append(("baby", u"moved {0:+.1f}\" along the {1} wall".format(along - x["along"], wall)))
            x["wall"], x["along"] = wall, along
    if door is None:
        if st.get("door") is not None:
            changes.append(("door", u"the entry door was deleted"))
        st["door"] = None
    elif st.get("door") is not None:
        d = st["door"]
        if door["wall"] != d["wall"] or abs(door["along"] - d["along"]) > MOVED:
            changes.append(("door", u"moved to {0} along the {1} wall".format(round(door["along"], 1), door["wall"])))
        if door["swing"] != d["swing"]:
            changes.append(("door", u"swings {0} now".format(door["swing"])))
        if door["hinge"] != d["hinge"]:
            changes.append(("door", u"hinged at the other end"))
        d.update(wall=door["wall"], along=door["along"], swing=door["swing"], hinge=door["hinge"])
    return st, changes
