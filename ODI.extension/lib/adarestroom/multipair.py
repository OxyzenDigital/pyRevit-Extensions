# -*- coding: utf-8 -*-
"""A men's and a women's multi-user room side by side or back to back, one the mirror image of the other (pure Python).
Axis: "back" the back walls meet at a wet wall with both rooms' stalls and urinals on it; "left" / "right" that side wall
is shared and the back walls run on in one line. Each room is an arrangement (multistall state) of its own in its own
frame; the mirror keeps u at the shared wall, so seen from either room the other is on the same side."""

from adarestroom import multistall as M

AXES = ("back", "left", "right")
NAMES = {"back": u"Back to back, one wet wall", "left": u"Mirrored at the left wall", "right": u"Mirrored at the right wall"}
OTHER = {"men": "women", "women": "men"}
# Clear pipe space between the two back walls, inches: what the carriers and waste of the fixtures in them usually take.
# Practice, not code: the plumbing design sets it, and the tool lets you type it.
CHASE = {"wall_wc": 18.0, "urinal": 12.0, "floor": 8.0}


def chase(*lays):
    """(inches, why) of the pipe space for the fixtures on the back walls."""
    if any(lay.wc_spec.wall_hung for lay in lays):
        return CHASE["wall_wc"], u"wall-hung WC carriers back to back"
    if any(lay.urinals for lay in lays):
        return CHASE["urinal"], u"urinal carriers"
    return CHASE["floor"], u"floor-mounted WCs"


def gap(axis, finish, base, pipe_space):
    """Between the two rooms' finish faces: the shared side wall, or two back walls with the pipe space between."""
    return 2.0 * finish + (2.0 * base + pipe_space if axis == "back" else base)


def to_first(axis, g, W, W2):
    """(u, v) of the other room -> (u, v) of the first one."""
    if axis == "back":
        return lambda u, v: (u, -g - v)
    if axis == "left":
        return lambda u, v: (-g - u, v)
    return lambda u, v: (W + g + W2 - u, v)


def frame(axis, g, W, W2, finish):
    """The other room's frame in the first one's: (along U, along V) inches from its origin, and the signs of U and V.
    Frames as builder.RoomFrame: pt(u, v) = origin + U (u + finish) + V (v + finish)."""
    if axis == "back":
        return 0.0, 2.0 * finish - g, 1.0, -1.0
    if axis == "left":
        return 2.0 * finish - g, 0.0, -1.0, 1.0
    return W + W2 + g + 2.0 * finish, 0.0, -1.0, 1.0


def sizes(axis, a, b, lav=None):
    """(W, D) of the first room so that the other can match it: one width back to back, one depth side by side."""
    (wa, da), (wb, db) = M.needed_size(a, lav=lav), M.needed_size(b, lav=lav)
    return (max(wa, wb), da) if axis == "back" else (wa, max(da, db))


def other(state, axis, counts, sex, wc=None, lav=None, urinal=None):
    """The mirror image's arrangement: the accessible stall and the entry door at the same ends where it passes so."""
    need = M.needed_size(counts, lav=lav)
    W, D = (state["W"], need[1]) if axis == "back" else (need[0], state["D"])
    acc = [s for s in state["stalls"] if s["kind"] == "accessible"]
    side = 1 if acc and acc[0]["u0"] > 1.0 else 0
    d = state.get("door")
    ends = (d["hinge"],) if d and d["wall"] == "front" else ("hi", "lo")
    st = M.arrange(counts, W, D, wc, lav, urinal, sex, ends=ends, sides=(side,))
    if M.realize(st).failures:
        st = M.arrange(counts, W, D, wc, lav, urinal, sex)
    return st
