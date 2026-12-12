# -*- coding: utf-8 -*-
"""The shape of a walk-in cooler as wings: one for a rectangle, two that share a corner for an L.

Every wing is a rectangular cooler in its own frame: a along its glass-door wall, left to right for someone facing the
doors, b from the doors to the back. The layout rules work in that frame; to_uv() turns the result into the cooler
frame (u, v: wing 1's own frame, origin at the exterior front-left corner of its rectangle).

An L turns left or right at the end of wing 1, seen facing the doors of wing 1, and its glass doors are on the
  inside   backs along the two outer sides (a room corner), doors facing each other across the inner corner, or the
  outside  doors along the two outer sides, backs to the inner corner.

                inside, left        outside, left
                +---------------+   +-----+
                | corner | 1    |   |  2  |
                |   +-----------+   |     +---------+
                | 2 |               | corner | 1    |
                +---+               +---------------+

Both wings reach into the corner square, so the wings' rectangles overlap there and their walls leave it out.
Pure Python (IronPython 2.7 / CPython 3): settings is any object with the view model's attributes."""

IN = 1.0 / 12.0
DOOR_LIGHT_DEPTH_FT = 6.1 / 12.0  # inner panel face to the front of the Camshelving (mullion + strip light + gap)
MIN_JAMB_FT = 0.5
DOOR_HANDLE_FT = 2.0 * IN         # an open glass door needs its width plus this at an inner corner
MIN_REACH_FT = 3.0                # least a wing sticks out past the corner square, inside


def entry_anchor(s, w):
    """The entry door where the user anchored it (Entry door place): its centre this far along its wall from the
    front or the back corner of the box, clear of the corners. Not when the wing has no entry door."""
    from walkincooler.viewmodel import anchored
    a = anchored(getattr(s, "EntryAt", None))
    if a is None or not w.entry:
        return
    b = a[1] if a[0] == "front" else w.depth - a[1]
    w.entry_b = min(max(b, w.t + 1.5), w.depth - w.t - 1.5)


def is_l(s):
    o = getattr(s, "SelectedShape", None)
    return o is not None and o.key == "L"


class Rect(object):
    def __init__(self, u0, v0, u1, v1):
        self.u0, self.v0, self.u1, self.v1 = min(u0, u1), min(v0, v1), max(u0, u1), max(v0, v1)

    @property
    def w(self):
        return self.u1 - self.u0

    @property
    def d(self):
        return self.v1 - self.v0

    def contains(self, u, v):
        return self.u0 <= u <= self.u1 and self.v0 <= v <= self.v1

    def __repr__(self):
        return "<Rect {0:.2f},{1:.2f} {2:.2f},{3:.2f}>".format(self.u0, self.v0, self.u1, self.v1)


class Wing(object):
    """One wing: length x depth outside, its door bank, and where it joins the other wing."""

    def __init__(self, i, door_n, t, depth, left, right, bank_w, length=None, bank0=None):
        self.i, self.door_n, self.t, self.depth = i, door_n, t, depth
        self.left, self.right, self.bank_w = left, right, bank_w       # solid panel beside the bank, each side
        self.length = bank_w + left + right + 2.0 * t if length is None else length
        self.bank0 = t + left if bank0 is None else bank0
        self.o, self.A, self.B = (0.0, 0.0), (1.0, 0.0), (0.0, 1.0)
        self.corner = None              # "Left" / "Right": the end in the corner; None: a rectangle
        self.inside = True
        self.other_d = 0.0              # exterior depth of the other wing
        self.entry = None               # "Left" / "Right": the entry door's wall
        self.entry_b = 0.5 * depth
        self.evap_wall, self.evap_n = None, 0
        self.access, self.access_extra = None, 0.0      # "Left" / "Right": that end door is the 36" access door
        self.cave = None                # beer cave: (partition centre along the wing, customer door centre or None)

    def door_off(self, k, dw):
        """Start of door k (0 .. door_n) along the bank, before the frame allowance."""
        wide = (self.access == "Left" and k >= 1) or (self.access == "Right" and k >= self.door_n)
        return k * dw + (self.access_extra if wide else 0.0)

    @property
    def access_k(self):
        """Index of the access door, or None."""
        return None if not self.access else (0 if self.access == "Left" else self.door_n - 1)
        self.aisle, self.aisle_in = None, None

    # -- frame
    def to_uv(self, a, b):
        return (self.o[0] + a * self.A[0] + b * self.B[0], self.o[1] + a * self.A[1] + b * self.B[1])

    def to_ab(self, u, v):
        x, y = u - self.o[0], v - self.o[1]
        return x * self.A[0] + y * self.A[1], x * self.B[0] + y * self.B[1]

    def rect_uv(self, r):
        return Rect(*(self.to_uv(r.u0, r.v0) + self.to_uv(r.u1, r.v1)))

    def rect_ab(self, r):
        return Rect(*(self.to_ab(r.u0, r.v0) + self.to_ab(r.u1, r.v1)))

    def dir_ab(self, d):
        return (d[0] * self.A[0] + d[1] * self.A[1], d[0] * self.B[0] + d[1] * self.B[1])

    # -- parts
    @property
    def clear_len(self):
        return self.length - 2.0 * self.t

    @property
    def clear_d(self):
        return self.depth - 2.0 * self.t

    @property
    def bank1(self):
        return self.bank0 + self.bank_w

    @property
    def far(self):
        """The end wall away from the corner."""
        return "Left" if self.corner == "Right" else "Right"

    def _ends(self, at_corner, plain):
        """(a0, a1) of a wall that stops `at_corner` from the corner end and `plain` from the other end."""
        return (at_corner if self.corner == "Left" else plain,
                self.length - (at_corner if self.corner == "Right" else plain))

    def front_line(self):
        """(a0, a1) of the door wall's centre line."""
        h = 0.5 * self.t
        return self._ends(self.other_d - h if self.corner and self.inside else h, h)

    def back_line(self):
        h = 0.5 * self.t
        return self._ends(self.other_d - h if self.corner and not self.inside else h, h)

    def end_walls(self):
        return ("Left", "Right") if self.corner is None else (self.far,)

    def front_span(self):
        """(a0, a1) of the door wall seen from outside."""
        return self._ends(self.other_d if self.corner and self.inside else 0.0, 0.0)

    def back_inside(self, reserve=0.0):
        """(a0, a1) of the back wall's inside face; wing 2 leaves `reserve` at an outer corner for wing 1's shelving."""
        t = self.t
        c = t if self.inside or self.corner is None else self.other_d - t
        return self._ends(c + (reserve if self.corner and self.inside and self.i else 0.0), t)

    def beyond(self):
        """Local Rect of the inside the corner square does not cover (the whole inside of a rectangle or wing 1)."""
        a0, a1 = self._ends(self.other_d - self.t if self.corner and self.i else self.t, self.t)
        return Rect(a0, self.t, a1, self.depth - self.t)


class ShapeError(ValueError):
    pass


def _jambs(s, bank_w, t):
    """(left, right) of a rectangle: the hinge side's offsets, or the measured ones of doors the user moved."""
    hinge = s.SelectedHingeSide
    keep = getattr(s, "keep_door_layout", None) or {}
    left = keep.get("left") if keep.get("left") is not None else hinge.left_ft
    right = hinge.right_ft
    if keep.get("left") is not None and keep.get("old_clear_w"):
        r2 = keep["old_clear_w"] - bank_w - left
        if r2 >= 0.5:
            right = r2
    sh = _typed(s, "DoorShiftFt")
    if sh and keep.get("left") is None:     # typed: the bank moves right (negative: left), the box stays
        sh = min(max(sh, MIN_JAMB_FT - left), right - MIN_JAMB_FT)
        left, right = left + sh, right - sh
    return left, right


def corner_jamb(s, i, jamb, inside):
    """Solid panel between the corner and wing i's door bank.
    Inside: measured from the inner corner; wing 2's keeps its doors clear of an open door of wing 1.
    Outside: measured from the other door wall's inside face; behind it the other wing's shelving ends."""
    if inside:
        return jamb if i == 0 else max(jamb, s.SelectedDoorSize.width_ft + DOOR_HANDLE_FT)
    if not s.AddDoorShelving:
        return jamb
    return max(jamb, DOOR_LIGHT_DEPTH_FT + s.get_door_shelf_spec()[0] * IN + 0.1)


ACCESS_CELL_FT = 38.5 / 12.0    # 36" clear door leaf and its mullion
CAVE_FRONT_FT = 5.0             # beer cave: front panel with the customer door, beside the inner corner


def has_cave(s):
    return is_l(s) and bool(getattr(s, "BeerCave", False))


def access(s, far=None):
    """(end, extra width) of the display door that is the way in when the box has no entry door: (None, 0.0) with one.
    far: the free end of an L's wing 1, where its access door goes."""
    l = is_l(s)
    sd = getattr(s, "SelectedSideDoor", None)
    if (l and s.SelectedEntryEnd.key != "none") or (not l and sd is not None and sd.wall in ("Left", "Right")):
        return None, 0.0
    pick = getattr(s, "SelectedAccessDoor", None)
    end = far if l else ("Right" if pick is not None and pick.key == "right" else "Left")
    return end, max(0.0, ACCESS_CELL_FT - s.SelectedDoorSize.width_ft)


def wings(s, n=None, d=None, n2=None, d2=None):
    """The wings for view model s (n, d, n2, d2: other door counts and clear depths). Raises ShapeError for an L whose
    wing would not reach past the corner; [] when a number is missing."""
    n = n if n is not None else s.get_parsed_door_count()
    d = d if d is not None else s.get_parsed_clear_depth_ft()
    if not n or not d or s.SelectedDoorSize is None:
        return []
    t, dw, fe = s.SelectedPanelThickness.thickness_ft, s.SelectedDoorSize.width_ft, s.FrameExtraFt
    keep = getattr(s, "keep_door_layout", None) or {}
    if not is_l(s):
        acc = access(s)
        bank = n * dw + fe + acc[1]
        left, right = _jambs(s, bank, t)
        w = Wing(0, n, t, d + 2.0 * t, left, right, bank)
        w.access, w.access_extra = acc
        sd = s.SelectedSideDoor
        w.entry = sd.wall if sd is not None and sd.wall in ("Left", "Right") else None
        if keep.get("side_door_v") is not None:
            w.entry_b = min(max(keep["side_door_v"], t + 1.5), w.depth - t - 1.5)
        entry_anchor(s, w)
        return [w]

    n2 = n2 if n2 is not None else s.get_parsed_door_count_2()
    d2 = d2 if d2 is not None else (s.get_parsed_clear_depth_2_ft() or d)
    if not n2 or not d2:
        return []
    lens = [_typed(s, "Wing1LengthFt"), _typed(s, "Wing2LengthFt")]
    held = held_area(s)
    if held:
        lens[1] = _length_for_area(s, n, d, n2, d2, lens[0], held)
    return _l_wings(s, n, d, n2, d2, lens)


def _typed(s, name):
    """A length the user typed (ft), or None when blank or not a number."""
    try:
        x = float((getattr(s, name, "") or "").strip())
    except (TypeError, ValueError):
        return None
    return x


def held_area(s):
    """The clear floor area (sq ft) an L holds while the user changes wing 1, or None."""
    return getattr(s, "HeldAreaSqFt", None) if getattr(s, "HoldArea", False) else None


def clear_area(ws):
    """Clear floor area (sq ft) inside the panels."""
    return area(outline(ws, ws[0].t))


def _length_for_area(s, n, d, n2, d2, l1, held):
    """Wing 2's exterior length that gives the held clear area with wing 1 at l1 (the area is straight-line in it);
    never shorter than its doors need (the area then comes out larger, and area_note says so)."""
    least = _l_wings(s, n, d, n2, d2, [l1, None])
    a0 = clear_area(least)
    a1 = clear_area(_l_wings(s, n, d, n2, d2, [l1, least[1].length + 1.0]))
    per_ft = a1 - a0
    if per_ft <= 1e-9:
        return None
    return max(least[1].length, least[1].length + (held - a0) / per_ft)


def area_note(s, ws, fmt):
    """The Area row: the clear floor area, and whether the held one is kept."""
    if not ws:
        return u"\u2014"
    a = clear_area(ws)
    held = held_area(s) if len(ws) == 2 else None
    if not held:
        return u"{0:.0f} sq ft clear".format(a)
    if abs(a - held) < 0.5:
        return u"{0:.0f} sq ft clear, held (wing 2 is {1})".format(a, fmt(ws[1].length))
    return u"{0:.0f} sq ft clear: {1:.0f} held, but wing 2 can't be shorter than its doors need ({2})".format(
        a, held, fmt(ws[1].length))


def _l_wings(s, n, d, n2, d2, lens):
    """The two wings of an L; lens: exterior length of each wing along its door wall, None for what its doors need.
    A longer wing gets the extra as solid panel at its free end; the door shifts move the doors along it."""
    t, dw, fe = s.SelectedPanelThickness.thickness_ft, s.SelectedDoorSize.width_ft, s.FrameExtraFt
    keep = getattr(s, "keep_door_layout", None) or {}
    turn, inside = s.SelectedTurn.key.capitalize(), s.SelectedDoorsFace.key == "inside"
    hinge, out = s.SelectedHingeSide, []
    shifts, entry_bs = list(keep.get("shifts") or (0.0, 0.0)), keep.get("entry_b")
    for i, name in enumerate(("DoorShiftFt", "DoorShift2Ft")):
        typed = _typed(s, name)           # a typed shift, plus a move by hand measured from it
        if typed is not None:
            shifts[i] = typed + (shifts[i] or 0.0)
    for i, (k, dep, other) in enumerate(((n, d, d2), (n2, d2, d))):
        corner = turn if i == 0 else ("Left" if turn == "Right" else "Right")
        acc = access(s, "Left" if corner == "Right" else "Right") if i == 0 else (None, 0.0)
        bank, depth, do = k * dw + fe + acc[1], dep + 2.0 * t, other + 2.0 * t
        je = {"Left": hinge.right_ft, "Right": hinge.left_ft}[corner]
        jc = corner_jamb(s, i, {"Left": hinge.left_ft, "Right": hinge.right_ft}[corner], inside)
        cave = has_cave(s)
        if cave and i == 0:             # wing 1's doors start past the cave
            jc = max(jc, CAVE_FRONT_FT + t + MIN_JAMB_FT) if inside else max(jc, do - t + MIN_JAMB_FT)
        length = jc + bank + je + t + (do if inside else t)
        if length - do < MIN_REACH_FT + t:
            need = k
            while need * dw + fe + jc + je + (t if inside else 2 * t) + (do if inside else 0.0) - do < MIN_REACH_FT + t:
                need += 1
            raise ShapeError(u"Wing {0} needs at least {1} doors to reach past the corner.".format(i + 1, need))
        if lens[i] is not None:
            if lens[i] < length - 0.01:
                raise ShapeError(u"Wing {0} must be at least {1:.2f} ft long for its doors.".format(i + 1, length))
            je += lens[i] - length
            length = lens[i]
        sh = min(max(shifts[i] or 0.0, MIN_JAMB_FT - (jc if corner == "Left" else je)),
                 (je if corner == "Left" else jc) - MIN_JAMB_FT)
        jl, jr = (jc + sh, je - sh) if corner == "Left" else (je + sh, jc - sh)
        w = Wing(i, k, t, depth, jl, jr, bank, length,
                 (do if inside and corner == "Left" else t) + jl)
        w.corner, w.inside, w.other_d = corner, inside, do
        w.access, w.access_extra = acc
        if cave:
            # the corner square (and, doors inside, 5 ft of wing 1's front beside it) behind two partition panels
            if i == 0:
                at = (do + CAVE_FRONT_FT + 0.5 * t, do + 0.5 * CAVE_FRONT_FT) if inside else (do - 0.5 * t, 0.5 * do)
            else:
                at = (do - 0.5 * t, None)
            w.cave = tuple(None if a is None else (a if corner == "Left" else length - a) for a in at)
        if s.SelectedEntryEnd.key == str(i + 1):
            w.entry = w.far
            if entry_bs is not None:
                w.entry_b = min(max(entry_bs, t + 1.5), depth - t - 1.5)
        out.append(w)
    w1, w2 = out
    if turn == "Left":
        w2.o = (w2.depth, w1.depth - w2.length) if inside else (0.0, w2.length)
    else:
        w2.o = (w1.length - w2.depth, w1.depth) if inside else (w1.length, 0.0)
    w2.A, w2.B = ((0.0, 1.0), (-1.0, 0.0)) if (turn == "Left") == inside else ((0.0, -1.0), (1.0, 0.0))
    for w in out:
        entry_anchor(s, w)
    return out


def outline(ws, e=0.0):
    """Corners (u, v) of the exterior outline moved in by e; counter-clockwise seen from above."""
    w1 = ws[0]
    if len(ws) == 1:
        return [(e, e), (w1.length - e, e), (w1.length - e, w1.depth - e), (e, w1.depth - e)]
    w2 = ws[1]
    W, D1, D2, L2 = w1.length, w1.depth, w2.depth, w2.length
    if w1.inside:
        pts = [(e, D1 - L2 + e), (D2 - e, D1 - L2 + e), (D2 - e, e), (W - e, e), (W - e, D1 - e), (e, D1 - e)]
    else:
        pts = [(e, e), (W - e, e), (W - e, D1 - e), (D2 - e, D1 - e), (D2 - e, L2 - e), (e, L2 - e)]
    if w1.corner == "Right":
        pts = [(W - u, v) for u, v in reversed(pts)]
    return pts


def area(pts):
    return 0.5 * abs(sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(pts, pts[1:] + pts[:1])))


def extent(ws):
    pts = outline(ws)
    return (min(p[0] for p in pts), min(p[1] for p in pts), max(p[0] for p in pts), max(p[1] for p in pts))


def outer_corner(ws):
    """(u, v) of the L's outer corner: it stays when the L grows. A rectangle's front-left corner."""
    if len(ws) == 1:
        return (0.0, 0.0)
    w = ws[0]
    return (0.0 if w.corner == "Left" else w.length, w.depth if w.inside else 0.0)


def back_start(ws, left=True):
    """(u, v) of the end of wing 1's back wall a line along it starts at: an L's corner with wing 2 (the outer corner, or
    the inner one with the doors outside), a rectangle's back-left or back-right corner."""
    w = ws[0]
    if len(ws) == 1:
        return (0.0 if left else w.length, w.depth)
    return outer_corner(ws) if w.inside else inner_corner(ws)


def inner_corner(ws):
    """(u, v) of an L's inner corner."""
    w1, w2 = ws
    return (w2.depth if w1.corner == "Left" else w1.length - w2.depth, 0.0 if w1.inside else w1.depth)


def wall_lengths(ws):
    """Inside lengths {front, back, left, right} of the walls for the load; an L: both door walls, both back walls and
    the two end walls."""
    if len(ws) == 1:
        w = ws[0]
        return dict(front=w.clear_len, back=w.clear_len, left=w.clear_d, right=w.clear_d)
    full = sum(w.clear_len for w in ws)
    short = full - sum(w.other_d - w.t - w.t for w in ws)
    inside = ws[0].inside
    return dict(front=short if inside else full, back=full if inside else short, left=ws[0].clear_d, right=ws[1].clear_d)


def share(ws):
    """Part of the floor each wing's unit coolers look after: its own floor and half the corner."""
    if len(ws) == 1:
        return [1.0]
    corner = ws[0].clear_d * ws[1].clear_d
    own = [w.clear_len * w.clear_d - 0.5 * corner for w in ws]
    return [x / sum(own) for x in own]
