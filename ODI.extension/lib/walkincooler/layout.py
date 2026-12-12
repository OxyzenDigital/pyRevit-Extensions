# -*- coding: utf-8 -*-
"""Plan of a walk-in cooler as data, from the window's settings: what the plan view draws and what the engine checks.

Frame (feet), as builder.CoolerFrame: u along the door (front) wall from the exterior left face, v from the exterior
front face toward the back. An L is planned wing by wing in each wing's own frame (shape.py) and turned into this one:
ext_w, ext_d, clear_w, clear_d are then wing 1's. The numbers follow builder.compute_cooler_dims; shelving / light positions are the
builder's rules, approximated where the model measures a family (back-wall wire shelving, door strip lights).

Also the bridge to the engine: box_design(settings, plan) -> loadcalc.BoxDesign, facts(settings, plan) -> rules.Facts.
Pure Python (IronPython 2.7 / CPython 3): settings is any object with the view model's attributes.
"""

import re

from walkincooler import catalog as C
from walkincooler import loadcalc as LC
from walkincooler import rules as R
from walkincooler import arrange as AR
from walkincooler import shape as SH

Rect = SH.Rect
SIDE_DOOR_W_FT = 3.0              # walk-in entry door leaf (36")
DOOR_LIGHT_DEPTH_FT = SH.DOOR_LIGHT_DEPTH_FT
BACK_SHELF_DEPTH_FT = 2.0         # EGL open wire shelving (typ.; the model measures the family)
BACK_SHELF_LEN_FT = 4.0
BACK_SHELF_GAP_FT = 0.5 / 12.0       # wire shelving stands against the back wall
BACK_SHELF_CORNER_FT = BACK_SHELF_DEPTH_FT + BACK_SHELF_GAP_FT + 0.25      # wing 2's row stops at wing 1's
CAMSHELF_BOTTOM_IN = 8.0          # camshelving_family default bottom shelf


_ROOF_LEVEL = re.compile(r"(?i)\b(roof|rf)\b")
_NOT_ROOF_LEVEL = re.compile(r"(?i)parapet|plenum|ceiling|clg|coping")


def roof_level(levels, top_z):
    """The level the roof reference aligns with, from [(name, z), ...], or None: the lowest level named as a roof
    above the box top, else the highest level above it (parapet, ceiling and plenum levels never count)."""
    above = [lv for lv in levels if lv[1] > top_z + 0.5 and not _NOT_ROOF_LEVEL.search(lv[0])]
    named = [lv for lv in above if _ROOF_LEVEL.search(lv[0])]
    if named:
        return min(named, key=lambda lv: lv[1])
    return max(above, key=lambda lv: lv[1]) if above else None


class Item(object):
    """One thing drawn on the plan. key: selection key (shared by its parts), kind: drawing style."""

    def __init__(self, key, kind, rect, label=u"", section=None, **extra):
        self.key, self.kind, self.rect, self.label = key, kind, rect, label
        self.section = section or key     # palette section the item opens
        self.extra = extra


class Plan(object):
    def __init__(self):
        self.ok = False
        self.message = u""
        self.items = []
        self.lights = []                 # (u, v) ceiling light centres
        self.pipes = []                  # (system, (u, v), (u, v)) of a placed cooler's pipes
        self.door_n = 0
        self.panel_t = self.clear_w = self.clear_d = self.ext_w = self.ext_d = self.height = 0.0
        self.bank_u0 = self.bank_w = 0.0
        self.aisle_in = None
        self.lowest_shelf_in = None
        self.evap_wall = None
        self.wings = []                  # shape.Wing: one, or two for an L
        self.room = None                 # roomfit.picture(): the room round the box

    def item(self, key):
        for it in self.items:
            if it.key == key:
                return it
        return None

    @property
    def is_l(self):
        return len(self.wings) > 1

    def extent(self):
        """(u0, v0, u1, v1) around the box."""
        return SH.extent(self.wings) if self.wings else (0.0, 0.0, self.ext_w, self.ext_d)

    def centre(self):
        """(u, v) inside the box: its middle, or for an L the middle of the corner both wings share."""
        if not self.is_l:
            return 0.5 * self.ext_w, 0.5 * self.ext_d
        w = self.wings[0]
        a = 0.5 * w.other_d
        return (a if w.corner == "Left" else w.length - a), 0.5 * w.depth

    def holds(self, u, v):
        """True when (u, v) is in the box."""
        return any(0.0 <= a <= w.length and 0.0 <= b <= w.depth for w in self.wings for a, b in (w.to_ab(u, v),))

    def size_text(self, fmt, clear=True):
        """Inside (or outside) size in words; fmt: feet -> text."""
        if clear:
            parts = [(w.clear_len, w.clear_d) for w in self.wings]
        else:
            parts = [(w.length, w.depth) for w in self.wings]
        text = [u"{0} × {1}".format(fmt(a), fmt(b)) for a, b in parts]
        return text[0] if len(text) == 1 else u"L " + u" + ".join(text)

    def hit(self, u, v):
        """The key of the smallest item under (u, v), or None."""
        best = None
        for it in self.items:
            if it.kind in ("aisle", "throw") or not it.rect.contains(u, v):
                continue
            if best is None or it.rect.w * it.rect.d < best.rect.w * best.rect.d:
                best = it
        return best.key if best is not None else None


def _num(v, default=None):
    try:
        return float(str(v).strip())
    except Exception:
        return default


def plan_from(s, sel=None):
    """Plan for settings s (view model attributes). sel: loadcalc.Selection, for the proposed unit coolers."""
    p = Plan()
    try:
        p.wings = SH.wings(s)
    except SH.ShapeError as ex:
        p.message = u"{0}".format(ex)
        return p
    if not p.wings:
        p.message = u"Enter the number of doors and the clear depth."
        return p
    w = p.wings[0]
    p.door_n, p.panel_t = sum(x.door_n for x in p.wings), w.t
    p.clear_w, p.clear_d, p.ext_w, p.ext_d = w.clear_len, w.clear_d, w.length, w.depth
    p.height = s.SelectedCeilingHeight.height_ft
    p.bank_u0, p.bank_w = w.bank0, w.bank_w
    for k, x in enumerate(p.wings):
        _plan_wing(p, s, x, sel, k)
    p.aisle_in = min(x.aisle_in for x in p.wings)
    p.evap_wall = w.evap_wall
    p.ok = True
    return p


def side_wall_rect(w, wall):
    return Rect(0, 0, w.t, w.depth) if wall == "Left" else Rect(w.length - w.t, 0, w.length, w.depth)


def back_row(w, s):
    """(a0, a1) of the back wall free for shelving."""
    return w.back_inside(BACK_SHELF_CORNER_FT if s.AddBackShelving else 0.0)


EVAP_RESERVE_FT = 2.5       # of the aisle's length at the end wall a unit cooler hangs on: the unit and a gap


def aisle_band(w, s):
    """(b0, b1) of wing w's aisle as designed: from the door shelving to the back shelving."""
    b0 = w.t
    if s.AddDoorShelving:
        b0 += DOOR_LIGHT_DEPTH_FT + s.get_door_shelf_spec()[0] / 12.0
    b1 = w.depth - w.t
    if s.AddBackShelving:
        b1 -= BACK_SHELF_GAP_FT + BACK_SHELF_DEPTH_FT
    return b0, b1


def light_points(w, spacing, s=None):
    """[(a, b)] of wing w's ceiling lights as arranged (arrange.py; none taken out), see light_refs."""
    return [pt for _k, pt in light_refs(w, spacing, s)]


def light_refs(w, spacing, s=None):
    """[(key, (a, b))] of wing w's ceiling lights, in rows along the doors over the aisle of design s (the whole depth
    without one); the corner square is lit by wing 1."""
    from walkincooler.viewmodel import compute_light_offsets   # light: no Revit needed
    r = w.beyond()
    band, run, span = None, 4.5, None
    if s is not None:
        from walkincooler.viewmodel import light_length
        b0, b1 = aisle_band(w, s)
        band, run = (b0 - r.v0, b1 - r.v0), light_length(s) + 0.5
        side = evap_side(w) if getattr(s, "AddEquipment", True) else None
        if side:                                # the row stops short of the unit cooler on that end wall
            span = (EVAP_RESERVE_FT, r.w) if side == "Left" else (0.0, r.w - EVAP_RESERVE_FT)
    pts = [(r.u0 + x, r.v0 + y)
           for x, y in compute_light_offsets(round(r.w, 7), round(r.d, 7), spacing, band, run, span)]
    if s is None:
        return [(AR.ref("light", w.i, i), pt) for i, pt in enumerate(pts)]
    return AR.arranged(s, "light", w.i, pts)


def evap_side(w):
    """The end wall the unit coolers of wing w hang on, blowing along the wing: never over the entry door, and not over
    the glass doors of the other wing. None: only the back wall is left."""
    if w.corner is None:
        return "Right" if w.entry != "Right" else "Left"
    if w.entry != w.far:
        return w.far
    return w.corner if w.inside else None


def _plan_wing(p, s, w, sel, k):
    """Add wing w (the k-th) to Plan p, worked out in its own frame."""
    t, ln, dp = w.t, w.length, w.depth
    turned = w.A[0] == 0.0                # its door wall runs along v
    tag = u"" if w.corner is None else u", wing {0}".format(k + 1)

    def add(key, kind, r, label, section=None, **extra):
        p.items.append(Item(key, kind, w.rect_uv(r), label, section, wing=k, **extra))

    # walls (exterior faces at 0 / length / depth)
    for wall in w.end_walls():
        add("wall_" + wall.lower(), "wall", side_wall_rect(w, wall),
            u"{0} wall".format(wall) if w.corner is None else u"End wall" + tag, "box")
    (f0, f1), (b0, b1) = w.front_span(), w.back_line()
    h = 0.5 * t
    add("wall_back", "wall", Rect(b0 - h, dp - t, b1 + h, dp), u"Back wall" + tag, "box")
    f0, f1 = f0 if w.corner == "Left" and w.inside else t, f1 if w.corner == "Right" and w.inside else ln - t
    add("wall_front", "wall", Rect(f0, 0, w.bank0, t), u"Front wall (jamb)", "box")
    add("wall_front", "wall", Rect(w.bank1, 0, f1, t), u"Front wall (jamb)", "box")
    if w.corner and w.inside and k == 0:  # the post at the inner corner
        a = w.other_d - t if w.corner == "Left" else ln - w.other_d
        add("wall_front", "wall", Rect(a, 0, a + t, t), u"Corner panel", "box")
    if w.corner and not w.inside and k == 0:
        a = 0.0 if w.corner == "Left" else ln - t
        add("wall_front", "wall", Rect(a, 0, a + t, t), u"Corner panel", "box")
    if w.cave:
        a, d = w.cave
        add("wall_front", "wall", Rect(a - h, t, a + h, dp - t), u"Beer cave partition", "box")
        if d is not None:
            add("doors", "door", Rect(d - SIDE_DOOR_W_FT / 2, 0, d + SIDE_DOOR_W_FT / 2, t),
                u"Beer cave customer door, 36\"", "doors", hinge_left=True)
    # display doors
    door_w = s.SelectedDoorSize.width_ft
    u = w.bank0 + s.FrameExtraFt / 2.0
    for i in range(w.door_n):
        add("doors", "door", Rect(u + w.door_off(i, door_w), 0, u + w.door_off(i + 1, door_w), t),
            (u"Access door, 36\" ({0})" if i == w.access_k else u"Display door {0}").format(i + 1) + tag, "doors",
            hinge_left=True)
    add("doors", "mullions", Rect(w.bank0, 0, w.bank1, t), u"Door bank" + tag, "doors")

    # entry door
    if w.entry:
        u0 = 0.0 if w.entry == "Left" else ln - t
        add("entry", "entry", Rect(u0, w.entry_b - SIDE_DOOR_W_FT / 2, u0 + t, w.entry_b + SIDE_DOOR_W_FT / 2),
            u"Entry door ({0})".format(w.entry.lower() + u" wall" if w.corner is None else u"end of wing {0}".format(k + 1)),
            "doors", wall=w.entry)

    # Camshelving behind each door
    front_v = t + DOOR_LIGHT_DEPTH_FT
    shelf_back_v = front_v
    if s.AddDoorShelving:
        dep, length, _h, code = s.get_door_shelf_spec()
        dep_ft, len_ft = dep / 12.0, length / 12.0
        for i in range(w.door_n):
            if AR.taken_out(s, AR.ref("camshelf", k, i)):
                continue
            cu = u + 0.5 * (w.door_off(i, door_w) + w.door_off(i + 1, door_w))
            add(AR.ref("camshelf", k, i), "shelf", Rect(cu - len_ft / 2, front_v, cu + len_ft / 2, front_v + dep_ft),
                u"Camshelving {0}".format(code) + (u" on casters: rolls clear of the access door"
                                                   if i == w.access_k else u""), "shelving")
        shelf_back_v = front_v + dep_ft
        p.lowest_shelf_in = CAMSHELF_BOTTOM_IN

    # back-wall wire shelving
    back_front_v = dp - t
    if s.AddBackShelving:
        r0, r1 = back_row(w, s)
        count = int(max(0.0, r1 - r0 - 0.5) // BACK_SHELF_LEN_FT)
        if count:
            u0 = r0 + (r1 - r0 - count * BACK_SHELF_LEN_FT) / 2.0
            v1 = dp - t - BACK_SHELF_GAP_FT
            mids = [(u0 + (i + 0.5) * BACK_SHELF_LEN_FT, v1 - 0.5 * BACK_SHELF_DEPTH_FT) for i in range(count)]
            for key, (cu_, _cv) in AR.arranged(s, "shelf", k, mids):
                add(key, "shelf", Rect(cu_ - 0.5 * BACK_SHELF_LEN_FT, v1 - BACK_SHELF_DEPTH_FT,
                                       cu_ + 0.5 * BACK_SHELF_LEN_FT, v1),
                    u"Wire shelving (back wall{0})".format(tag), "shelving")
            back_front_v = v1 - BACK_SHELF_DEPTH_FT
            if p.lowest_shelf_in is None:
                p.lowest_shelf_in = 6.0

    # aisle between the rows
    a0 = shelf_back_v if s.AddDoorShelving else t
    w.aisle_in = (back_front_v - a0) * 12.0
    w.aisle = aisle_rect(w, s, a0, back_front_v)
    add("aisle", "aisle", w.aisle, u"Aisle" + tag, "box", aisle_in=w.aisle_in)

    # ceiling lights
    if s.AddLights:
        from walkincooler.viewmodel import light_length, light_lumens, light_spacing
        half = light_length(s) / 2.0
        for key, (x, y) in light_refs(w, light_spacing(s), s):
            p.lights.append(w.to_uv(x, y))
            add(key, "light", Rect(x - half, y - 0.25, x + half, y + 0.25),
                u"Vapor-tight light, {0:,.0f} lm".format(light_lumens(s)), "lighting")

    # proposed unit cooler(s): on the end wall without the entry door blowing along the wing, or on the back wall
    # above the shelving blowing toward the doors (loadcalc.select_evaporators decides by fit and air throw)
    w.evap_wall, w.evap_n = None, 0
    if sel is None or sel.evaporator is None:
        return
    e = sel.evaporator
    w_ft, d_ft = e.w_in / 12.0, e.d_in / 12.0
    n, where = sel.evap_wings[k] if sel.evap_wings else (sel.evap_count, sel.evap_wall)
    clr = C.EVAP_BACK_CLEAR_IN / 12.0
    wall = "Back" if where == "back" else (evap_side(w) or "Back")
    w.evap_wall, w.evap_n = wall, n
    for j in range(n):
        key = AR.ref("evap", k, j)
        dx, dy = AR.offset(s, key)
        if wall == "Back":
            r0, r1 = w.back_inside()
            uc = r0 + (r1 - r0) * (j + 1.0) / (n + 1.0) + dx
            r = Rect(uc - w_ft / 2, dp - t - clr - d_ft, uc + w_ft / 2, dp - t - clr)
            throw = Rect(uc - 0.05, max(t, r.v0 - e.throw_ft), uc + 0.05, r.v0)
        else:
            vc = t + w.clear_d * (j + 1.0) / (n + 1.0) + dy
            if wall == "Right":
                r = Rect(ln - t - clr - d_ft, vc - w_ft / 2, ln - t - clr, vc + w_ft / 2)
                throw = Rect(max(t, r.u0 - e.throw_ft), vc - 0.05, r.u0, vc + 0.05)
            else:
                r = Rect(t + clr, vc - w_ft / 2, t + clr + d_ft, vc + w_ft / 2)
                throw = Rect(r.u1, vc - 0.05, min(ln - t, r.u1 + e.throw_ft), vc + 0.05)
        add(key, "evap", r, u"Unit cooler {0} (proposed)".format(e.model) + tag, "refrigeration", wall=wall)
        add(key, "throw", throw, u"Air throw", "refrigeration", vertical=(wall == "Back") != turned)


def aisle_rect(w, s, a0, a1):
    """Local Rect of wing w's aisle, b from a0 to a1; in the corner it ends at the other wing's shelving."""
    c = w.t
    if w.corner and w.inside and s.AddBackShelving:
        c += BACK_SHELF_GAP_FT + BACK_SHELF_DEPTH_FT
    elif w.corner and not w.inside and s.AddDoorShelving:
        c += DOOR_LIGHT_DEPTH_FT + s.get_door_shelf_spec()[0] / 12.0
    u0, u1 = w._ends(c, w.t)
    return Rect(u0, a0, u1, a1)


# ---------------------------------------------------------------------------
# Bridge to the engine
# ---------------------------------------------------------------------------
def box_design(s, plan):
    """loadcalc.BoxDesign for the planned cooler and the window's refrigeration settings."""
    ws = plan.wings
    walls = dict(front=s.SelectedFrontExposure.key, back=s.SelectedBackExposure.key,
                 left=s.SelectedSideExposure.key, right=s.SelectedSideExposure.key)
    n_lights = len(plan.lights)
    door_lights = (plan.door_n + len(ws)) if s.AddDoorLights else 0
    light_w = n_lights * C.BOX_LIGHT_W + door_lights * C.DOOR_LIGHT_W
    shape = {}
    if plan.is_l:
        spaces = []
        for w, part in zip(ws, SH.share(ws)):
            b0, b1 = w.back_inside()
            spaces.append(LC.WingSpace(w.clear_len, w.clear_d, b1 - b0, part, evap_side(w) is not None,
                                       evap_side(w) == w.corner))
        shape = dict(wings=spaces, floor_area=SH.area(SH.outline(ws, plan.panel_t)), wall_len=SH.wall_lengths(ws))
    return LC.BoxDesign(
        plan.clear_w, plan.clear_d, plan.height, s.SelectedBoxType.key,
        panel_in=s.SelectedPanelThickness.thickness_in,
        floor_insulated=bool(s.FloorInsulated),
        walls=walls, ceiling=s.SelectedCeilingExposure.key, floor=s.SelectedFloorExposure.key,
        exterior_f=_num(s.ExteriorDesignF, 95.0), roof_ambient_f=_num(s.RoofAmbientF, 105.0),
        inflow_f=(s.SelectedFrontExposure.temp_f if s.SelectedFrontExposure.temp_f is not None
                  else _num(s.ExteriorDesignF, 95.0)),
        usage=s.SelectedUsage.key, product=s.SelectedProduct.key,
        light_w=light_w if light_w > 0 else None, light_hours=_num(s.LightHours, 24.0),
        display_doors=plan.door_n, door_w_in=s.SelectedDoorSize.width_in, door_h_in=s.SelectedDoorSize.height_in,
        entry_doors=1 if any(w.entry for w in ws) else 0,
        safety=_num(s.SafetyPct, 10.0) / 100.0, max_evaporators=int(_num(s.MaxEvaporators, 2)), **shape
    )


def counts(s, plan):
    """Electrical item counts the layout fixes (box lights, door lights, outlets)."""
    from walkincooler.viewmodel import outlet_count
    door_lights = (plan.door_n + len(plan.wings)) if s.AddDoorLights else 0
    outlets = sum(outlet_count(w.door_n + 1, s.get_parsed_lights_per_outlet()) for w in plan.wings) \
        if (door_lights and s.AddDoorOutlets) else 0
    return dict(box_lights=len(plan.lights), door_lights=door_lights, box_outlets=outlets)


def facts(s, plan):
    return R.Facts(
        box_lights=len(plan.lights) if s.AddLights else 0,
        light_lumens=getattr(s.SelectedLightingFamily, "lumens", None),
        light_watts=getattr(s.SelectedLightingFamily, "watts", None),
        light_auto_off=True,
        thermometer=None,
        lowest_shelf_in=plan.lowest_shelf_in,
        min_aisle_in=plan.aisle_in,
        floor_finish_ok=True, coved_base=None,
        glass_panes=None,
        refrigerant=s.SelectedRefrigerant.key,
        roof_found=None,
    )
