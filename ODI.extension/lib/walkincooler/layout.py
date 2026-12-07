# -*- coding: utf-8 -*-
"""Plan of a walk-in cooler as data, from the window's settings: what the plan view draws and what the engine checks.

Frame (feet), as builder.CoolerFrame: u along the door (front) wall from the exterior left face, v from the exterior
front face toward the back. The numbers follow builder.compute_cooler_dims; shelving / light positions are the
builder's rules, approximated where the model measures a family (back-wall wire shelving, door strip lights).

Also the bridge to the engine: box_design(settings, plan) -> loadcalc.BoxDesign, facts(settings, plan) -> rules.Facts.
Pure Python (IronPython 2.7 / CPython 3): settings is any object with the view model's attributes.
"""

import re

from walkincooler import catalog as C
from walkincooler import loadcalc as LC
from walkincooler import rules as R

SIDE_DOOR_W_FT = 3.0              # walk-in entry door leaf (36")
DOOR_LIGHT_DEPTH_FT = 6.1 / 12.0  # inner panel face to the front of the Camshelving (mullion + strip light + gap)
BACK_SHELF_DEPTH_FT = 2.0         # EGL open wire shelving (typ.; the model measures the family)
BACK_SHELF_LEN_FT = 4.0
BACK_SHELF_GAP_FT = 0.08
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

    def item(self, key):
        for it in self.items:
            if it.key == key:
                return it
        return None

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
    """Plan for settings s (view model attributes). sel: loadcalc.Selection, for the proposed unit cooler."""
    from walkincooler.viewmodel import compute_light_offsets, door_shelf_length_in   # light: no Revit needed

    p = Plan()
    door_n = s.get_parsed_door_count()
    clear_d = s.get_parsed_clear_depth_ft()
    if not door_n or not clear_d or s.SelectedDoorSize is None:
        p.message = u"Enter the number of doors and the clear depth."
        return p
    t = s.SelectedPanelThickness.thickness_ft
    door_w = s.SelectedDoorSize.width_ft
    fe = s.FrameExtraFt
    bank_w = door_n * door_w + fe
    hinge = s.SelectedHingeSide
    keep = getattr(s, "keep_door_layout", None) or {}
    left = keep.get("left") if keep.get("left") is not None else hinge.left_ft
    right = hinge.right_ft
    if keep.get("left") is not None and keep.get("old_clear_w"):
        r2 = keep["old_clear_w"] - bank_w - left
        if r2 >= 0.5:
            right = r2
    clear_w = bank_w + left + right
    ext_w, ext_d = clear_w + 2 * t, clear_d + 2 * t
    p.door_n, p.panel_t, p.clear_w, p.clear_d, p.ext_w, p.ext_d = door_n, t, clear_w, clear_d, ext_w, ext_d
    p.height = s.SelectedCeilingHeight.height_ft
    p.bank_u0, p.bank_w = t + left, bank_w
    add = p.items.append

    # walls (exterior faces at 0 / ext_w / ext_d)
    add(Item("wall_left", "wall", Rect(0, 0, t, ext_d), u"Left wall", "box"))
    add(Item("wall_right", "wall", Rect(ext_w - t, 0, ext_w, ext_d), u"Right wall", "box"))
    add(Item("wall_back", "wall", Rect(0, ext_d - t, ext_w, ext_d), u"Back wall", "box"))
    add(Item("wall_front", "wall", Rect(t, 0, t + left, t), u"Front wall (jamb)", "box"))
    add(Item("wall_front", "wall", Rect(t + left + bank_w, 0, ext_w - t, t), u"Front wall (jamb)", "box"))
    # display doors
    u = t + left + fe / 2.0
    for i in range(door_n):
        add(Item("doors", "door", Rect(u + i * door_w, 0, u + (i + 1) * door_w, t),
                 u"Display door {0}".format(i + 1), "doors", hinge_left=True))
    add(Item("doors", "mullions", Rect(t + left, 0, t + left + bank_w, t), u"Door bank", "doors"))

    # entry (side) door
    sd = s.SelectedSideDoor
    if sd is not None and sd.wall in ("Left", "Right"):
        v = ext_d / 2.0
        if keep.get("side_door_v") is not None:
            v = min(max(keep["side_door_v"], t + 1.5), ext_d - t - 1.5)
        u0 = 0.0 if sd.wall == "Left" else ext_w - t
        add(Item("side_door", "entry", Rect(u0, v - SIDE_DOOR_W_FT / 2, u0 + t, v + SIDE_DOOR_W_FT / 2),
                 u"Entry door ({0} wall)".format(sd.wall.lower()), "doors", wall=sd.wall))

    # Camshelving behind each door
    front_v = t + DOOR_LIGHT_DEPTH_FT
    shelf_back_v = front_v
    if s.AddDoorShelving:
        dep, length, _h, code = s.get_door_shelf_spec()
        dep_ft, len_ft = dep / 12.0, length / 12.0
        for i in range(door_n):
            cu = u + (i + 0.5) * door_w
            add(Item("door_shelving", "shelf", Rect(cu - len_ft / 2, front_v, cu + len_ft / 2, front_v + dep_ft),
                     u"Camshelving {0}".format(code), "shelving"))
        shelf_back_v = front_v + dep_ft
        p.lowest_shelf_in = CAMSHELF_BOTTOM_IN

    # back-wall wire shelving
    back_front_v = ext_d - t
    if s.AddBackShelving:
        usable = max(0.0, clear_w - 0.5)
        count = int(usable // BACK_SHELF_LEN_FT)
        if count:
            total = count * BACK_SHELF_LEN_FT
            u0 = t + (clear_w - total) / 2.0
            v1 = ext_d - t - BACK_SHELF_GAP_FT
            for i in range(count):
                add(Item("back_shelving", "shelf", Rect(u0 + i * BACK_SHELF_LEN_FT, v1 - BACK_SHELF_DEPTH_FT,
                                                       u0 + (i + 1) * BACK_SHELF_LEN_FT, v1),
                         u"Wire shelving (back wall)", "shelving"))
            back_front_v = v1 - BACK_SHELF_DEPTH_FT
            if p.lowest_shelf_in is None:
                p.lowest_shelf_in = 6.0

    # aisle between the rows
    a0 = shelf_back_v if s.AddDoorShelving else t
    p.aisle_in = (back_front_v - a0) * 12.0
    add(Item("aisle", "aisle", Rect(t, a0, ext_w - t, back_front_v), u"Aisle", "box"))

    # ceiling lights
    if s.AddLights:
        for (x, y) in compute_light_offsets(clear_w, clear_d, s.SelectedLightSpacing.spacing_ft):
            p.lights.append((t + x, t + y))
            add(Item("lights", "light", Rect(t + x - 2.0, t + y - 0.25, t + x + 2.0, t + y + 0.25),
                     u"Vapor-tight light", "lighting"))

    # proposed unit cooler(s): on the side wall without the entry door blowing along the box, or on the back wall
    # above the shelving blowing toward the doors (loadcalc.select_evaporators decides by fit and air throw)
    if sel is not None and sel.evaporator is not None:
        e = sel.evaporator
        w_ft, d_ft = e.w_in / 12.0, e.d_in / 12.0
        n = sel.evap_count
        clr = C.EVAP_BACK_CLEAR_IN / 12.0
        wall = "Back" if sel.evap_wall == "back" else ("Right" if (sd is None or sd.wall != "Right") else "Left")
        p.evap_wall = wall
        for k in range(n):
            if wall == "Back":
                uc = t + clear_w * (k + 1.0) / (n + 1.0)
                r = Rect(uc - w_ft / 2, ext_d - t - clr - d_ft, uc + w_ft / 2, ext_d - t - clr)
                throw = Rect(uc - 0.05, max(t, r.v0 - e.throw_ft), uc + 0.05, r.v0)
                add(Item("evaporator", "evap", r, u"Unit cooler {0} (proposed)".format(e.model), "refrigeration"))
                add(Item("evaporator", "throw", throw, u"Air throw", "refrigeration", vertical=True))
                continue
            vc = t + clear_d * (k + 1.0) / (n + 1.0)
            if wall == "Right":
                r = Rect(ext_w - t - C.EVAP_BACK_CLEAR_IN / 12.0 - d_ft, vc - w_ft / 2,
                         ext_w - t - C.EVAP_BACK_CLEAR_IN / 12.0, vc + w_ft / 2)
                throw = Rect(max(t, r.u0 - e.throw_ft), vc - 0.05, r.u0, vc + 0.05)
            else:
                r = Rect(t + C.EVAP_BACK_CLEAR_IN / 12.0, vc - w_ft / 2,
                         t + C.EVAP_BACK_CLEAR_IN / 12.0 + d_ft, vc + w_ft / 2)
                throw = Rect(r.u1, vc - 0.05, min(ext_w - t, r.u1 + e.throw_ft), vc + 0.05)
            add(Item("evaporator", "evap", r, u"Unit cooler {0} (proposed)".format(e.model), "refrigeration"))
            add(Item("evaporator", "throw", throw, u"Air throw", "refrigeration"))
    p.ok = True
    return p


# ---------------------------------------------------------------------------
# Bridge to the engine
# ---------------------------------------------------------------------------
def box_design(s, plan):
    """loadcalc.BoxDesign for the planned cooler and the window's refrigeration settings."""
    walls = dict(front=s.SelectedFrontExposure.key, back=s.SelectedBackExposure.key,
                 left=s.SelectedSideExposure.key, right=s.SelectedSideExposure.key)
    n_lights = len(plan.lights)
    door_lights = (plan.door_n + 1) if s.AddDoorLights else 0
    light_w = n_lights * C.BOX_LIGHT_W + door_lights * C.DOOR_LIGHT_W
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
        entry_doors=1 if (s.SelectedSideDoor is not None and s.SelectedSideDoor.wall) else 0,
        safety=_num(s.SafetyPct, 10.0) / 100.0, max_evaporators=int(_num(s.MaxEvaporators, 2)),
    )


def counts(s, plan):
    """Electrical item counts the layout fixes (box lights, door lights, outlets)."""
    from walkincooler.viewmodel import outlet_count
    door_lights = (plan.door_n + 1) if s.AddDoorLights else 0
    outlets = outlet_count(door_lights, s.get_parsed_lights_per_outlet()) if (door_lights and s.AddDoorOutlets) else 0
    return dict(box_lights=len(plan.lights), door_lights=door_lights, box_outlets=outlets)


def facts(s, plan):
    return R.Facts(
        box_lights=len(plan.lights) if s.AddLights else 0,
        light_auto_off=True,
        thermometer=None,
        lowest_shelf_in=plan.lowest_shelf_in,
        min_aisle_in=plan.aisle_in,
        floor_finish_ok=True, coved_base=None,
        glass_panes=None,
        refrigerant=s.SelectedRefrigerant.key,
        roof_found=None,
    )
