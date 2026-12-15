# -*- coding: utf-8 -*-
"""Restroom rules, checked on a sprites.Scene.

The same rules judge a planned layout (inside the optimizer) and a restroom read back from the Revit
model (real bounding boxes: your own families, items moved by hand), so an edited room is checked exactly
like a new one. Each rule is an object with `ref` and `run(scene)` returning Check objects; RULES at the
bottom is the rule set, in the order the dialog lists failures.

Geometry here is plain tuples (u0, v0, u1, v1), inches.
"""

import math

from adarestroom import catalog as C
from adarestroom import sprites as S


class Check(object):
    def __init__(self, ok, ref, text, severity="fail", keys=(), zone=None):
        self.zone = zone                 # owner of the clearance zone the result is about ('door' for the door's)
        self.ok = bool(ok)
        self.ref = ref
        self.text = text
        self.severity = "info" if severity == "info" else ("ok" if ok else severity)
        self.keys = tuple(keys)          # sprites the result is about (for edit: keep / move them)

    @property
    def Symbol(self):
        if self.severity == "info":
            return u"i"
        return u"✓" if self.ok else (u"!" if self.severity == "warn" else u"✗")

    @property
    def Display(self):
        return u"{0}  {1}  ({2})".format(self.Symbol, self.text, self.ref)

    def __repr__(self):
        return "<Check {0} {1}>".format(self.severity, self.text)


# ---------------------------------------------------------------------------
# Geometry helpers
# ---------------------------------------------------------------------------
TOL = 0.01


def overlaps(a, b, tol=TOL):
    return a[0] < b[2] - tol and b[0] < a[2] - tol and a[1] < b[3] - tol and b[1] < a[3] - tol


def inside(r, W, D, tol=TOL):
    return r[0] >= -tol and r[1] >= -tol and r[2] <= W + tol and r[3] <= D + tol


def dist_to_point(r, u, v):
    du = max(r[0] - u, 0.0, u - r[2])
    dv = max(r[1] - v, 0.0, v - r[3])
    return math.sqrt(du * du + dv * dv)


def quadrant_hits(hinge, leaf, sign_a, sign_b, r):
    """True if rect r intersects the quarter disc a door leaf sweeps."""
    hu, hv = hinge
    qu0, qu1 = sorted((hu, hu + sign_a * leaf))
    qv0, qv1 = sorted((hv, hv + sign_b * leaf))
    cu0, cu1 = max(r[0], qu0), min(r[2], qu1)
    cv0, cv1 = max(r[1], qv0), min(r[3], qv1)
    if cu0 >= cu1 - TOL or cv0 >= cv1 - TOL:
        return False
    return dist_to_point((cu0, cv0, cu1, cv1), hu, hv) < leaf - TOL


def swing_hits(door, r):
    return door["swing"] == "in" and quadrant_hits(door["hinge"], door["leaf"], door["quad"][0], door["quad"][1], r)


def behind_leaf_gap(door, body):
    """Distance from an in-swing leaf standing open 90 degrees to a body behind it (hinge side), or None
    when the body is not behind the leaf."""
    if door is None or door["swing"] != "in" or body is None:
        return None
    a, b = (0, 1) if door["wall"] in ("front", "back") else (1, 0)      # a: along the door wall, b: into the room
    h, sign = door["hinge"], door["quad"]
    b0, b1 = sorted((h[b], h[b] + sign[b] * door["leaf"]))
    if body[b] >= b1 - TOL or body[b + 2] <= b0 + TOL:
        return None
    gap = h[a] - body[a + 2] if sign[a] > 0 else body[a] - h[a]
    return gap if -TOL <= gap < C.LEAF_ALCOVE else None


def wall_len(wall, W, D):
    return W if wall in ("back", "front") else D


def solid(inst):
    """Body that takes floor / wall room: ceiling and exterior items don't."""
    return inst.body is not None and inst.kind not in (S.CEILING, S.EXTERIOR)


# ---------------------------------------------------------------------------
# Rule kinds
# ---------------------------------------------------------------------------
class Rule(object):
    """fixed: the result depends on the products and settings only, never on the room size or where things
    stand (or it only warns): the size search leaves it to the full check of its result."""
    ref = ""
    fixed = False

    def run(self, sc):
        return []


class Fit(Rule):
    """The engine found a place for every item; every body is inside the room."""
    ref = "fit"

    def run(self, sc):
        out = []
        drop = getattr(sc.cfg, "acc_drop", ())
        for k in sc.placement_failures:
            name = C.ACC[k].Label if k in C.ACC else {"lav": u"the lavatory", "urinal": u"the urinal"}.get(k, k)
            if k in drop:
                out.append(Check(False, "fit", u"Left out: no wall space for {0} (set to drop rather than grow "
                                               u"the room)".format(name), "warn", (k,)))
            else:
                out.append(Check(False, "fit", u"No wall space for {0}".format(name), keys=(k,)))
        bad = [i.key for i in sc.insts if solid(i) and not inside(i.body, sc.W, sc.D)]
        out.append(Check(not bad, "fit", u"All fixtures fit in the room" if not bad else
                         u"Outside room: {0}".format(", ".join(bad)), keys=bad))
        return out


class Spec(Rule):
    """A property of the chosen product (seat height, rim...), from the sprite or the model."""

    fixed = True

    def __init__(self, key, ref, text, getter, lo=None, hi=None):
        self.key, self.ref, self.text, self.getter, self.lo, self.hi = key, ref, text, getter, lo, hi

    def run(self, sc):
        i = sc.get(self.key)
        if i is None:
            return []
        v = self.getter(sc, i)
        if v is None:
            return []
        ok = (self.lo is None or v >= self.lo - TOL) and (self.hi is None or v <= self.hi + TOL)
        return [Check(ok, self.ref, self.text.format(v=v), keys=(self.key,))]


class ZoneInRoom(Rule):
    """Every zone a sprite carries lies inside the room."""
    ref = "ADA 604.3.1 / 305.3"

    def run(self, sc):
        out = []
        for i, z, r in sc.zone_rects():
            if i.key == "wc":
                out.append(Check(inside(r, sc.W, sc.D), "ADA 604.3.1", u'WC clearance 60" x 56" inside room',
                                 keys=("wc",), zone="wc"))
        return out


class KeepClear(Rule):
    """No body inside a keep-clear zone except sprites that list the zone (ADA 604.3.2)."""
    ref = "ADA 604.3.2"

    def run(self, sc):
        out = []
        for i, z, r in sc.zone_rects((S.KEEP_CLEAR,)):
            bad = [o.key for o in sc.insts if o is not i and solid(o) and z.name not in o.spr.allowed_in
                   and overlaps(o.body_open, r)]
            out.append(Check(not bad, z.ref if z.name != "wc_clear" else "ADA 604.3.2",
                             u"WC clearance free of other fixtures" if not bad else
                             u"WC clearance blocked by: {0}".format(", ".join(bad)), keys=bad, zone=i.key))
        return out


class FloorSpaces(Rule):
    """Clear floor spaces inside the room, free of fixture bodies (they may overlap other zones)."""

    def run(self, sc):
        out = []
        for i, z, r in sc.zone_rects((S.FLOOR_SPACE,)):
            if i.key == "baby":
                continue                       # its own rule (ADA 902)
            bl = [o.key for o in sc.insts if o is not i and solid(o) and (o.kind == S.FIXTURE or o.key == "baby")
                  and overlaps(o.body_open, r)]
            inr = inside(r, sc.W, sc.D)
            label = {"lav": u'Lavatory 30" x 48" clear floor (forward approach)',
                     "urinal": u'Urinal 30" x 48" clear floor'}.get(i.key, z.label)
            out.append(Check(inr and not bl, z.ref, label + (u" blocked by " + ", ".join(bl) if bl else u"") +
                             (u"" if inr else u" - outside room"), keys=(i.key,) + tuple(bl), zone=i.key))
        return out


class GrabBars(Rule):
    """ADA 604.5 / 609: bar extents measured from the WC, heights."""

    def run(self, sc):
        wc, gs, gr = sc.get("wc"), sc.get("grab_side"), sc.get("grab_rear")
        out = []
        if wc is None:
            return out
        cl = wc.along
        if gs is not None:
            s0, s1 = gs.along - gs.w / 2.0, gs.along + gs.w / 2.0
            out.append(Check(gs.w >= C.SIDE_BAR_LEN - 0.5, "ADA 604.5.1",
                             u'Side grab bar {0:g}" long (42" min)'.format(round(gs.w, 1)), keys=("grab_side",)))
            out.append(Check(s0 <= C.SIDE_BAR_START_MAX + TOL and s1 >= C.SIDE_BAR_END_MIN - TOL, "ADA 604.5.1",
                             u'Side grab bar from {0:g}" to {1:g}" off rear wall (12" max / 54" min)'.format(round(s0, 1), round(s1, 1)), keys=("grab_side",)))
            out.append(Check(s1 <= sc.D + TOL, "ADA 604.5.1", u'Side wall long enough for the 42" grab bar',
                             keys=("grab_side",)))
            out.append(Check(C.GRAB_TOP_MIN - TOL <= gs.z1 <= C.GRAB_TOP_MAX + TOL, "ADA 609.4",
                             u'Side grab bar {0:g}" AFF to top (33"-36")'.format(round(gs.z1, 1)), keys=("grab_side",)))
        else:
            out.append(Check(False, "ADA 604.5.1", u"Side grab bar missing", keys=("grab_side",)))
        if gr is not None:
            r0, r1 = gr.along - gr.w / 2.0, gr.along + gr.w / 2.0
            out.append(Check(gr.w >= C.REAR_BAR_LEN - 0.5, "ADA 604.5.2",
                             u'Rear grab bar {0:g}" long (36" min)'.format(round(gr.w, 1)), keys=("grab_rear",)))
            out.append(Check(C.GRAB_TOP_MIN - TOL <= gr.z1 <= C.GRAB_TOP_MAX + TOL, "ADA 609.4",
                             u'Rear grab bar {0:g}" AFF to top (33"-36")'.format(round(gr.z1, 1)), keys=("grab_rear",)))
            out.append(Check(r0 <= cl - C.REAR_BAR_WALL_SIDE + TOL and r1 >= cl + C.REAR_BAR_OPEN_SIDE - TOL,
                             "ADA 604.5.2", u'Rear grab bar {0:g}" to the wall side / {1:g}" to the open side of WC CL (12" / 24" min)'.format(
                                 round(cl - r0, 1), round(r1 - cl, 1)),
                             keys=("grab_rear",)))
        else:
            out.append(Check(False, "ADA 604.5.2", u"Rear grab bar missing", keys=("grab_rear",)))
        bars = [b for b in (gs, gr) if b is not None]
        bad = []
        for it in sc.insts:
            if it.kind != S.ACCESSORY or it.key.startswith("grab"):
                continue
            for g in bars:
                if it.wall != g.wall:
                    continue
                if it.along + it.w / 2.0 <= g.along - g.w / 2.0 or it.along - it.w / 2.0 >= g.along + g.w / 2.0:
                    continue
                if not (it.z1 <= g.z0 - C.GRAB_BELOW_CLEAR + TOL or it.z0 >= g.z1 + C.GRAB_ABOVE_CLEAR - TOL):
                    bad.append(it.key)
        out.append(Check(not bad, "ADA 609.3", u'1-1/2" below / 12" above grab bars clear' if not bad else
                         u"Too close to grab bar: {0}".format(", ".join(sorted(set(bad)))), keys=bad))
        return out


class ToiletPaper(Rule):
    fixed = True

    def run(self, sc):
        wc, tp = sc.get("wc"), sc.get("tp")
        if wc is None or tp is None:
            return [Check(False, "ADA 604.7", u"Toilet paper dispenser missing", keys=("tp",))] if wc else []
        front = tp.along - wc.d
        return [Check(C.TP_FRONT_MIN - TOL <= front <= C.TP_FRONT_MAX + TOL, "ADA 604.7",
                      u'Toilet paper {0:g}" in front of WC (7"-9")'.format(round(front, 2)), keys=("tp",)),
                Check(C.TP_OUTLET_MIN <= tp.z0 <= C.TP_OUTLET_MAX, "ADA 604.7",
                      u'Toilet paper outlet {0:g}" AFF (15"-48")'.format(tp.z0), keys=("tp",))]


class FixtureSpacing(Rule):
    """IPC 405.3.1: fixture CL 15" min to a side wall, 30" min c-c on the same wall."""
    ref = "IPC 405.3.1"

    def run(self, sc):
        fx = [i for i in sc.fixtures() if i.wall and not i.other]
        bad, keys = [], []
        for it in fx:
            L_ = wall_len(it.wall, sc.W, sc.D)
            side = min(it.along, L_ - it.along)
            if side < C.FIXTURE_SIDE_MIN - TOL:
                bad.append(u"{0} {1:g}\" to wall".format(it.key, round(side, 2)))
                keys.append(it.key)
        for a in range(len(fx)):
            for b in range(a + 1, len(fx)):
                p, q = fx[a], fx[b]
                if p.wall == q.wall and abs(p.along - q.along) < C.FIXTURE_CC_MIN - TOL:
                    bad.append(u"{0}-{1} {2:g}\" c-c".format(p.key, q.key, round(abs(p.along - q.along), 2)))
                    keys += [p.key, q.key]
        return [Check(not bad, self.ref, u'Fixtures 15" min to walls, 30" min c-c' if not bad else
                      u"Fixture spacing: " + "; ".join(bad), keys=keys)]


class Mirror(Rule):
    def run(self, sc):
        m = sc.get("mirror")
        if m is None:
            return []
        out = [Check(m.z0 <= C.MIRROR_OVER_LAV_MAX + TOL, "ADA 603.3",
                     u'Mirror bottom {0:g}" AFF over lavatory (40" max)'.format(m.z0), keys=("mirror",))]
        if getattr(sc.cfg, "mirror_privacy", False):
            bad = mirror_faces_door(sc)
            out.append(Check(not bad, "Privacy", u"Mirror not seen straight through the door opening" if not bad else
                             u"Mirror faces the door opening (view into the room from the corridor)", keys=("mirror",)))
        return out


def mirror_faces_door(sc, margin=None):
    margin = C.MIRROR_DOOR_MARGIN if margin is None else margin
    m, d = sc.get("mirror"), sc.door
    if m is None or d is None:
        return False
    opposite = {"front": "back", "back": "front", "left": "right", "right": "left"}[d["wall"]]
    if m.wall != opposite:
        return False
    return (m.along + m.w / 2.0 > d["a0"] - margin) and (m.along - m.w / 2.0 < d["a1"] + margin)


class Reach(Rule):
    ref = "ADA 308.2"

    def run(self, sc):
        lav = sc.get("lav")
        out = []
        for it in sc.insts:
            oper = it.oper
            if oper is None:
                continue
            over = lav is not None and it.wall == lav.wall and abs(it.along - lav.along) < lav.w / 2.0
            hi = C.REACH_OVER_LAV if over else C.REACH_HIGH
            out.append(Check(C.REACH_LOW - TOL <= oper <= hi + TOL, self.ref,
                             u'{0} operable at {1:g}" AFF ({2:g}"-{3:g}"{4})'.format(
                                 S_label(it), round(oper, 1), C.REACH_LOW, hi, u" over the lavatory" if over else u""),
                             keys=(it.key,)))
        return out


def S_label(it):
    """Short name of what the item is (not its family): 'Hand dryer', 'Lavatory'."""
    if it.spr.kind == S.FIXTURE:
        return {"wc": u"WC", "lav": u"Lavatory", "urinal": u"Urinal"}.get(it.key, it.key)
    return it.spr.label.split(u" (")[0].split(u",")[0].strip()


class Protrusion(Rule):
    ref = "ADA 307.2"
    fixed = True

    def run(self, sc):
        out = []
        for i in sc.insts:
            if i.kind != S.ACCESSORY or i.key == "baby" or not (i.z1 > C.KNEE_MIN and i.z0 < C.HEADROOM):
                continue
            out.append(Check(i.d <= C.PROTRUSION_MAX + TOL, self.ref,
                             u'{0} projects {1:g}" (4" max between 27" and 80" AFF)'.format(S_label(i), round(i.d, 1)),
                             keys=(i.key,)))
        return out


class ZoneObstruction(Rule):
    """Wall items over a clear floor / door maneuvering clearance: allowed only clear of the floor space -
    bottom 27" AFF min (knee height) and 4" max deep (ADA 307.2), or 80" AFF up. Fixtures and the baby
    station are judged by FloorSpaces / Door; the WC clearance by KeepClear."""
    ref = "ADA 305 / 404.2.4 / 307.2"

    def run(self, sc):
        zones = [(i.key, z.label, r) for i, z, r in sc.zone_rects((S.FLOOR_SPACE,)) if i.key != "baby"]
        if sc.door is not None:
            zones.append(("door", u"door maneuvering clearance", sc.door["man"]))
        out = []
        for owner, label, r in zones:
            for it in sc.insts:
                if it.key == owner or it.kind in (S.FIXTURE, S.EXTERIOR) or it.key == "baby" or it.body is None:
                    continue
                if not overlaps(it.body, r):
                    continue
                name = S_label(it)
                if it.z0 >= C.HEADROOM - TOL:
                    continue
                if it.z0 < C.KNEE_MIN - TOL:
                    out.append(Check(False, self.ref, u'{0} in the {1}: bottom {2:g}" AFF (27" min to overhang it)'.format(
                        name, _short(label), round(it.z0, 1)), keys=(it.key, owner), zone=owner))
                elif it.d > C.PROTRUSION_MAX + TOL:
                    out.append(Check(False, self.ref, u'{0} over the {1}: projects {2:g}" (4" max)'.format(
                        name, _short(label), round(it.d, 1)), keys=(it.key, owner), zone=owner))
                else:
                    out.append(Check(True, self.ref, u'{0} over the {1}: {2:g}" deep at {3:g}" AFF - allowed'.format(
                        name, _short(label), round(it.d, 1), round(it.z0, 1)), keys=(it.key, owner), zone=owner))
        return out


def _short(label):
    return label.split(u" 30")[0].lower() if u" 30" in label else label


class SwitchAtDoor(Rule):
    """The light switch is found in the dark beside the door: on the door wall, latch side, near the opening."""
    ref = "Layout"
    fixed = True                       # warns only

    def run(self, sc):
        sw, d = sc.get("switch"), sc.door
        if sw is None or d is None:
            return []
        gap = (sw.along - d["latch_a"]) * d["latch_dir"] - sw.w / 2.0
        ok = sw.wall == d["wall"] and -TOL <= gap <= C.SWITCH_LATCH_MAX + TOL
        if ok:
            txt = u'Light switch {0:g}" beside the door latch'.format(round(max(gap, 0.0), 1))
        elif sw.wall != d["wall"]:
            txt = u"Light switch is not on the door wall - put it beside the latch (18\" max)"
        elif gap < 0:
            txt = u"Light switch is on the hinge side or behind the door - put it beside the latch"
        else:
            txt = u'Light switch {0:g}" from the door latch (18" max)'.format(round(gap, 1))
        return [Check(ok, self.ref, txt, "warn", keys=("switch",))]


class BabyStation(Rule):
    def run(self, sc):
        b = sc.get("baby")
        if b is None:
            return []
        bad = []
        b0, b1 = b.along - b.w / 2.0, b.along + b.w / 2.0
        for it in sc.insts:
            if it is b or it.wall != b.wall or it.kind not in (S.ACCESSORY, S.FIXTURE):
                continue
            a0, a1 = it.along - it.w / 2.0, it.along + it.w / 2.0
            gap = max(b0 - a1, a0 - b1)
            if gap < 0.0 and it.z1 > b.z0 and it.z0 < b.spr.wall_clear_to:
                bad.append(u"{0} above the station".format(it.key))
            elif it.key == "dryer" and gap < b.spr.dryer_gap:
                bad.append(u'hand dryer {0:g}" beside it (18" min)'.format(max(round(gap, 2), 0.0)))
        out = [Check(not bad, "ADA 308 / mfr",
                     u'Baby station: wall above kept clear, hand dryer 18" min to the side' if not bad else
                     u"Baby station: " + "; ".join(bad), keys=("baby",))]
        r = b.zones.get("cfs")
        out.append(Check(r is not None and inside(r, sc.W, sc.D) and
                         C.WORK_SURFACE_MIN <= b.spr.surface <= C.WORK_SURFACE_MAX,
                         "ADA 902", u'Baby changing surface 34" AFF with clear floor', keys=("baby",)))
        gap = behind_leaf_gap(sc.door, b.body)
        if gap is not None:
            ok = gap >= C.LEAF_HANDLE_GAP - TOL
            out.append(Check(ok, "ADA 404.2.3 / ODI",
                             u'Folded baby station behind the open door: {0:g}" to the leaf ({1:g}" for the '
                             u'handle and stop)'.format(round(gap, 2), C.LEAF_HANDLE_GAP) +
                             (u"" if ok else u" - the door may not open 90 degrees"), severity="warn", keys=("baby",)))
        return out


class Emergency(Rule):
    ref = "IBC 1008.3.3"

    def run(self, sc):
        em = sc.get("emergency") is not None
        area = sc.W * sc.D / 144.0
        need = area > C.EMERGENCY_AREA_SF
        if em or not need:
            txt = u"Emergency light provided" if em else \
                u"Emergency light not required ({0:.0f} sf <= 300 sf)".format(area)
        else:
            txt = u"Emergency light required: {0:.0f} sf > 300 sf".format(area)
        return [Check(em or not need, self.ref, txt)]


class Door(Rule):
    """Clear width, inside maneuvering clearance, swing over clearances (603.2.3), corridor."""

    def run(self, sc):
        d = sc.door
        out = []
        if d is None:
            return [Check(False, "ADA 404", u"No door")]
        out.append(Check(d["clear"] >= C.DOOR_CLEAR_MIN, "ADA 404.2.3",
                         u'Door clear width {0:g}" (32" min)'.format(d["clear"])))
        man = d["man"]
        # A changing table is folded before anyone leaves: its folded body counts here (and for turning).
        block = [i.key for i in sc.insts if solid(i) and (i.kind == S.FIXTURE or i.key == "baby")
                 and overlaps(i.body, man)]
        inr = inside(man, sc.W, sc.D)
        out.append(Check(inr and not block, "ADA 404.2.4",
                         u"Door maneuvering clearance ({0}, {1:g}\" deep, {2:g}\" latch side)".format(
                             "pull side" if d["swing"] == "in" else "push side",
                             C.PULL_DEPTH if d["swing"] == "in" else C.PUSH_DEPTH,
                             C.PULL_LATCH if d["swing"] == "in" else C.PUSH_LATCH) +
                         (u"" if inr else u" - runs past the wall") +
                         (u"" if not block else u" blocked by " + ", ".join(block)), keys=block, zone="door"))
        if d["swing"] == "in":
            hits = sorted(set(i.key for i, z, r in sc.zone_rects() if swing_hits(d, r)))
            body_hits = [i.key for i in sc.fixtures() if swing_hits(d, i.body)]
            if body_hits:
                out.append(Check(False, "ADA 603.2.3", u"Door swing hits: " + ", ".join(body_hits), keys=body_hits))
            elif hits:
                ok = space_beyond_swing(sc)
                out.append(Check(ok, "ADA 603.2.3", u"Door swings into {0} clearance; {1}".format(
                    ", ".join(hits), u"30\" x 48\" clear floor provided beyond the swing (exception)" if ok else
                    u"no 30\" x 48\" space beyond the swing")))
            else:
                out.append(Check(True, "ADA 603.2.3", u"Door does not swing into fixture clearances"))
        out += corridor_checks(sc.cfg, d)
        return out


def space_beyond_swing(sc):
    """ADA 603.2.3 exception: a 30x48 clear floor space inside the room beyond the door swing."""
    d = sc.door
    bodies = [i.body for i in sc.insts if solid(i) and (i.kind == S.FIXTURE or i.key == "baby")]
    for (w, dp) in ((C.CFS_WIDTH, C.CFS_DEPTH), (C.CFS_DEPTH, C.CFS_WIDTH)):
        u = 0.0
        while u + w <= sc.W + TOL:
            v = 0.0
            while v + dp <= sc.D + TOL:
                r = (u, v, u + w, v + dp)
                if not swing_hits(d, r) and not any(overlaps(r, b) for b in bodies):
                    return True
                v += 6.0
            u += 6.0
    return False


def corridor_checks(cfg, d):
    """The door opens onto the corridor, and the corridor side of the door works (needs cfg + door only)."""
    ch = []
    if d["wall"] in cfg.door_walls:
        ch.append(Check(True, "IBC 1020", u"Door opens onto the corridor"))
    elif cfg.row:
        ch.append(Check(False, "IBC 1020", u"Door in a side wall opens into the next room of the row - "
                                           u"put it in the corridor wall"))
    else:
        ch.append(Check(False, "IBC 1020", u"Door is not in a wall that faces the corridor"))
    cw, leaf = cfg.corridor_w, d["leaf"]
    out = d["swing"] == "out"
    need = C.PULL_DEPTH if out else C.PUSH_DEPTH
    side = u"pull side" if out else u"push side"
    if cw is None:
        ch.append(Check(False, "ADA 404.2.4", u"Corridor width not given: corridor {0} needs {1:g}\" clear in front "
                                              u"of the door".format(side, need), severity="warn"))
        return ch
    ch.append(Check(cw >= need - TOL, "ADA 404.2.4",
                    u"Corridor {0} maneuvering clearance: {1:g}\" deep needed, corridor {2:g}\"".format(side, need, cw)))
    if not out:
        return ch
    open_cut = max(0.0, leaf - (cw - C.EGRESS_WIDTH_MIN))
    ch.append(Check(open_cut <= C.DOOR_PROJECTION_MAX + TOL, "IBC 1005.7.1",
                    u"Out-swing door fully open leaves {0:g}\" of the {1:g}\" corridor ({2:g}\" min){3}".format(
                        max(cw - leaf, 0.0), cw, C.EGRESS_WIDTH_MIN - C.DOOR_PROJECTION_MAX,
                        u"" if open_cut <= C.DOOR_PROJECTION_MAX + TOL else
                        u" - recess the door in an alcove, swing it in, or widen the corridor")))
    ch.append(Check(cw - leaf >= C.EGRESS_WIDTH_MIN / 2.0 - TOL, "IBC 1005.7.1",
                    u"Out-swing door mid-swing keeps half the required corridor width ({0:g}\" min)".format(
                        C.EGRESS_WIDTH_MIN / 2.0)))
    return ch


class Turning(Rule):
    """ADA 304.3 / 603.2.1: a 60" circle clear of the bodies that block it (the lavatory's knee space and
    a folded changing table do not: the table is folded whenever the room is entered or left)."""
    ref = "ADA 304.3 / 603.2.1"

    def __init__(self, step=2.0, ordered=True):
        self.step, self.ordered = step, ordered

    def run(self, sc):
        sc.turning = find_turning(sc, self.step, self.ordered)
        return [Check(sc.turning is not None, self.ref,
                      u'60" turning circle clear of fixtures' + (u"" if sc.turning else u" - no position found"))]


def find_turning(sc, step=2.0, ordered=True):
    W, D = sc.W, sc.D
    r = C.TURNING_DIAMETER / 2.0
    if W < 2 * r - TOL or D < 2 * r - TOL:
        return None
    obst = turning_obstacles(sc)
    edges = _outline_edges(getattr(sc, "outline", None))
    near = (r - TOL) ** 2

    def clear(u, v):
        for o in obst:
            du = o[0] - u if u < o[0] else (u - o[2] if u > o[2] else 0.0)
            dv = o[1] - v if v < o[1] else (v - o[3] if v > o[3] else 0.0)
            if du * du + dv * dv < near:
                return False
        return edges is None or _in_outline(edges, u, v, r)

    def centres():
        u = r
        while u <= W - r + TOL:
            v = r
            while v <= D - r + TOL:
                yield u, v
                v += step
            u += step
        for u in (r, W - r):
            for v in (r, D - r):
                yield u, v

    cands = centres()
    if ordered:                             # nearest the middle of the room first
        cu, cv = W / 2.0, D / 2.0
        cands = [(u, v) for _dd, u, v in sorted([((u - cu) ** 2 + (v - cv) ** 2, u, v) for u, v in cands])]
    for u, v in cands:
        if clear(u, v):
            return (u, v, r)
    return None


def turning_obstacles(sc):
    """Bodies the 60\" circle must stay clear of. Knee and toe space under a lavatory counts toward the
    circle (ADA 304.3.1 / 306), but only TOE_REACH in from its front edge: the strip behind that, against the
    wall, is not knee or toe clearance."""
    out = []
    for i in sc.insts:
        if not solid(i):
            continue
        if i.spr.blocks_turning:
            out.append(i.body)
        elif i.key == "lav" and i.wall and i.d > C.TOE_REACH + TOL:
            out.append(S.wall_rect(i.wall, i.along - i.w / 2.0, i.along + i.w / 2.0, 0.0, i.d - C.TOE_REACH,
                                   sc.W, sc.D))
    return out


def _outline_edges(outline):
    if not outline or len(outline) < 3:
        return None
    n = len(outline)
    return [(outline[k], outline[(k + 1) % n]) for k in range(n)]


def _seg_dist(p, a, b):
    ax, ay = a
    dx, dy = b[0] - ax, b[1] - ay
    ll = dx * dx + dy * dy
    t = 0.0 if ll < 1e-12 else max(0.0, min(1.0, ((p[0] - ax) * dx + (p[1] - ay) * dy) / ll))
    return math.hypot(p[0] - ax - t * dx, p[1] - ay - t * dy)


def _in_outline(edges, u, v, r):
    """True if the circle (u, v, r) lies inside a room outline (a real, non-rectangular room); no outline:
    the room is its rectangle, which the candidate grid already respects."""
    if edges is None:
        return True
    inside = False
    for (x0, y0), (x1, y1) in edges:
        if (y0 > v) != (y1 > v) and u < x0 + (v - y0) * (x1 - x0) / (y1 - y0):
            inside = not inside
    return inside and all(_seg_dist((u, v), a, b) >= r - TOL for a, b in edges)


def _wc_cl(sc, i):
    L_ = wall_len(i.wall, sc.W, sc.D)
    return round(min(i.along, L_ - i.along), 3)


RULES = [
    Fit(),
    Spec("wc", "ADA 604.2", u'WC centerline {v:g}" from side wall (16"-18")', _wc_cl, C.WC_CL_MIN, C.WC_CL_MAX),
    Spec("wc", "ADA 604.4", u'WC seat height {v:g}" (17"-19")', lambda sc, i: i.spr.seat, C.WC_SEAT_MIN, C.WC_SEAT_MAX),
    ZoneInRoom(),
    KeepClear(),
    Spec("wc", "ADA 604.6", u'Flush control on open side, {v:g}" AFF (44" max)', lambda sc, i: i.spr.flush_h,
         None, C.FLUSH_CONTROL_MAX),
    GrabBars(),
    ToiletPaper(),
    Spec("lav", "ADA 606.3", u'Lavatory rim {v:g}" AFF (34" max)', lambda sc, i: i.spr.rim, None, C.LAV_RIM_MAX),
    Spec("lav", "ADA 306.3", u'Knee clearance {v:g}" (27" min)', lambda sc, i: i.spr.knee, C.LAV_KNEE_MIN, None),
    FloorSpaces(),
    Spec("urinal", "ADA 605.2", u'Urinal rim {v:g}" AFF (17" max)', lambda sc, i: i.spr.rim, None, C.URINAL_RIM_MAX),
    Spec("urinal", "ADA 605.2", u'Urinal rim projection {v:g}" (13-1/2" min)', lambda sc, i: i.d, C.URINAL_DEPTH_MIN,
         None),
    FixtureSpacing(),
    Mirror(),
    Reach(),
    Protrusion(),
    ZoneObstruction(),
    SwitchAtDoor(),
    BabyStation(),
    Emergency(),
    Door(),
]
TURNING = Turning()


SIZE_RULES = [r for r in RULES if not r.fixed]


def passes(sc, ignore=()):
    """True when no size-dependent rule fails (but for check texts in `ignore`): the size search's yes / no,
    given up at the first failure. The turning circle is not included (see layout.feasible)."""
    for r in SIZE_RULES:
        for c in r.run(sc):
            if not c.ok and c.severity == "fail" and c.text not in ignore:
                return False
    return True


def door_blocked(door, body, W, D):
    """True when the door's maneuvering clearance runs out of the room or `body` stands in it or in the
    swing: the Door rule fails whatever else is placed."""
    return not inside(door["man"], W, D) or overlaps(body, door["man"]) or swing_hits(door, body)


def check(sc, quick=False):
    """Run the rule set. quick: stop before the (slow) turning search when something already fails."""
    out = []
    for r in RULES:
        out += r.run(sc)
    failed = any(not c.ok and c.severity == "fail" for c in out)
    if quick and failed:
        return out
    t = Turning(step=3.0, ordered=False) if quick else (TURNING if not failed else Turning(step=4.0))
    out += t.run(sc)
    return out
