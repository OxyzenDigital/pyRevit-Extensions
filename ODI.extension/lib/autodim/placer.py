# -*- coding: utf-8 -*-
"""Placing tags near what they tag: candidates scored, chosen together (03_Engine.md section 15).

Pure Python (no Revit), tested offline. The method is point-feature label placement as in Christensen, Marks &
Shieber (1995): each label gets a short list of candidate spots around its element; hard rules drop some; a cost
ranks the rest; labels are placed most-constrained first, then improved by local search.

Hard rules: inside the view's annotation region; inside the element's room (when it has one); clear of text,
dimension text and other tags; a leader does not cross a room boundary, another leader or another tag; no farther
than `reach` from the element. Cost: distance (heaviest), leader and its length, model linework under the tag
(ink, read off a grid of the plan's lines rather than element boxes), the usual right / above / left / below
preference, and a tag that reads as another element's (it is nearer one of the same kind than its own).

Units: model feet; paper sizes come in as inches and are scaled by the view scale."""

import math

# paper inches (scaled at construction)
DEFAULTS = {"cell_in": 1.0 / 32, "gap_in": 1.0 / 32, "near_in": (1.0 / 32, 1.0 / 8, 1.0 / 4),
            "leader_in": (3.0 / 8, 1.0 / 2), "reach_in": 0.5, "slide_in": 1.0 / 16,
            "fallback_in": (5.0 / 8, 3.0 / 4)}
W_DIST = 10.0       # per paper inch from the element
W_LEADER = 2.0      # for having a leader
W_LEN = 4.0         # per paper inch of leader
W_INK = 0.4        # per grid cell of model linework under the tag (W/C plan: 0.12 -> 0.4 took ink 159 -> 102 cells)
W_TOUCH = 4.0       # touching any model line at all (a line through a tag reads badly however few cells)
W_POS = 0.1         # per step down the position preference
W_AMBIG = 3.0       # the tag is nearer another element of its kind than its own
W_INSIDE = 0.5      # sitting on its own (large) element
W_SHAPE = 0.3       # the second layout of a block (TYP. under the tag rather than beside it)
W_STAY = 1.0        # Clean Up: a tag already in an allowed spot keeps it unless another is clearly better


def overlap(a, b, gap=0.0):
    return a[0] < b[2] + gap and b[0] < a[2] + gap and a[1] < b[3] + gap and b[1] < a[3] + gap


def gap_between(a, b):
    dx = max(b[0] - a[2], a[0] - b[2], 0.0)
    dy = max(b[1] - a[3], a[1] - b[3], 0.0)
    return math.hypot(dx, dy)


def in_poly(p, poly):
    x, y = p
    inside = False
    n = len(poly)
    j = n - 1
    for i in range(n):
        xi, yi = poly[i]
        xj, yj = poly[j]
        if (yi > y) != (yj > y) and x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi:
            inside = not inside
        j = i
    return inside


def in_room(p, room):
    """room: [outer loop, hole loops...] of points."""
    if not room:
        return True
    if not in_poly(p, room[0]):
        return False
    return not any(in_poly(p, h) for h in room[1:])


def _ccw(a, b, c):
    return (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])


def seg_cross(p, q, r, s):
    """Proper crossing of segments pq and rs (touching ends do not count)."""
    d1, d2 = _ccw(r, s, p), _ccw(r, s, q)
    d3, d4 = _ccw(p, q, r), _ccw(p, q, s)
    return ((d1 > 1e-12 and d2 < -1e-12) or (d1 < -1e-12 and d2 > 1e-12)) and \
        ((d3 > 1e-12 and d4 < -1e-12) or (d3 < -1e-12 and d4 > 1e-12))


def seg_box(p, q, b):
    """Does segment pq pass through box b (Liang-Barsky)?"""
    t0, t1 = 0.0, 1.0
    dx, dy = q[0] - p[0], q[1] - p[1]
    for pp, qq in ((-dx, p[0] - b[0]), (dx, b[2] - p[0]), (-dy, p[1] - b[1]), (dy, b[3] - p[1])):
        if abs(pp) < 1e-12:
            if qq < 0:
                return False
        else:
            t = qq / pp
            if pp < 0:
                t0 = max(t0, t)
            else:
                t1 = min(t1, t)
            if t0 > t1:
                return False
    return t1 - t0 > 1e-9


def room_edges(room):
    out = []
    for loop in (room or []):
        for i in range(len(loop)):
            out.append((loop[i], loop[(i + 1) % len(loop)]))
    return out


class Ink(object):
    """Model linework on a grid of square cells: how much of a box is drawn on."""

    def __init__(self, cell):
        self.cell = cell
        self.cells = set()

    def add_segment(self, p, q):
        c = self.cell
        L = math.hypot(q[0] - p[0], q[1] - p[1])
        n = max(1, int(L / (c * 0.5)))
        for k in range(n + 1):
            t = k / float(n)
            self.cells.add((int(math.floor((p[0] + (q[0] - p[0]) * t) / c)),
                            int(math.floor((p[1] + (q[1] - p[1]) * t) / c))))

    def under(self, b):
        c = self.cell
        i0, i1 = int(math.floor(b[0] / c)), int(math.floor(b[2] / c))
        j0, j1 = int(math.floor(b[1] / c)), int(math.floor(b[3] / c))
        if (i1 - i0 + 1) * (j1 - j0 + 1) > 4 * len(self.cells):
            return sum(1 for (i, j) in self.cells if i0 <= i <= i1 and j0 <= j <= j1)
        cs = self.cells
        return sum(1 for i in range(i0, i1 + 1) for j in range(j0, j1 + 1) if (i, j) in cs)


class Anchor(object):
    """What a label may point at: box (the element in plan), pt (where a leader ends), room (polygon loops the tag
    must stay in, or None), kind (labels of one kind compete for "which element is this"), eid."""

    def __init__(self, eid, box, pt=None, room=None, kind=None):
        self.eid = eid
        self.box = box
        self.pt = pt or ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0)
        self.room = room
        self.kind = kind


class Label(object):
    """One tag (with its TYP. note, as one block): size w x h; anchors: the elements it may point at (one, or
    each member of a TYP. row); fixed_box: an existing tag that must not move (an obstacle)."""

    def __init__(self, lid, w, h, anchors, leader_ok=True, inside_ok=True, current=None, shapes=None,
                 on_point=False):
        self.current = current      # (box, has leader): where an existing tag is now (Clean Up)
        self.on_point = on_point    # a room tag: centred on its point is the first choice
        self.id = lid
        self.w, self.h = w, h
        self.shapes = shapes or [(w, h, 0)]     # (w, h, key): other ways to lay the block out (TYP. under)
        self.anchors = list(anchors)
        self.leader_ok = leader_ok
        self.inside_ok = inside_ok
        self.cands = []
        self.pick = None


class Cand(object):
    __slots__ = ("box", "anchor", "leader", "lead", "dist", "cost", "shape")

    def __init__(self, box, anchor, leader, lead, dist, cost, shape=0):
        self.shape = shape
        self.box = box
        self.anchor = anchor
        self.leader = leader
        self.lead = lead            # (tag point, element point) or None
        self.dist = dist
        self.cost = cost


def _slides(lo, hi, mid, step):
    """Positions from mid toward each end of [lo, hi] in steps, nearest mid first."""
    out = [mid]
    k = 1
    while True:
        a, b = mid - k * step, mid + k * step
        if a < lo - 1e-9 and b > hi + 1e-9:
            break
        if b <= hi + 1e-9:
            out.append(b)
        if a >= lo - 1e-9:
            out.append(a)
        k += 1
    return out


def _spots(a, w, h, d, step=0.0):
    """(rank, tag centre) d away from anchor box a: right, above, left, below - centred, then slid along the side
    in steps as far as the tag still faces the element - then the corners. rank grows with the slide."""
    b = a.box
    cx, cy = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
    R, U, L, D = b[2] + d + w / 2.0, b[3] + d + h / 2.0, b[0] - d - w / 2.0, b[1] - d - h / 2.0
    if step > 0:
        ys = _slides(b[1] - h / 2.0, b[3] + h / 2.0, cy, step)
        xs = _slides(b[0] - w / 2.0, b[2] + w / 2.0, cx, step)
    else:
        ys, xs = [cy, cy + h / 2.0, cy - h / 2.0], [cx, cx + w / 4.0, cx - w / 4.0]
    out = []
    for k, y in enumerate(ys):
        out += [(0 + 0.05 * k, (R, y)), (2 + 0.05 * k, (L, y))]
    for k, x in enumerate(xs):
        out += [(1 + 0.05 * k, (x, U)), (3 + 0.05 * k, (x, D))]
    out += [(4, (R, U)), (5, (L, U)), (6, (L, D)), (7, (R, D))]
    return out


def _lead(box, pt):
    """Leader from the tag's nearest side middle to the element point."""
    cx, cy = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
    dx, dy = pt[0] - cx, pt[1] - cy
    w, h = box[2] - box[0], box[3] - box[1]
    if abs(dx) * h >= abs(dy) * w:
        s = (box[2] if dx > 0 else box[0], cy)
    else:
        s = (cx, box[3] if dy > 0 else box[1])
    return (s, pt)


class Placer(object):
    """scale: view scale (1:scale). region: (x0, y0, x1, y1) or None. hard: boxes nothing may overlap (text, dim
    text, tags left where they are; leaders may not cross them either). lines: dimension lines (no tag on one; a
    leader may cross). ink: Ink. kinds: {kind: [element boxes]} every element of a kind in
    view (tagged or not), for the "reads as another's" test."""

    def __init__(self, scale, region=None, hard=(), ink=None, kinds=None, opts=None, lines=()):
        o = dict(DEFAULTS)
        o.update(opts or {})
        self.ft = lambda inch: inch / 12.0 * scale
        self.inch = lambda ft: ft * 12.0 / scale
        self.gap = self.ft(o["gap_in"])
        self.near = [self.ft(x) for x in o["near_in"]]
        self.far = [self.ft(x) for x in o["leader_in"]]
        self.reach = self.ft(o["reach_in"])
        self.slide = self.ft(o["slide_in"])
        self.fallback = [self.ft(x) for x in o["fallback_in"]]      # leaders only when nothing within reach is clear
        self.region = region
        self.hard = list(hard)
        self.lines = list(lines)        # dimension lines: no tag on them, but a leader may cross
        self.ink = ink or Ink(self.ft(o["cell_in"]))
        self.kinds = kinds or {}

    # -- candidates --------------------------------------------------------------------------------------------
    def _ok_box(self, box, a, hard=None, lines=None):
        r = self.region
        if r is not None and (box[0] < r[0] or box[1] < r[1] or box[2] > r[2] or box[3] > r[3]):
            return False
        if a.room is not None:
            for p in ((box[0], box[1]), (box[2], box[1]), (box[2], box[3]), (box[0], box[3]),
                      ((box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0)):
                if not in_room(p, a.room):
                    return False
        hard = self.hard if hard is None else hard
        lines = self.lines if lines is None else lines
        if any(overlap(box, o, self.gap) for o in hard):
            return False
        return not any(overlap(box, o) for o in lines)

    def _inkcost(self, box):
        k = self.ink.under(box)
        return W_INK * k + (W_TOUCH if k else 0.0)

    def _ambiguous(self, box, a):
        """The tag is nearer another element of its kind than its own: it would read as that one's."""
        own = gap_between(box, a.box)
        for o in self.kinds.get(a.kind, ()):
            if all(abs(x - y) < 1e-6 for x, y in zip(o, a.box)):
                continue
            if gap_between(box, o) + 1e-9 < own:
                return True
        return False

    def candidates(self, lab, extra=False):
        """extra: the fallback ring only - leaders out to fallback_in. Always offered (costly), so a label whose
        clear spots another label takes gets a leader rather than a spot on linework."""
        out = []
        reach = max(self.fallback) if extra else self.reach
        for a in lab.anchors:
            edges = room_edges(a.room)
            big = max(max(sh[0], sh[1]) for sh in lab.shapes) + reach + self.gap
            near = (a.box[0] - big, a.box[1] - big, a.box[2] + big, a.box[3] + big)
            hard = [o for o in self.hard if overlap(o, near)]
            lines = [o for o in self.lines if overlap(o, near)]
            dists = [(d, False) for d in self.near] + ([(d, True) for d in self.far] if lab.leader_ok else [])
            if extra:
                dists = [(d, True) for d in self.fallback]
            for w, h, key in lab.shapes:
                for d, leader in dists:
                    for rank, c in _spots(a, w, h, d, self.slide):
                        box = (c[0] - w / 2.0, c[1] - h / 2.0, c[0] + w / 2.0, c[1] + h / 2.0)
                        if not self._ok_box(box, a, hard, lines):
                            continue
                        dist = gap_between(box, a.box)
                        if dist > reach + 1e-9:
                            continue
                        lead = _lead(box, a.pt) if leader else None
                        if lead is not None and any(seg_cross(lead[0], lead[1], e[0], e[1]) for e in edges):
                            continue
                        if lead is not None and any(seg_box(lead[0], lead[1], o) for o in hard):
                            continue
                        cost = W_DIST * self.inch(dist) + W_POS * rank + self._inkcost(box)
                        if leader:
                            cost += W_LEADER + W_LEN * self.inch(math.hypot(lead[1][0] - lead[0][0],
                                                                            lead[1][1] - lead[0][1]))
                        if self._ambiguous(box, a):
                            cost += W_AMBIG
                        if key:
                            cost += W_SHAPE
                        out.append(Cand(box, a, leader, lead, dist, cost, key))
                if extra:
                    continue
                if lab.on_point:
                    box = (a.pt[0] - w / 2.0, a.pt[1] - h / 2.0, a.pt[0] + w / 2.0, a.pt[1] + h / 2.0)
                    if self._ok_box(box, a, hard, lines):
                        out.append(Cand(box, a, False, None, 0.0, self._inkcost(box) + (W_SHAPE if key else 0),
                                        key))
                # on its own element, when it is big enough to hold the tag clear of other lines
                b = a.box
                if lab.inside_ok and (b[2] - b[0]) > w + 2 * self.gap and (b[3] - b[1]) > h + 2 * self.gap:
                    cx, cy = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
                    box = (cx - w / 2.0, cy - h / 2.0, cx + w / 2.0, cy + h / 2.0)
                    if self._ok_box(box, a, hard, lines):
                        out.append(Cand(box, a, False, None, 0.0, W_INSIDE + self._inkcost(box), key))
        if extra:
            return out
        if lab.leader_ok:               # last resort: a neighbour may take the clear spots when chosen together
            out += self.candidates(lab, extra=True)
        if lab.current is not None:
            box, leader = lab.current
            a = min(lab.anchors, key=lambda x: gap_between(box, x.box))
            dist = gap_between(box, a.box)
            if self._ok_box(box, a) and dist <= self.reach + 1e-9:
                lead = _lead(box, a.pt) if leader else None
                cost = W_DIST * self.inch(dist) + self._inkcost(box) - W_STAY
                if leader:
                    cost += W_LEADER + W_LEN * self.inch(math.hypot(lead[1][0] - lead[0][0],
                                                                    lead[1][1] - lead[0][1]))
                if self._ambiguous(box, a):
                    cost += W_AMBIG
                out.append(Cand(box, a, leader, lead, dist, cost, "cur"))
        out.sort(key=lambda c: c.cost)
        return out

    # -- choosing together -------------------------------------------------------------------------------------
    def _clash(self, c, d):
        if overlap(c.box, d.box, self.gap):
            return True
        if c.lead is not None:
            if seg_box(c.lead[0], c.lead[1], d.box):
                return True
            if d.lead is not None and seg_cross(c.lead[0], c.lead[1], d.lead[0], d.lead[1]):
                return True
        if d.lead is not None and seg_box(d.lead[0], d.lead[1], c.box):
            return True
        return False

    def place(self, labels, sweeps=3):
        """Choose a candidate for each label. Returns (picked {id: Cand}, left [ids with no allowed spot])."""
        for lab in labels:
            lab.cands = self.candidates(lab)
            lab.pick = None
        order = sorted(labels, key=lambda l: (len(l.cands), l.cands[0].cost if l.cands else 0.0))
        chosen = []
        for lab in order:
            for c in lab.cands:
                if not any(self._clash(c, d) for d in chosen):
                    lab.pick = c
                    chosen.append(c)
                    break
        # local search: move a label to a cheaper spot that clashes with no one; then retry those left
        for _ in range(sweeps):
            changed = False
            for lab in order:
                others = [l.pick for l in labels if l is not lab and l.pick is not None]
                cur = lab.pick.cost if lab.pick is not None else float("inf")
                for c in lab.cands:
                    if c.cost >= cur - 1e-9:
                        break
                    if not any(self._clash(c, d) for d in others):
                        lab.pick = c
                        changed = True
                        break
            # a label left out: free a spot by moving one neighbour to its next best clash-free spot
            for lab in order:
                if lab.pick is not None or not lab.cands:
                    continue
                if self._evict(lab, labels):
                    changed = True
            if not changed:
                break
        picked = dict((l.id, l.pick) for l in labels if l.pick is not None)
        left = [l.id for l in labels if l.pick is None]
        return picked, left

    def _evict(self, lab, labels):
        for c in lab.cands[:12]:
            blockers = [l for l in labels if l is not lab and l.pick is not None and self._clash(c, l.pick)]
            if len(blockers) != 1:
                continue
            b = blockers[0]
            rest = [l.pick for l in labels if l is not lab and l is not b and l.pick is not None] + [c]
            for alt in b.cands:
                if alt is b.pick:
                    continue
                if not any(self._clash(alt, d) for d in rest):
                    b.pick = alt
                    lab.pick = c
                    return True
        return False


RIGHT, BELOW = 0, 1


def typ_shapes(tw, th, nw, nh, g):
    """A tag (tw x th) with its TYP. note (nw x nh): beside it to the right, or centred under it."""
    return [(tw + g + nw, max(th, nh), RIGHT), (max(tw, nw), th + g + nh, BELOW)]


def typ_layout(shape, block, tw, th, nw, nh, g):
    """Where the tag and the note sit inside a block placed at box `block`: (tag box, note box)."""
    x0, y0, x1, y1 = block
    if shape == BELOW:
        cx = (x0 + x1) / 2.0
        tag = (cx - tw / 2.0, y1 - th, cx + tw / 2.0, y1)
        ny1 = y1 - th - g
        return tag, (cx - nw / 2.0, ny1 - nh, cx + nw / 2.0, ny1)
    cy = (y0 + y1) / 2.0
    tag = (x0, cy - th / 2.0, x0 + tw, cy + th / 2.0)
    return tag, (x0 + tw + g, cy - nh / 2.0, x0 + tw + g + nw, cy + nh / 2.0)
