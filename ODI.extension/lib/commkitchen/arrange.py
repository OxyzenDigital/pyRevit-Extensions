# -*- coding: utf-8 -*-
"""The user's own arrangement of a planned kitchen: swap an item with its neighbour, nudge it, send it to another wall,
keep items together.

Config.arrange is None until the first move. It then holds where every floor item stands and the room size, and
layout.pack() places the equipment there instead of looking for spots. Devices, floor sinks, outlets, pipes and
ducts still follow the equipment. It belongs to one layout (shape, hood end, sides): with another one it is ignored.

A unit is what moves as one: the hood with its cook line, items the user keeps together, or a single item.
  move    the unit changes places with its neighbour along the wall. Past the end of the wall it goes round to the other
          end and the others close up. No clearance there: the next place that has it, else nothing moves.
          An appliance under the hood changes places inside the cook line the same way.
  nudge   1" along the wall; what it touches is pushed along.
  to_wall onto another wall, the others there make room.
A move is taken when it makes no new clearance problem. Otherwise the result says why, and how much longer or deeper
the room has to be for it to work.

Pure Python (CPython-testable). Inches. Positions are centres along the wall, as everywhere.
"""

from commkitchen import catalog as C
from commkitchen import layout as L
from commkitchen import sprites as S

GRID = 0.5
GROW_MAX, GROW_STEP = 60, 2
SIDE = {"back": u"hood wall", "left": u"left wall", "right": u"right wall", "front": u"front wall",
        "end": u"end of the hood wing", "end2": u"end of the side wing"}


def signature(cfg):
    return u"|".join([cfg.shape, cfg.hood_pos] + [cfg.side(w) for w in L.wall_names(cfg) if w != "back"] +
                    ([] if cfg.hood_on else [u"no hood"]))


def active(cfg):
    a = getattr(cfg, "arrange", None)
    return bool(a) and a.get("for") == signature(cfg)


def size(cfg):
    """The room an arranged kitchen stands in: the size that is set, else the one it was arranged in."""
    return float(cfg.W or cfg.arrange["W"]), float(cfg.D or cfg.arrange["D"])


def settled(cfg):
    """cfg with the way in where it was when the kitchen was arranged, unless the user set another."""
    c = L.Config.from_dict(cfg.to_dict())
    d = cfg.arrange.get("door") or ["front", "right"]
    if not isinstance(d, (list, tuple)):
        d = ["front", d]
    if c.door_wall == "auto":
        c.door_wall, c.door_pos = d
    elif c.door_pos == "auto":
        c.door_pos = d[1] if d[0] == c.door_wall else "center"
    if c.hood_pos == "auto":                          # and the hood end it had
        c.hood_pos = cfg.arrange.get("hood") or "left"
        c.arrange = dict(c.arrange)
        c.arrange["for"] = signature(c)
    return c


def _want(cfg, key):
    return next((w for k, _n, w in cfg.line if k == key), "auto")


def capture(cfg, sc):
    """A copy of cfg that holds the equipment of the planned scene where it stands."""
    c = L.Config.from_dict(cfg.to_dict())
    if active(c):
        a = c.arrange
        c.arrange = dict(a, items=[list(r) for r in a["items"]])
        return c
    n = len(sc.of("hand_sink"))                       # the engine may have added one
    have = sum(m for k, m, _w in c.line if k == "hand_sink")
    if n > have:
        rest = [r for r in c.line if r[0] != "hand_sink"]
        at = next((i for i, r in enumerate(c.line) if r[0] == "hand_sink"), len(rest))
        c.line = rest[:at] + [("hand_sink", n, _want(c, "hand_sink"))] + rest[at:]
    rows = []
    for i in sc.insts:
        if i.key == "hood" or (i.solid and (i.key not in C.HOT_KEYS or sc.hood is None)):
            rows.append([i.key, i.wall + "", i.along, i.label, _want(c, i.key), 0])
    c.arrange = {"for": signature(c), "hood": L.hood_end(sc.cfg), "W": sc.W, "D": sc.D, "door": [sc.door.wall + "", sc.cfg.door_pos], "items": rows}
    return c


class Item(object):
    """One row of the arrangement: an item, or the hood with the cook line under it."""

    def __init__(self, st, row):
        self.key, self.wall, self.along, self.label, self.want, self.g = row
        self.along = float(self.along)
        self.wall = st.at(self.wall)
        cfg, W, D = st.cfg, st.W, st.D
        self.parts = []                              # (Inst, offset from the item's centre)
        if self.key == "hood":
            hl, keys = L.hood_len(cfg), L.hot_lineup(cfg)
            line = sum(C.EQUIP[k].w for k in keys)
            self.parts.append((L.make("hood", self.wall, self.along, W, D, cfg, w=hl), 0.0))
            x = -line / 2.0
            for k in keys:
                w = C.EQUIP[k].w
                self.parts.append((L.make(k, self.wall, self.along + x + w / 2.0, W, D, cfg), x + w / 2.0))
                x += w
            self.w = max(hl, line)
            self.tuck = (self.w - line) / 2.0        # an item allowed under the hood may stand this far in
        else:
            i = L.make(self.key, self.wall, self.along, W, D, cfg)
            i.label = self.label
            self.parts.append((i, 0.0))
            self.w, self.tuck = i.w, 0.0
        self.solids = [i for i, _o in self.parts if i.solid]

    @property
    def lo(self):
        return self.along - self.w / 2.0

    @property
    def hi(self):
        return self.along + self.w / 2.0

    @property
    def name(self):
        return u"Hood and cook line" if self.key == "hood" else self.parts[0][0].name.split(u" (")[0].split(u",")[0]

    def put(self, st, wall, along):
        self.wall = wall = st.at(wall)
        self.along = along
        for i, o in self.parts:
            i.relocate(wall, along + o, st.W, st.D, st.cfg.aisle)

    def row(self):
        return [self.key, self.wall + "", self.along, self.label, self.want, self.g]


class Unit(object):
    """Items that move as one, in order along the wall."""

    def __init__(self, items):
        self.items = sorted(items, key=lambda i: i.lo)
        self.lo, self.hi = min(i.lo for i in items), max(i.hi for i in items)
        self.w = self.hi - self.lo
        self.off = [i.along - self.lo for i in self.items]

    @property
    def name(self):
        return self.items[0].name if len(self.items) == 1 else u"{0} and {1}".format(
            u", ".join(i.name for i in self.items[:-1]), self.items[-1].name)


class State(object):
    """An arranged kitchen: its items, what is in the way of what. Items added to the settings since are placed, removed
    ones are gone; when things no longer fit along a wall (a longer hood, a shorter room) they are moved apart."""

    def __init__(self, cfg):
        self.cfg = cfg
        self.W, self.D = size(cfg)
        self.walls = L.walls(cfg, self.W, self.D)
        self.out = L.notch(cfg, self.W, self.D)
        self.guard = cfg.splash_mode == "guard"       # splash guards instead of the 12" by the cleaning sinks
        self.door = L.make_door(settled(cfg), self.W, self.D)
        self.keeps = [r for d in [self.door] + L.other_doors(cfg, self.W, self.D)
                      for _n, r in d.zones(self.W, self.D, C.AISLE_MIN)]
        self.blocks = [S.Block(*b) for b in cfg.blocks or ()]
        self.failures, self._memo = [], {}
        self.items = []
        todo = {}
        line = L.expand_line(cfg)
        if not L.has_hood(cfg):
            line = [(k, ["back"] + [w for w in L.line_walls(cfg) if w != "back"], None) for k in L.hot_keys(cfg)] + line
        for key, walls, _l in line:
            todo.setdefault(key, []).append(walls)
        for r in cfg.arrange["items"]:
            if r[0] not in C.EQUIP or r[0] == "hood" and not L.has_hood(cfg):
                continue
            if r[0] != "hood":
                counter = r[0] in L.COUNTER_KEYS and cfg.side(r[1]) == "counter"
                if not counter and (not todo.get(r[0]) or r[4] != _want(cfg, r[0])):
                    continue
                if todo.get(r[0]):
                    todo[r[0]].pop(0)
            self.items.append(Item(self, r))
        self._settle()
        for key, walls, _l in line:
            if todo.get(key):
                self._add(key, todo[key].pop(0))

    def at(self, wall):
        return L.wall(self.cfg, wall, self.W, self.D)

    def gap(self, a, b):
        """Least distance from unit a to unit b on its high side: 12" by a cleaning sink; negative where b may stand under
        the hood's overhang."""
        x, y = a.items[-1], b.items[0]
        for h, o in ((x, y), (y, x)):
            if h.key == "hood":
                if o.key in C.CLEAN_KEYS:
                    return 0.0 if self.guard else max(self.cfg.splash_gap - h.tuck, 0.0)
                return -h.tuck if C.EQUIP[o.key].hood != "no" else 0.0
        return float(self.cfg.splash_gap) if not self.guard and L.splashes(C.EQUIP[x.key], C.EQUIP[y.key]) else 0.0

    # -- what is where -------------------------------------------------------------------------------
    def units(self, wall):
        groups, out = {}, []
        for i in self.items:
            if i.wall != wall:
                continue
            if i.g:
                groups.setdefault(i.g, []).append(i)
            else:
                out.append(Unit([i]))
        out += [Unit(g) for g in groups.values()]
        return sorted(out, key=lambda u: (u.lo + u.hi, u.lo))

    def find(self, sel):
        """The item at (key, wall, along); an appliance under the hood gives the hood."""
        key, wall, along = sel
        if key in C.HOT_KEYS or key == "baffle":
            key = "hood"
        same = [i for i in self.items if i.key == key and (i.wall == wall or key == "hood")]
        if not same:
            return None
        return min(same, key=lambda i: abs(i.along - along))

    def unit_of(self, item):
        us = self.units(item.wall)
        for n, u in enumerate(us):
            if item in u.items:
                return us, n
        return us, None

    def insts(self):
        out = []
        for i in self.items:
            out += [p for p, _o in i.parts]
        return out

    # -- clearances ----------------------------------------------------------------------------------
    def problems(self):
        """{what: text} of everything that stands where it cannot."""
        out = {}
        W, D = self.W, self.D
        sol = [(i, p) for i in self.items for p in i.solids]
        seen = {}
        ids = []
        for _i, p in sol:                             # named by kind and order along the wall, whatever moved
            seen[p.key] = n = seen.get(p.key, 0) + 1
            ids.append((p.key, n))
        hood = next((i.parts[0][0] for i in self.items if i.key == "hood"), None)
        bodies = [p.body for _i, p in sol] + [b.body for b in self.blocks]
        for n, (_i, p) in enumerate(sol):
            b, nm = p.body, p.name.split(u" (")[0].split(u",")[0]
            if not L.inside(b, W, D) or self.off(b) or self.past(p):
                out[("out", ids[n])] = u"{0} does not fit on the wall".format(nm)
            for m in range(n + 1, len(sol)):
                if L.overlaps(b, bodies[m]):
                    out[("hit", ids[n], ids[m])] = u"{0} and {1} would be in each other's place".format(
                        nm, sol[m][1].name.split(u" (")[0].split(u",")[0])
            for x in self.blocks:
                if L.overlaps(b, x.body):
                    out[("block", ids[n], x.name)] = u"{0} would stand where there is {1}".format(nm, x.name)
            if L.hits_any(b, self.keeps):
                out[("door", ids[n])] = u"{0} would be in the way of the door".format(nm)
            if hood is not None and p.eq.hood == "no" and L.overlaps(b, hood.body):
                out[("hood", ids[n])] = u"{0} cannot stand under the hood".format(nm)
            z = p.zones.get("work")
            if z is not None and (not L.inside(z, W, D) or self.off(z) or L.free_width(
                    z, p.wall, bodies[:n] + bodies[n + 1:]) < L.need_width(p) - L.TOL):
                out[("aisle", ids[n])] = u"{0} would have less than {1:g}\" clear in front".format(nm, self.cfg.aisle)
        if hood is not None and not L.inside(hood.body, W, D):
            out[("out", "hood")] = u"The hood does not fit on the wall"
        return out

    def off(self, r):
        """Outside an L, in the notch?"""
        return self.out is not None and L.overlaps(r, self.out)

    def past(self, p):
        lo, hi = S.span(p.wall, self.W, self.D)
        return p.lo < lo - L.TOL or p.hi > hi + L.TOL

    def _free(self, u, wall, x, env, tag):
        """Can the unit stand with its low end at x, as far as the other walls and the door are concerned?"""
        k = (tag, tuple([id(i) for i in u.items]), x)
        got = self._memo.get(k)
        if got is None:
            got = self._memo[k] = self._look(u, wall, x, env)
        return got

    def _look(self, u, wall, x, env):
        W, D = self.W, self.D
        sol, bodies, hood = env
        for it, o in zip(u.items, u.off):
            for p, po in it.parts:
                a = x + o + po
                b = S.wall_rect(wall, a - p.w / 2.0, a + p.w / 2.0, 0.0, p.d, W, D)
                if p.key == "hood":
                    for q in sol:
                        if q.eq.hood == "no" and L.overlaps(q.body, b):
                            return False
                    continue
                if not p.solid:
                    continue
                if self.off(b) or L.hits_any(b, bodies) or L.hits_any(b, self.keeps):
                    return False
                if hood is not None and p.eq.hood == "no" and L.overlaps(b, hood.body):
                    return False
                if p.eq.work:
                    z = S.wall_rect(wall, a - p.w / 2.0, a + p.w / 2.0, p.d, p.d + self.cfg.aisle, W, D)
                    if self.off(z) or L.free_width(z, wall, bodies) < L.need_width(p) - L.TOL:
                        return False
                for n, q in enumerate(sol):
                    z = q.zones.get("work")
                    if z is not None and L.overlaps(b, z) and L.free_width(
                            z, q.wall, bodies[:n] + bodies[n + 1:] + [b]) < L.need_width(q) - L.TOL:
                        return False
        return True

    def solve(self, wall, units, want, weight=None):
        """Low ends for the units in this order along the wall, moved as little as possible from `want`; (cost, [x]) or
        None. The other walls and the door stay as they are."""
        wall = self.at(wall)
        mine = [i for u in units for i in u.items]
        rest = [i for i in self.items if i not in mine]
        sol = [p for i in rest for p in i.solids]
        env = (sol, [p.body for p in sol] + [b.body for b in self.blocks], next((i.parts[0][0] for i in rest if i.key == "hood"), None))
        tag = (wall, tuple([(id(i), i.wall, i.along) for i in rest]))
        w0, w1 = S.span(wall, self.W, self.D)
        need, left = 0.0, []                          # room the units after this one take, so fewer spots are tried
        for n in range(len(units) - 1, -1, -1):
            left.insert(0, need)
            need += units[n].w + (self.gap(units[n - 1], units[n]) if n else 0.0)
        if need > w1 - w0 + L.TOL:
            return None
        prev, start = None, w0
        for n, u in enumerate(units):
            if n:
                start += units[n - 1].w + self.gap(units[n - 1], u)
            end = w1 - u.w - left[n]
            xs = set([want[n], end, start])
            k = int(start / GRID)
            while k * GRID <= end + L.TOL:
                xs.add(k * GRID)
                k += 1
            w = 1.0 if weight is None else weight[n]
            row, j, best = [], 0, None
            for x in sorted(xs):
                if x < start - L.TOL or x > end + L.TOL or x < w0 - L.TOL:
                    continue
                if n:
                    lim = x - units[n - 1].w - self.gap(units[n - 1], u) + L.TOL
                    while j < len(prev) and prev[j][1] <= lim:
                        if best is None or prev[j][0] < best[0] - 1e-9:
                            best = prev[j]
                        j += 1
                    if best is None:
                        continue
                if self._free(u, wall, x, env, tag):
                    row.append(((best[0] if n else 0.0) + w * abs(x - want[n]), x, best))
            if not row:
                return None
            prev = row
        end = min(prev, key=lambda r: r[0])
        cost, xs = end[0], []
        while end is not None:
            xs.insert(0, end[1])
            end = end[2]
        return cost, xs

    def put(self, wall, units, xs):
        for u, x in zip(units, xs):
            for i, o in zip(u.items, u.off):
                i.put(self, wall, x + o)

    def spots(self):
        return [(i, i.wall, i.along) for i in self.items]

    def back(self, spots):
        for i, wall, along in spots:
            if i.wall != wall or i.along != along:
                i.put(self, wall, along)

    # -- changes in the settings -----------------------------------------------------------------------
    def _settle(self):
        bad = self.problems()
        if not bad:
            return
        for wall in self.walls:
            us = self.units(wall)
            if not us:
                continue
            was = self.spots()
            got = self.solve(wall, us, [u.lo for u in us])
            if got is None or got[0] < L.TOL:
                continue
            self.put(wall, us, got[1])
            now = self.problems()
            if len(now) < len(bad):
                bad = now
                if not bad:
                    return
            else:
                self.back(was)

    def _add(self, key, walls):
        label = None
        if key == "hand_sink":
            used = [i.label for i in self.items if i.key == key]
            n = 1
            while u"Hand sink {0}".format(n) in used:
                n += 1
            label = u"Hand sink {0}".format(n)
        it = Item(self, [key, walls[0], 0.0, label, _want(self.cfg, key), 0])
        before = self.problems()
        self.items.append(it)
        for wall in walls:
            if self.insert(Unit([it]), wall, 0.0, before):
                return
        self.items.remove(it)
        self.failures.append((key, u"No wall space for {0}".format(label or C.EQUIP[key].Label)))

    def insert(self, u, wall, want, before):
        """Stand the unit on that wall near `want`, the others there moving as little as they can. False: no room."""
        side = self.cfg.side(wall)
        if side == "open" or (side == "counter" and any(i.key not in L.COUNTER_KEYS for i in u.items)):
            return False
        us = [x for x in self.units(wall) if x.items[0] not in u.items]
        tries = []
        for n in range(len(us) + 1):
            order = us[:n] + [u] + us[n:]
            got = self.solve(wall, order, [want if x is u else x.lo for x in order],
                             [0.01 if x is u else 1.0 for x in order])
            if got is not None:
                tries.append((got[0], n, order, got[1]))
        was = self.spots()
        for _c, _n, order, xs in sorted(tries, key=lambda t: t[:2]):
            self.put(wall, order, xs)
            if not new_in(self.problems(), before):
                return True
            self.back(was)
        return False

    def save(self):
        """The Config with what stands here now."""
        c = L.Config.from_dict(self.cfg.to_dict())
        c.arrange = dict(self.cfg.arrange, items=[i.row() for i in self.items])
        if not c.W:
            c.arrange["W"] = self.W
        if not c.D:
            c.arrange["D"] = self.D
        return c


def new_in(now, before):
    return [now[k] for k in sorted(now, key=str) if k not in before]


def place(P, cfg):
    """layout.pack(): the hood, the cook line and the floor items as arranged."""
    st = State(cfg)
    P.insts += st.insts()
    P.failures += st.failures
    for k, t in sorted(st.problems().items(), key=str):
        P.failures.append((k[1][0] if isinstance(k[1], tuple) else k[1], t))


# ---------------------------------------------------------------------------
# Moves
# ---------------------------------------------------------------------------
class Result(object):
    """ok: cfg is the kitchen after the move, sel = (key, wall, along) of what was moved. Not ok: text says why, and
    grow = (text, cfg, sel) is the same move in a slightly larger room, when that is enough."""

    def __init__(self, ok, text, cfg=None, sel=None):
        self.ok, self.text, self.cfg, self.sel, self.grow = ok, text, cfg, sel, None


def words(wall):
    """What -1 and +1 along the wall are on the plan."""
    return (u"left", u"right") if S.horiz(wall) else (u"down", u"up")


def movable(key):
    return key in C.LINE_KEYS or key in C.HOT_KEYS or key in ("hood", "baffle")


def neighbours(cfg, sc, sel):
    """(name on the low side or None, on the high side or None, the items that move as one with it)."""
    st = State(capture(cfg, sc))
    it = st.find(sel)
    if it is None:
        return None, None, []
    us, n = st.unit_of(it)
    return (us[n - 1].name if n else None, us[n + 1].name if n + 1 < len(us) else None,
            list(us[n].items) if len(us[n].items) > 1 else [])


def _hot_at(st, sel):
    """Index in cfg.hot of the appliance at `sel`."""
    hood = next(i for i in st.items if i.key == "hood")
    hot = [p for p, _o in hood.parts if p.key in C.HOT_KEYS]
    same = [n for n, p in enumerate(hot) if p.key == sel[0]]
    return (min(same, key=lambda n: abs(hot[n].along - sel[2])) if same else None), hot


def _move_hot(st, sel, d, strict):
    at, hot = _hot_at(st, sel)
    n = len(st.cfg.hot)
    if at is None or n < 2 or len(set(st.cfg.hot)) < 2:
        return Result(False, u"Nothing under the hood to change places with.")
    before, why = st.problems(), None
    for k in range(1, n):
        to = (at + d * k) % n
        line = [x for i, x in enumerate(st.cfg.hot) if i != at]
        line.insert(to, st.cfg.hot[at])
        if line == list(st.cfg.hot):
            continue                                  # two of the same: nothing would change
        c = L.Config.from_dict(st.save().to_dict())
        c.hot = line
        s2 = State(c)
        bad = new_in(s2.problems(), before)
        if not bad:
            p = _hot_at(s2, (sel[0], sel[1], 0.0))[1][to]
            nb = C.EQUIP[st.cfg.hot[to]].Label.split(u" (")[0].split(u",")[0]
            t = u"Changed places with {0}.".format(nb) if k == 1 and abs(to - at) == 1 else u"Moved along the cook line."
            if L.hood_len(c) != L.hood_len(st.cfg):
                t += u" The hood is now {0}.".format(C.fmt_ft_in(L.hood_len(c)))
            return Result(True, t, s2.save(), (p.key, p.wall, p.along))
        why = why or bad[0]
        if strict:
            break
    return Result(False, u"{0}. Nothing moved.".format(why))


def _move_unit(st, sel, d, strict):
    it = st.find(sel)
    if it is None:
        return Result(False, u"This item follows the equipment it serves: move that instead.")
    us, at = st.unit_of(it)
    u, wall, n = us[at], it.wall, len(us)
    before, was = st.problems(), st.spots()
    if n == 1:
        lo, hi = S.span(wall, st.W, st.D)
        for x in ([lo, hi - u.w] if d < 0 else [hi - u.w, lo]):
            got = st.solve(wall, us, [x])
            if got is not None and abs(got[1][0] - u.lo) > 1.0:
                st.put(wall, us, got[1])
                if not new_in(st.problems(), before):
                    return Result(True, u"Alone on this wall: moved to the {0} end.".format(
                        words(wall)[0 if got[1][0] < u.lo else 1]), st.save(), (it.key, wall, it.along))
                st.back(was)
        return Result(False, u"Alone on this wall, with nowhere else to stand.")
    gaps = [us[i + 1].lo - us[i].hi for i in range(n - 1)]
    first = None
    for k in range(1, n):
        to = (at + d * k) % n
        order = us[:at] + us[at + 1:]
        order.insert(to, u)
        if [[i.key for i in v.items] for v in order] == [[i.key for i in v.items] for v in us]:
            continue                                  # two of the same: nothing would change
        want, x = [], us[0].lo
        for i, v in enumerate(order):                 # the same stretch of wall, the same gaps, in the new order
            if i:
                x += max(gaps[i - 1], st.gap(order[i - 1], v))
            want.append(x)
            x += v.w
        st.put(wall, order, want)
        bad = new_in(st.problems(), before)
        if bad:
            st.back(was)
            got = st.solve(wall, order, want)
            if got is not None:
                st.put(wall, order, got[1])
                if new_in(st.problems(), before):
                    st.back(was)
                    got = None
            if got is None:
                if first is None:
                    first = (bad[0], us[(at + d) % n].name)
                if strict:
                    break
                continue
        if first is not None:
            t = u"{0}, so it went on to the next place with clearance.".format(first[0])
        elif to == at + d * k:
            t = u"Changed places with {0}.".format(us[to].name)
        else:
            t = u"Went round to the {0} end, the others closed up.".format(words(wall)[0 if d > 0 else 1])
        return Result(True, t, st.save(), (it.key, wall, it.along))
    if first is None:
        return Result(False, u"Only the same items on this wall: nothing to change places with.")
    return Result(False, u"No clearance: {0}. Nothing moved.".format(first[0]))


def _nudge(st, sel, d, strict):
    it = st.find(sel)
    if it is None:
        return Result(False, u"This item follows the equipment it serves: move that instead.")
    us, at = st.unit_of(it)
    wall, before = it.wall, st.problems()
    xs = [u.lo for u in us]
    xs[at] += d
    step = 1 if d > 0 else -1
    i, pushed = at + step, []
    while 0 <= i < len(us):
        a, b = (i - 1, i) if d > 0 else (i, i + 1)
        over = xs[a] + us[a].w + st.gap(us[a], us[b]) - xs[b]
        if over <= L.TOL:
            break
        xs[i] += step * over
        pushed.append(us[i].name)
        i += step
    st.put(wall, us, xs)
    bad = new_in(st.problems(), before)
    if bad:
        lo, hi = S.span(it.wall, st.W, st.D)
        if min(xs) < lo - L.TOL or max([x + u.w for x, u in zip(xs, us)]) > hi + L.TOL:
            bad = [u"the corner is there"]
        return Result(False, u"No clearance: {0}. Nothing moved.".format(bad[0]))
    t = u"Moved {0:g}\" {1}".format(abs(d), words(wall)[0 if d < 0 else 1])
    return Result(True, t + (u", pushing {0}.".format(u", ".join(pushed)) if pushed else u"."), st.save(),
                  _where(st, it, sel))


def _where(st, it, sel):
    if sel[0] in C.HOT_KEYS and it.key == "hood":
        at, hot = _hot_at(st, sel)
        if at is not None:
            return (sel[0], it.wall, hot[at].along)
    return (it.key, it.wall, it.along)


def _to_wall(st, sel, wall, strict):
    it = st.find(sel)
    if it is None or it.key == "hood":
        return Result(False, u"The hood and the cook line stay on the hood wall.")
    if wall == it.wall:
        return Result(True, u"", st.save(), (it.key, wall, it.along))
    us, at = st.unit_of(it)
    u = us[at]
    if any(i.key == "hood" for i in u.items):
        return Result(False, u"It is kept together with the hood, which stays on the hood wall.")
    if st.insert(u, wall, u.lo, st.problems()):
        return Result(True, u"{0}: now on the {1}.".format(u.name, SIDE[wall]), st.save(), (it.key, wall, it.along))
    return Result(False, u"No room with clearance for {0} on the {1}. Nothing moved.".format(u.name, SIDE[wall]))


def _run(fn, cfg, sc, sel, arg, can_grow):
    c = capture(cfg, sc)
    if not any(r[0] == "hood" for r in c.arrange["items"]) and sel[0] in C.HOT_KEYS + ("hood",):
        return Result(False, u"There is no hood in this layout to move.")
    r = fn(State(c), sel, arg, False)
    if not r.ok and c.splash_mode == "gap":           # too tight for the 12" by the cleaning sinks: splash guards
        st = State(c)
        st.guard = True
        q = fn(st, sel, arg, False)
        if q.ok:
            q.text += u" Less than {0:g}\" from a cleaning sink: splash guard.".format(c.splash_gap)
            r = q
    if r.ok or not can_grow:
        return r
    best = None
    for ax, lbl in (("W", u"longer"), ("D", u"deeper")):
        def at(inch):
            g = capture(c, sc)
            w = dict(zip("WD", size(c)))[ax] + inch
            if getattr(g, ax):
                setattr(g, ax, w)
            else:
                g.arrange[ax] = w
            return fn(State(g), sel, arg, True)
        lo, hi = 0, GROW_MAX
        got = at(hi)
        if not got.ok:
            continue
        while hi - lo > GROW_STEP:
            mid = (lo + hi) // (2 * GROW_STEP) * GROW_STEP
            q = at(mid)
            if q.ok:
                hi, got = mid, q
            else:
                lo = mid
        area = hi * (size(c)[1] if ax == "W" else size(c)[0])
        if best is None or area < best[0]:
            best = (area, u"Make the room {0} {1} and move it".format(C.fmt_ft_in(hi), lbl), got)
    if best is not None:
        r.grow = (best[1], best[2].cfg, best[2].sel)
    return r


def move(cfg, sc, sel, d, can_grow=True):
    """Change places with the neighbour (d: -1 low side, +1 high side of the wall)."""
    return _run(_move_hot if sel[0] in C.HOT_KEYS else _move_unit, cfg, sc, sel, d, can_grow)


def nudge(cfg, sc, sel, inches, can_grow=True):
    return _run(_nudge, cfg, sc, sel, float(inches), can_grow)


def to_wall(cfg, sc, sel, wall, can_grow=True):
    return _run(_to_wall, cfg, sc, sel, wall, can_grow)


def _fits(st, sel, _arg, _strict):
    bad = [t for _k, t in st.failures] + new_in(st.problems(), {})
    if bad:
        return Result(False, u"No clearance: {0}.".format(bad[0]))
    it = st.find(sel)
    return Result(True, u"", st.save(), sel if it is None else _where(st, it, sel))


def fits(cfg, sc, sel, can_grow=True):
    """Is there room for what was added or swapped in an arranged kitchen? If not: why, and the larger room that would do."""
    r = _run(_fits, cfg, sc, sel or ("", "back", 0.0), None, can_grow)
    if r.grow:
        r.grow = (r.grow[0].replace(u" and move it", u""),) + tuple(r.grow[1:])
    return r


def tie(cfg, sc, sel, d):
    """Keep together with the neighbour on that side from now on."""
    st = State(capture(cfg, sc))
    it = st.find(sel)
    us, at = st.unit_of(it) if it is not None else ([], None)
    if at is None or not 0 <= at + d < len(us):
        return Result(False, u"Nothing on that side.")
    g = max([i.g for i in st.items]) + 1
    for i in us[at].items + us[at + d].items:
        i.g = g
    return Result(True, u"{0} and {1} now move together.".format(us[at].name, us[at + d].name), st.save(),
                  _where(st, it, sel))


def untie(cfg, sc, sel):
    st = State(capture(cfg, sc))
    it = st.find(sel)
    if it is None or not it.g:
        return Result(False, u"It already moves on its own.")
    g = it.g
    for i in st.items:
        if i.g == g:
            i.g = 0
    return Result(True, u"They move on their own again.", st.save(), _where(st, it, sel))


def drop(cfg, sel):
    """Take that very item out of the arrangement (its count goes down with it)."""
    st = State(cfg)
    it = st.find(sel)
    if it is not None and it.key != "hood":
        st.items.remove(it)
        left = [i for i in st.items if i.g and i.g == it.g]
        if len(left) == 1:
            left[0].g = 0
    return st.save()
