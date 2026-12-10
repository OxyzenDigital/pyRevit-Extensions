# -*- coding: utf-8 -*-
"""Clean Up Annotations: dimensions, tags and notes free of each other and at legible distances
(03_Engine.md section 13).

Pure Python (no Revit), tested offline. tidy_io reads the view into Strings and Annots, calls plan, previews the
result and writes the moves. Three passes, in a drafter's order:
  1. parallel dimension strings over the same stretch sit at least `spacing` apart on paper, stacked away from
     what they measure (the nearest string stays, the next goes out, and so on);
  2. dimension text is placed clear of other text and lines, and of walls and fixtures where a spot allows it
     (textfit);
  3. tags and text notes on a dimension, its text or another annotation go to the nearest clear spot, ring by
     ring; one on a wall or fixture moves only if a clear spot is close.
Pinned elements never move; they are obstacles like everything else. Model units throughout (feet)."""

from autodim import textfit as TF


class Str(object):
    """A linear dimension string. u: unit direction of its line; pos: the line's offset along n = (-u.y, u.x);
    a, b: its extent along u; side: +1 / -1 the side of the line (along n) its witness lines run to the measured
    elements, 0 unknown; texts: [textfit.Text] of its segments (owner = id); movable: not pinned."""

    def __init__(self, sid, u, pos, a, b, side=0, texts=(), movable=True, h=0.0):
        self.id = sid
        self.u = u
        self.n = (-u[1], u[0])
        self.pos = pos
        self.a, self.b = min(a, b), max(a, b)
        self.side = side
        self.texts = list(texts)
        self.movable = movable
        self.h = h              # its text height (line box thickness)

    def line_box(self, pos=None):
        p = self.pos if pos is None else pos
        n, u = self.n, self.u
        p0 = (u[0] * self.a + n[0] * p, u[1] * self.a + n[1] * p)
        p1 = (u[0] * self.b + n[0] * p, u[1] * self.b + n[1] * p)
        return TF.line_box(p0, p1, 0.02 * max(self.h, 0.01))


class Annot(object):
    """A tag, room tag or text note: its box; kind "tag" / "text"; movable: not pinned; leader: has one."""

    def __init__(self, aid, box, kind=u"tag", movable=True, leader=False):
        self.own = None         # the box of the element it tags: it may sit on that one
        self.id = aid
        self.box = box
        self.kind = kind
        self.movable = movable
        self.leader = leader


def _canon(u):
    return u if (u[0] > 1e-6 or (abs(u[0]) <= 1e-6 and u[1] > 0)) else (-u[0], -u[1])


def _same_dir(a, b, tol=1e-3):
    return abs(a[0] * b[1] - a[1] * b[0]) < tol


def respace(strings, spacing, tol=1e-4):
    """{string id: shift along its n} so parallel strings over a common stretch are `spacing` apart, stacked
    outward from what they measure. Strings with an unknown side, or no neighbour too close, stay."""
    shift = {}
    groups = []
    for s in strings:
        for g in groups:
            if _same_dir(g[0].u, s.u):
                g.append(s)
                break
        else:
            groups.append([s])
    for g in groups:
        c = _canon(g[0].u)
        n = (-c[1], c[0])
        for side in (1, -1):
            # out: away from the elements; key: distance outward along that
            mem = []
            for s in g:
                sn = 1 if (s.n[0] * n[0] + s.n[1] * n[1]) > 0 else -1     # s.n against the group's n
                sd = s.side * sn                                           # its element side in group terms
                if sd == -side:            # elements on the -side: strings stack toward +side, out = +side
                    pos = s.pos * sn
                    su = 1 if (s.u[0] * c[0] + s.u[1] * c[1]) > 0 else -1
                    ext = (s.a, s.b) if su > 0 else (-s.b, -s.a)       # its extent along the group's c
                    mem.append([pos * side, s, sn, ext])
            mem.sort(key=lambda m: (m[0], 0 if not m[1].movable else 1))
            placed = []
            for m in mem:
                k, s, sn, e = m
                if s.movable:
                    need = k
                    moved = True
                    while moved:            # past every settled string over the same stretch that is too close
                        moved = False
                        for k2, e2 in placed:
                            if e2[0] < e[1] - tol and e[0] < e2[1] - tol and abs(need - k2) < spacing - tol:
                                need = k2 + spacing
                                moved = True
                    if need - k > tol:
                        shift[s.id] = (need - k) * side * sn   # along s.n
                        k = need
                placed.append((k, e))
    return shift


def separate(strings, shift, spacing, can_move=None, tol=1e-4, rounds=12):
    """After respace: parallel strings over a common stretch (not just touching end to end) still closer than
    `spacing` - strings facing each other (their elements on opposite sides) or with an unknown side - are pushed
    apart, half each, or all of it on the one that may move. Updates and returns `shift` ({id: shift along s.n})."""
    can_move = can_move or (lambda s: s.movable)
    groups = []
    for s in strings:
        for g in groups:
            if _same_dir(g[0].u, s.u):
                g.append(s)
                break
        else:
            groups.append([s])
    for g in groups:
        c = _canon(g[0].u)
        n = (-c[1], c[0])
        sn = dict((s.id, 1 if (s.n[0] * n[0] + s.n[1] * n[1]) > 0 else -1) for s in g)
        ext = {}
        for s in g:
            su = 1 if (s.u[0] * c[0] + s.u[1] * c[1]) > 0 else -1
            ext[s.id] = (s.a, s.b) if su > 0 else (-s.b, -s.a)
        for _r in range(rounds):
            changed = False
            k = dict((s.id, (s.pos + shift.get(s.id, 0.0)) * sn[s.id]) for s in g)
            order = sorted(g, key=lambda s: k[s.id])
            for i, lo in enumerate(order):
                for hi in order[i + 1:]:
                    gap = k[hi.id] - k[lo.id]
                    if gap >= spacing - tol:
                        break                   # sorted: the rest are farther
                    e1, e2 = ext[lo.id], ext[hi.id]
                    if min(e1[1], e2[1]) - max(e1[0], e2[0]) <= tol:
                        continue                # end to end or apart along the line
                    need = spacing - gap
                    m_lo, m_hi = can_move(lo), can_move(hi)
                    if not (m_lo or m_hi):
                        continue
                    d_lo = need / 2.0 if (m_lo and m_hi) else (need if m_lo else 0.0)
                    d_hi = need - d_lo
                    if d_lo:
                        shift[lo.id] = shift.get(lo.id, 0.0) - d_lo * sn[lo.id]
                        k[lo.id] -= d_lo
                    if d_hi:
                        shift[hi.id] = shift.get(hi.id, 0.0) + d_hi * sn[hi.id]
                        k[hi.id] += d_hi
                    changed = True
            if not changed:
                break
    return shift


def _shifted(t, d):
    """A copy of text t moved by d (dx, dy)."""
    t2 = TF.Text(t.key, (t.c[0] + d[0], t.c[1] + d[1]), t.u, t.side, t.w, t.h, t.off, t.seg, t.end, t.owner,
                 t.below, t.down)
    return t2


def align(strings, ids, tol=1e-3):
    """Move the strings `ids` onto the line of the first: ({string id: (dx, dy)}, None) or ({}, why not).
    They must be parallel, movable, and not run over the same stretch (they would sit on each other)."""
    by = dict((s.id, s) for s in strings)
    ss = [by[i] for i in ids if i in by]
    if len(ss) < 2:
        return {}, u"Pick two or more dimension strings."
    t = ss[0]
    moves, spans = {}, []
    for s in ss:
        d = s.u[0] * t.u[0] + s.u[1] * t.u[1]
        if abs(abs(d) - 1.0) > 1e-3:
            return {}, u"Only parallel strings line up."
        sg = 1 if d > 0 else -1
        spans.append(((s.a, s.b) if sg > 0 else (-s.b, -s.a), s))
        k = t.pos - s.pos * sg                      # along t.n
        if abs(k) > tol:
            if not s.movable:
                return {}, u"A pinned string can't move: unpin it or click it first (the line others join)."
            moves[s.id] = (k * t.n[0], k * t.n[1])
    spans.sort(key=lambda x: x[0][0])
    for (e1, _s1), (e2, _s2) in zip(spans, spans[1:]):
        if e2[0] < e1[1] - tol:
            return {}, u"Two of these run over the same stretch: on one line they would sit on each other."
    return moves, None


def _ring(box, step, rings, dirs=16):
    """Offsets (dx, dy) around a box, nearest first: rings of `dirs` directions, `step` apart."""
    import math
    out = []
    for k in range(1, rings + 1):
        r = k * step
        for j in range(dirs):
            a = 2.0 * math.pi * j / dirs
            out.append((r * math.cos(a), r * math.sin(a)))
    return out


def _move_box(b, d):
    return (b[0] + d[0], b[1] + d[1], b[2] + d[0], b[3] + d[1])


def off_marks(strings, shift, marks, step, reach, can_move=None):
    """Strings whose line runs through a section / elevation head (marks of kind "head") go outward, away from
    what they measure, by `step` until clear, at most `reach`. Updates and returns `shift`."""
    can_move = can_move or (lambda s: s.movable)
    heads = [b for b, k in marks if k == "head"]
    if not heads or step <= 0:
        return shift
    for s in strings:
        if not can_move(s) or s.side == 0:
            continue
        k0 = shift.get(s.id, 0.0)
        if not any(TF.overlap(s.line_box(s.pos + k0), h) for h in heads):
            continue
        out = -s.side                       # away from the measured elements, along s.n
        k = k0
        moved = 0.0
        while moved < reach - 1e-9:
            k += out * step
            moved += step
            if not any(TF.overlap(s.line_box(s.pos + k), h) for h in heads):
                shift[s.id] = k
                break
    return shift


def plan(strings, annots, soft=(), spacing=0.0, gap=0.0, step=0.0, reach=0.0, soft_reach=0.0,
         do_space=True, do_text=True, do_annots=True, only=None, marks=(), annot_gap=None):
    """The moves, in model feet:
      {"strings": {id: (dx, dy)}, "texts": {(id, seg): (x, y) new centre}, "annots": {id: (dx, dy)},
       "stuck": [keys left overlapping], "on_model": [text keys left on walls / fixtures],
       "before": overlaps before, "after": overlaps after}
    spacing: between parallel strings; gap: between texts; step / reach: the ring step and the farthest a tag or
    note goes; soft_reach: the farthest one goes only to get off a wall or fixture. only: ids allowed to move
    (the selection); None = everything not pinned. marks: [(box, kind)] section / elevation heads ("head"), section
    lines and callout outlines ("line"): they never move; dimension text, tags and notes keep clear of heads, and
    off lines where a spot is close (like walls); a string through a head moves off it. annot_gap: between tags and notes (default gap)."""
    annot_gap = gap if annot_gap is None else annot_gap
    mark_boxes = [b for b, k in marks if k == "head"]          # heads: nothing on them
    def may(i):
        return only is None or i in only
    out = {"strings": {}, "texts": {}, "annots": {}, "stuck": [], "on_model": []}
    soft = list(soft) + [b for b, k in marks if k != "head"]   # section lines, callouts: off them if a spot is close
    # 1. strings apart
    shift = respace([s for s in strings], spacing) if (do_space and spacing > 0) else {}
    shift = dict((i, v) for i, v in shift.items() if may(i))
    if do_space and spacing > 0:            # facing / unknown-side strings still too close: apart
        shift = separate(strings, shift, spacing, lambda s: s.movable and may(s.id))
    if do_space and marks:                  # off section / elevation heads, then apart again
        shift = off_marks(strings, shift, marks, spacing / 2.0 if spacing > 0 else step, 4 * max(spacing, step),
                          lambda s: s.movable and may(s.id))
        if spacing > 0:
            shift = separate(strings, shift, spacing, lambda s: s.movable and may(s.id))
    pos = {}
    for s in strings:
        k = shift.get(s.id, 0.0)
        pos[s.id] = s.pos + k
        if abs(k) > 1e-9:
            out["strings"][s.id] = (s.n[0] * k, s.n[1] * k)
    # texts where their string now is
    texts, fixed = [], []
    for s in strings:
        d = out["strings"].get(s.id, (0.0, 0.0))
        for t in s.texts:
            t2 = _shifted(t, d)
            free = s.movable and not getattr(s, "texts_fixed", False) and may(s.id) and do_text
            (texts if free else fixed).append(t2)
    lines = [(s.line_box(pos[s.id]), s.id) for s in strings]
    before = _count_overlaps([t for s in strings for t in s.texts], [(s.line_box(), s.id) for s in strings],
                             [a.box for a in annots], mark_boxes)
    # 2. dimension text
    obstacles = list(lines) + mark_boxes + [t.box() for t in fixed] + [a.box for a in annots if not (a.movable and may(a.id)
                                                                                      and do_annots)]
    placed = {}
    if texts:
        rep = {}
        moved, stuck = TF.arrange(texts, obstacles, gap, soft=soft, report=rep)
        out["texts"] = moved
        out["stuck"] += list(stuck)
        out["on_model"] = rep.get("on_model", [])
    for t in texts:
        placed[t.key] = t.box(out["texts"].get(t.key, t.c))
    text_boxes = list(placed.values()) + [t.box() for t in fixed]
    # 3. tags and notes
    taken = [b for b, _o in lines] + text_boxes + mark_boxes
    still = [a for a in annots if not (a.movable and may(a.id) and do_annots)]
    taken += [a.box for a in still]
    for a in sorted([a for a in annots if a.movable and may(a.id) and do_annots],
                    key=lambda a: -(a.box[2] - a.box[0]) * (a.box[3] - a.box[1])):
        b = a.box
        sa = soft if a.own is None else [o for o in soft if not _same_box(o, a.own)]
        hard = any(TF.overlap(b, o, annot_gap) for o in taken)
        on_soft = any(TF.overlap(b, o) for o in sa)
        if not hard and not on_soft:
            taken.append(b)
            continue
        best = fallback = None
        lim = reach if hard else soft_reach
        rings = int(lim / step) if step > 0 else 0
        for d in _ring(b, step, rings):
            nb = _move_box(b, d)
            if any(TF.overlap(nb, o, annot_gap) for o in taken):
                continue
            if not any(TF.overlap(nb, o) for o in sa):
                best = d
                break
            if fallback is None:
                fallback = d
        if best is None and hard:
            best = fallback
        if best is None:
            if hard:
                out["stuck"].append(a.id)
            taken.append(b)
            continue
        out["annots"][a.id] = best
        taken.append(_move_box(b, best))
    after_texts = []
    for s in strings:
        for t in s.texts:
            if t.key in out["texts"]:
                after_texts.append(TF.Text(t.key, out["texts"][t.key], t.u, t.side, t.w, t.h, t.off, t.seg,
                                           t.end, t.owner, t.below, t.down))
            else:
                after_texts.append(_shifted(t, out["strings"].get(s.id, (0.0, 0.0))))
    out["before"] = before
    out["after"] = _count_overlaps(after_texts, lines,
                                   [_move_box(a.box, out["annots"].get(a.id, (0.0, 0.0))) for a in annots],
                                   mark_boxes)
    return out


def _same_box(a, b, tol=1e-3):
    return all(abs(x - y) <= tol for x, y in zip(a, b))


def _count_overlaps(texts, lines, boxes, marks=()):
    """Pairs that touch: text-text, text-line (other strings), text-annotation, annotation-annotation,
    annotation-line, text or annotation on a marker."""
    n = 0
    for m in marks:
        n += sum(1 for t in texts if TF.overlap(t.box(), m)) + sum(1 for b in boxes if TF.overlap(b, m))
    tb = [(t.box(), t.owner) for t in texts]
    for i in range(len(tb)):
        for j in range(i + 1, len(tb)):
            if TF.overlap(tb[i][0], tb[j][0]):
                n += 1
        for lb, ow in lines:
            if ow != tb[i][1] and TF.overlap(tb[i][0], lb):
                n += 1
        for b in boxes:
            if TF.overlap(tb[i][0], b):
                n += 1
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            if TF.overlap(boxes[i], boxes[j]):
                n += 1
        for lb, _ow in lines:
            if TF.overlap(boxes[i], lb):
                n += 1
    return n
