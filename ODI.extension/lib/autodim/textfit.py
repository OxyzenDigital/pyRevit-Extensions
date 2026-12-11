# -*- coding: utf-8 -*-
"""Dimension text placement: no text on top of other text, tags or dimension lines, and where it can be helped,
not on walls, fixtures or door swings either (03_Engine.md section 11).

Pure Python (no Revit), so it is tested offline. revit_io.arrange_text reads the view into Texts and obstacle
boxes, calls arrange, and writes the moves back to the segments' TextPosition.

A drafter's moves, in the order tried for each text - nearest first, so a text never lands far from its segment:
  1. leave it where Revit put it;
  2. slide it along its segment, staying between the witness lines;
  3. offset it: lift it one text height off the line;
  4. pull it aside by its own width, just past a witness line (the outer one first for an end segment);
  5. put it on the other side of the dimension line;
  then, only to get clear of other text and lines: lifted and aside, further left or right a width at a time.
The first position clear of every obstacle and every text already placed wins. Model geometry (walls, fixtures,
door swings) is a soft obstacle, kept clear of only by the near moves (1-5): when none of them clears it, the
nearest position clear of the text and lines is taken (text over a wall line still reads; text on text does not).
Tags are not obstacles here: dimension text comes first, and tags move off it. A text with no clear position at all
stays where it was and is reported."""


PAST_STEPS = 4      # how many text widths a segment's text may step past its witness lines


class Text(object):
    """One segment's text. c: centre (x, y); u: unit vector along the dimension line; side: unit normal toward
    the side the text sits on; w, h: text width and height (model feet); off: distance from the line to the
    text centre; seg: (lo, hi) of the segment along u, measured from c (lo < 0 < hi); end: -1 first segment,
    1 last, 0 inner (2 when the string has one segment: both ends free). below: depth of the text under it (a
    "TYP." or O.C. note Revit stacks beneath the value, toward the line), moved with it."""

    def __init__(self, key, c, u, side, w, h, off, seg, end=0, owner=None, below=0.0, down=None):
        self.key = key
        self.owner = owner      # obstacles with this owner (its own dimension line) do not count
        self.c = c
        self.u = u
        self.side = side
        self.w = w
        self.h = h
        self.off = off
        self.seg = seg
        self.end = end
        self.below = below
        self.down = down or (-side[0], -side[1])    # the text's own "down": where a stacked note goes

    def box(self, c=None):
        c = c or self.c
        ex = abs(self.u[0]) * self.w / 2.0 + abs(self.side[0]) * self.h / 2.0
        ey = abs(self.u[1]) * self.w / 2.0 + abs(self.side[1]) * self.h / 2.0
        b = (c[0] - ex, c[1] - ey, c[0] + ex, c[1] + ey)
        if self.below:
            # the stacked note hangs under the value text, in the text's own reading frame
            dx, dy = self.down[0] * self.below, self.down[1] * self.below
            b = (min(b[0], b[0] + dx), min(b[1], b[1] + dy), max(b[2], b[2] + dx), max(b[3], b[3] + dy))
        return b

    def candidates(self, gap):
        """Positions to try, nearest first; self.near is how many of them are near moves (see the module doc)."""
        c, u, s = self.c, self.u, self.side

        def at(t, k):
            return (c[0] + u[0] * t + s[0] * k, c[1] + u[1] * t + s[1] * k)
        out = [c]
        room = (self.seg[1] - self.seg[0] - self.w) / 2.0     # how far it may slide and stay inside
        mid = (self.seg[0] + self.seg[1]) / 2.0
        if room > 0:
            step = max(room / 3.0, self.w / 6.0)
            t = step
            while t <= room + 1e-9:
                out += [at(mid + t, 0.0), at(mid - t, 0.0)]
                t += step
        lift = self.h + gap
        out.append(at(0.0, lift))                                 # offset: one text height off the line
        hi_t = self.seg[1] + self.w / 2.0 + gap                   # aside by its own width, past a witness line
        lo_t = self.seg[0] - self.w / 2.0 - gap
        aside = [lo_t, hi_t] if self.end == -1 else [hi_t, lo_t]
        for t in aside:
            out.append(at(t, 0.0))
        out.append(at(0.0, -2.0 * self.off))                      # other side of the line
        if room > 0:
            out += [at(mid + room, -2.0 * self.off), at(mid - room, -2.0 * self.off)]
        self.near = len(out)
        for t in aside:                                           # aside and lifted
            out.append(at(t, lift))
        for t in aside:
            out.append(at(t, -2.0 * self.off))
        step = self.w + gap
        for k in range(1, PAST_STEPS):                            # further left / right, a width at a time
            for t in aside:
                out.append(at(t + (k * step if t > 0 else -k * step), 0.0))
        out.append(at(0.0, 2 * lift))
        out.append(at(0.0, -2.0 * self.off - lift))
        for k in range(1, PAST_STEPS):
            for t in aside:
                out.append(at(t + (k * step if t > 0 else -k * step), lift))
        return out


def overlap(a, b, gap=0.0):
    return a[0] < b[2] + gap and b[0] < a[2] + gap and a[1] < b[3] + gap and b[1] < a[3] + gap


def line_box(p, q, half):
    """A thin box around the segment p-q (axis-aligned lines; others get their bounding box)."""
    return (min(p[0], q[0]) - half, min(p[1], q[1]) - half, max(p[0], q[0]) + half, max(p[1], q[1]) + half)


def arrange(texts, obstacles, gap=0.0, soft=(), report=None):
    """texts: [Text] in placing order (texts placed first keep their spot when two collide).
    obstacles: [(x0, y0, x1, y1)] or [((x0, y0, x1, y1), owner)] that do not move: other text, tags,
    dimension lines (a text ignores the obstacles of its own owner).
    soft: [(x0, y0, x1, y1)] model geometry to keep clear of where a position allows it.
    report: a dict, given back with "on_model": [keys of texts left on model geometry].
    Returns ({key: new centre} for the texts that moved, [keys of texts left overlapping])."""
    taken = [o if len(o) == 2 else (o, None) for o in obstacles]
    soft = list(soft)
    moved, stuck, on_model = {}, [], []
    for t in texts:
        best = fallback = None
        cands = t.candidates(gap)
        near = getattr(t, "near", len(cands))
        for i, c in enumerate(cands):
            b = t.box(c)
            if any(overlap(b, o, gap) for o, ow in taken if ow is None or ow != t.owner):
                continue
            if i < near and not any(overlap(b, o) for o in soft):
                best = c
                break
            if fallback is None:
                fallback = c
                if i >= near:
                    break           # past the near moves: the nearest clear spot, wall or not
        if best is None and fallback is not None:
            best = fallback
            on_model.append(t.key)
        if best is None:
            stuck.append(t.key)
            best = t.c
        elif best != t.c:
            moved[t.key] = best
        taken.append((t.box(best), None))      # texts of one string must not overlap each other either
    if report is not None:
        report["on_model"] = on_model
    return moved, stuck


def _char_w(ch):
    """A character's width as a share of the text size (Revit's text size is about the capital height)."""
    if ch == u" ":
        return 0.35
    if ch in u"il.,:;'|!":
        return 0.3
    if ch in u"MWmw@%":
        return 1.15
    if ch.isupper() or ch.isdigit() or not ch.isalpha():
        return 0.9
    return 0.68


def wrapped_lines(text, width, size, factor=1.0):
    """How many lines a text note's text takes at `width` (model or paper units, as `size`): its own line breaks,
    and words wrapped where they pass the width."""
    if width <= 0 or size <= 0:
        return max(1, len([x for x in (text or u"").splitlines() if x.strip()]))
    n = 0
    for para in (text or u"").splitlines():
        if not para.strip():
            continue
        n += 1
        line = 0.0
        for k, word in enumerate(para.split(u" ")):
            ww = sum(_char_w(c) for c in word) * size * factor
            sp = _char_w(u" ") * size * factor if line > 0 else 0.0
            if line > 0 and line + sp + ww > width:
                n += 1
                line = ww
            else:
                line += sp + ww
    return max(1, n)
