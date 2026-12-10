# -*- coding: utf-8 -*-
"""Dimension text placement: no text on top of other text, tags or dimension lines (03_Engine.md section 11).

Pure Python (no Revit), so it is tested offline. revit_io.arrange_text reads the view into Texts and obstacle
boxes, calls arrange, and writes the moves back to the segments' TextPosition.

A drafter's moves, in the order tried for each text:
  1. leave it where Revit put it;
  2. slide it along its segment, staying between the witness lines;
  3. put it on the other side of the dimension line;
  4. lift it further off the line;
  5. for the first or last segment, put it past the end of the string.
The first position clear of every obstacle and every text already placed wins; a text with no clear position
stays where it was and is reported."""


class Text(object):
    """One segment's text. c: centre (x, y); u: unit vector along the dimension line; side: unit normal toward
    the side the text sits on; w, h: text width and height (model feet); off: distance from the line to the
    text centre; seg: (lo, hi) of the segment along u, measured from c (lo < 0 < hi); end: -1 first segment,
    1 last, 0 inner (2 when the string has one segment: both ends free)."""

    def __init__(self, key, c, u, side, w, h, off, seg, end=0, owner=None):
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

    def box(self, c=None):
        c = c or self.c
        ex = abs(self.u[0]) * self.w / 2.0 + abs(self.side[0]) * self.h / 2.0
        ey = abs(self.u[1]) * self.w / 2.0 + abs(self.side[1]) * self.h / 2.0
        return (c[0] - ex, c[1] - ey, c[0] + ex, c[1] + ey)

    def candidates(self, gap):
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
        out.append(at(0.0, -2.0 * self.off))                      # other side of the line
        for k in (1, 2):
            out.append(at(0.0, k * (self.h + gap)))               # further off the line
        if self.end in (-1, 2):
            out.append(at(self.seg[0] - self.w / 2.0 - gap, 0.0))  # past the first witness line
        if self.end in (1, 2):
            out.append(at(self.seg[1] + self.w / 2.0 + gap, 0.0))  # past the last one
        return out


def overlap(a, b, gap=0.0):
    return a[0] < b[2] + gap and b[0] < a[2] + gap and a[1] < b[3] + gap and b[1] < a[3] + gap


def line_box(p, q, half):
    """A thin box around the segment p-q (axis-aligned lines; others get their bounding box)."""
    return (min(p[0], q[0]) - half, min(p[1], q[1]) - half, max(p[0], q[0]) + half, max(p[1], q[1]) + half)


def arrange(texts, obstacles, gap=0.0):
    """texts: [Text] in placing order (texts placed first keep their spot when two collide).
    obstacles: [(x0, y0, x1, y1)] or [((x0, y0, x1, y1), owner)] that do not move: other text, tags,
    dimension lines (a text ignores the obstacles of its own owner).
    Returns ({key: new centre} for the texts that moved, [keys of texts left overlapping])."""
    taken = [o if len(o) == 2 else (o, None) for o in obstacles]
    moved, stuck = {}, []
    for t in texts:
        best = None
        for c in t.candidates(gap):
            b = t.box(c)
            if not any(overlap(b, o, gap) for o, ow in taken if ow is None or ow != t.owner):
                best = c
                break
        if best is None:
            stuck.append(t.key)
            best = t.c
        elif best != t.c:
            moved[t.key] = best
        taken.append((t.box(best), None))      # texts of one string must not overlap each other either
    return moved, stuck
