# -*- coding: utf-8 -*-
"""Where the short names go on the plan, so no two overlap: each is tried in the middle of its item, then shifted
within it; a name larger than its item (GFCI, SF...) beside it, the wall first. The smaller wordings of a name come
after its full one. One with no free place is left out: the item's tooltip says it, and zooming in makes room.
All in screen units, y down. (Pure: no WPF, no Revit; CPython and IronPython.)"""

INK_H = 0.72          # a line's letters take this much of its height: the rest is blank, above and below
GAP = 1.5


class Label(object):
    """rect: the item (x0, y0, x1, y1). words: [(text, font size, width, height)], the best first. rank: the lower
    are placed first. out: unit vector to the wall behind the item. corner: begin at the item's top left corner, not
    its middle. bound: the rect it has to stay in. clear: the rects of other items that a name larger than its own item
    may not stand on, where it would read as theirs."""

    def __init__(self, rect, words, rank=0, out=None, corner=False, bound=None, clear=()):
        self.rect, self.words, self.rank = rect, words, rank
        self.out, self.corner, self.bound, self.clear = out, corner, bound, clear


def box(cx, cy, w, h):
    """The letters of a text w x h centred at (cx, cy)."""
    k = h * INK_H / 2.0
    return (cx - w / 2.0, cy - k, cx + w / 2.0, cy + k)


def hit(a, b, gap=GAP):
    return a[0] < b[2] + gap and b[0] < a[2] + gap and a[1] < b[3] + gap and b[1] < a[3] + gap


def inside(a, b, tol=0.5):
    return a[0] >= b[0] - tol and a[1] >= b[1] - tol and a[2] <= b[2] + tol and a[3] <= b[3] + tol


def spots(lb, w, h):
    """Centres to try for a text w x h, the best first."""
    x0, y0, x1, y1 = lb.rect
    cx, cy = (x0 + x1) / 2.0, (y0 + y1) / 2.0
    sx, sy = (x1 - x0 - w) / 2.0 - 1.0, (y1 - y0 - h * INK_H) / 2.0 - 1.0          # the room to shift within the item
    if sx >= 0.0 and sy >= 0.0:
        steps = (-1.0, -0.75, -0.5, -0.25, 0.0, 0.25, 0.5, 0.75, 1.0)
        at = [(cx + i * sx, cy + j * sy) for i in steps for j in steps]
        if lb.corner:                                    # clear of the outline
            at = [p for p in at if abs(p[0] - cx) <= max(sx - 3.0, 0.0) and abs(p[1] - cy) <= max(sy - 2.0, 0.0)]
        ax, ay = (cx - sx, cy - sy) if lb.corner else (cx, cy)
        return sorted(at, key=lambda p: ((p[0] - ax) ** 2 + (p[1] - ay) ** 2, p))
    if lb.out is None:
        return [(cx, cy)]
    ox, oy = lb.out
    wide = abs(oy) > abs(ox)                             # the wall runs across the screen
    out, along = [], (x1 - x0 if wide else y1 - y0) / 2.0
    size = w if wide else h * INK_H
    deep = ((y1 - y0 if wide else x1 - x0) + (h * INK_H if wide else w)) / 2.0 + 1.0
    for d in (deep, 0.0, -deep):                         # on the wall, on the item, in front of it
        for s in (0.0, 0.5, -0.5, 1.0, -1.0):
            t = s * (along + size / 2.0)
            out.append((cx + ox * d + (t if wide else 0.0), cy + oy * d + (0.0 if wide else t)))
    return out


def place(labels, taken=()):
    """[(Label, its wording, (cx, cy))] of those that have a place, clear of each other and of the taken boxes."""
    used, out = list(taken), []
    for lb in sorted(labels, key=lambda b: (b.rank, -(b.rect[2] - b.rect[0]) * (b.rect[3] - b.rect[1]))):
        for word in lb.words:
            at = next((p for p in spots(lb, word[2], word[3]) if _free(lb, box(p[0], p[1], word[2], word[3]), used)), None)
            if at is not None:
                used.append(box(at[0], at[1], word[2], word[3]))
                out.append((lb, word, at))
                break
    return out


def _free(lb, b, used):
    if lb.bound is not None and not inside(b, lb.bound):
        return False
    if any(hit(b, u) for u in used):
        return False
    return inside(b, lb.rect) or not any(hit(b, u, 0.0) for u in lb.clear)
