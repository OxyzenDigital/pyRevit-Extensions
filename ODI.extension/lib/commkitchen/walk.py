# -*- coding: utf-8 -*-
"""Walking distance on the kitchen floor: around the equipment, not through it (the hand sink reach, FDA 5-204.11
"conveniently located" - measured as a worker walks it). A 6" grid, 4-way steps (the aisles run square to the
walls), so with nothing in the way it is the straight-line distance along the aisles (Manhattan), and a counter or a
cook line between two points makes it the way round. Pure Python."""

from collections import deque

STEP = 6.0


def _in_poly(x, y, poly):
    inside = False
    n = len(poly)
    for k in range(n):
        x0, y0 = poly[k]
        x1, y1 = poly[(k + 1) % n]
        if (y0 > y) != (y1 > y) and x < x0 + (y - y0) * (x1 - x0) / (y1 - y0):
            inside = not inside
    return inside


class Walk(object):
    def __init__(self, W, D, blocks, poly=None, step=STEP, reach=None):
        """reach: no need to know a walk longer than this (in): the search stops there."""
        self.W, self.D, self.s = float(W), float(D), float(step)
        self.cap = int(reach / step) + 3 if reach else 1 << 30
        self.nx = max(1, int(W / step + 0.999))
        self.ny = max(1, int(D / step + 0.999))
        nx, ny, s = self.nx, self.ny, self.s
        free = bytearray(b"\x01") * (nx * ny)
        if poly:
            for j in range(ny):
                y = (j + 0.5) * s
                for i in range(nx):
                    if not _in_poly((i + 0.5) * s, y, poly):
                        free[j * nx + i] = 0
        for r in blocks:                          # cells whose centre is inside a body
            i0 = max(0, int((r[0] + 0.5) / s - 0.5 + 0.999))
            i1 = min(nx - 1, int((r[2] - 0.5) / s - 0.5))
            j0 = max(0, int((r[1] + 0.5) / s - 0.5 + 0.999))
            j1 = min(ny - 1, int((r[3] - 0.5) / s - 0.5))
            for j in range(j0, j1 + 1):
                b = j * nx
                for i in range(i0, i1 + 1):
                    free[b + i] = 0
        self.free = free
        self.fields = {}

    def cell(self, p):
        """The free cell nearest the point (a point at a counter's edge stands in front of it)."""
        nx, ny, s = self.nx, self.ny, self.s
        ci = min(max(int(p[0] / s), 0), nx - 1)
        cj = min(max(int(p[1] / s), 0), ny - 1)
        if self.free[cj * nx + ci]:
            return cj * nx + ci
        for r in range(1, 5):
            best = None
            for j in range(cj - r, cj + r + 1):
                for i in range(ci - r, ci + r + 1):
                    if 0 <= i < nx and 0 <= j < ny and self.free[j * nx + i]:
                        d = abs((i + 0.5) * s - p[0]) + abs((j + 0.5) * s - p[1])
                        if best is None or d < best[0]:
                            best = (d, j * nx + i)
            if best is not None:
                return best[1]
        return cj * nx + ci

    def field(self, c):
        """Steps from cell c to every cell (-1: no way there)."""
        got = self.fields.get(c)
        if got is not None:
            return got
        nx, ny, free, cap = self.nx, self.ny, self.free, self.cap
        dist = [-1] * (nx * ny)
        dist[c] = 0
        q = deque([c])
        pop, push = q.popleft, q.append
        while q:
            k = pop()
            d = dist[k] + 1
            if d > cap:
                break
            i = k % nx
            if i > 0 and dist[k - 1] < 0 and free[k - 1]:
                dist[k - 1] = d
                push(k - 1)
            if i < nx - 1 and dist[k + 1] < 0 and free[k + 1]:
                dist[k + 1] = d
                push(k + 1)
            if k >= nx and dist[k - nx] < 0 and free[k - nx]:
                dist[k - nx] = d
                push(k - nx)
            if k < nx * (ny - 1) and dist[k + nx] < 0 and free[k + nx]:
                dist[k + nx] = d
                push(k + nx)
        self.fields[c] = dist
        return dist

    def dist(self, p, q):
        """Inches walked from p to q. Nothing in the way: the Manhattan distance itself (no grid rounding);
        no way at all: a very long way."""
        man = abs(p[0] - q[0]) + abs(p[1] - q[1])
        a, b = self.cell(p), self.cell(q)
        n = self.field(a)[b]
        if n < 0:                                  # no way, or beyond the reach searched
            return max(man, (self.cap + 1) * self.s) if self.cap < 1 << 30 else 1e6
        g = n * self.s
        return man if g <= man + 2.0 * self.s + 0.01 else g
