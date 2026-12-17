# -*- coding: utf-8 -*-
"""CPython checks of a room's sides and their moves (lib/odishared/roomoutline.py; roomwalls.py only parses here).

Run:  python dev_tools/verify_roomwalls.py
"""

import ast
import math
import os
import sys

LIB_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ODI.extension", "lib")
sys.path.insert(0, LIB_DIR)

from odishared import roomoutline as RO  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    print(("ok    " if cond else "FAIL  ") + msg)


with open(os.path.join(LIB_DIR, "odishared", "roomwalls.py"), encoding="utf-8") as f:
    ast.parse(f.read())

box = [((0.0, 0.0), 1), ((10.0, 0.0), 2), ((10.0, 4.0), 3), ((10.0, 8.0), 4), ((0.0, 8.0), 5)]
pts, ids = RO.outline(box)
check(pts == [(0.0, 0.0), (10.0, 0.0), (10.0, 8.0), (0.0, 8.0)], "two walls in line are one side")
check(ids == [[1], [2, 3], [4], [5]], "each side has its walls")
back, bids = RO.outline([(p, i) for (p, _j), i in zip(box[::-1], [4, 3, 2, 1, 5])])
check(RO.area(back) > 0 and RO.same(back, pts), "a clockwise outline is turned round")
check(all(sorted(bids[back.index(p)]) == sorted(ids[k]) for k, p in enumerate(pts)), "and its sides keep their walls")
check(RO.outline(box[1:] + box[:1]) is not None and len(RO.outline(box[3:] + box[:3])[1][0]) == 1,
      "the first point may be anywhere")
start_mid = RO.outline([((10.0, 4.0), 3), ((10.0, 8.0), 4), ((0.0, 8.0), 5), ((0.0, 0.0), 1), ((10.0, 0.0), 2)])
check(sorted(map(sorted, start_mid[1])) == [[1], [2, 3], [4], [5]], "also in the middle of a side")
check(RO.outline([((0.0, 0.0), 1), ((10.0, 0.0), 2), ((9.0, 8.0), 3), ((0.0, 8.0), 4)]) is None, "a slanted wall: not square")
out = [RO.outward(pts[i], pts[(i + 1) % 4]) for i in range(4)]
check(out == [(0.0, -1.0), (1.0, 0.0), (0.0, 1.0), (-1.0, 0.0)], "sides face out")
check(RO.same(RO.moved(pts, {1: 2.0, 2: 1.0}), [(0, 0), (12, 0), (12, 9), (0, 9)]), "two sides move, the corners follow")
ell = [(0.0, 0.0), (10.0, 0.0), (10.0, 4.0), (6.0, 4.0), (6.0, 8.0), (0.0, 8.0)]
check(RO.same(RO.moved(ell, {3: 1.0}), [(0, 0), (10, 0), (10, 4), (7, 4), (7, 8), (0, 8)]), "an L keeps its other walls")
check(not RO.same(pts, RO.moved(pts, {0: 0.1})), "a small move is seen")
c, s = math.cos(0.5), math.sin(0.5)
turned = [(x * c - y * s, x * s + y * c) for x, y in pts]
check(RO.outline([(p, i) for i, p in enumerate(turned)]) is not None, "a room turned in plan is square too")
check(abs(RO.area(RO.moved(turned, {2: 1.0})) - 90.0) < 1e-6, "and its walls move square to themselves")
check(abs(RO.ray(pts, 1.0, 1.0, 1.0, 0.0) - 9.0) < 1e-9 and RO.ray(pts, 20.0, 1.0, 1.0, 0.0) is None, "distance to the wall ahead")
(f0, f1), (t0, t1) = RO.span([(12.0, 2.0), (13.0, 5.0)], pts[1], out[1])
check((f0, f1, t0, t1) == (2.0, 3.0, 2.0, 5.0), "how far out and where along a thing is")

print("{0} failure(s)".format(len(FAILS)))
sys.exit(1 if FAILS else 0)
