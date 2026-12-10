# -*- coding: utf-8 -*-
"""CPython checks of the waste-water direction (lib/odishared/flow.py).

Run:  python dev_tools/verify_flow.py
"""

import ast
import os
import sys

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
sys.path.insert(0, LIB_DIR)

from odishared import flow as F  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    print(("ok    " if cond else "FAIL  ") + msg)


def near(a, b, tol=1e-6):
    return abs(F.signed(a - b)) < tol


ast.parse(open(os.path.join(LIB_DIR, "odishared", "compass.py"), encoding="utf-8").read())

# view <-> world: a plain view (right = +X, up = +Y)
R, UP = (1.0, 0.0), (0.0, 1.0)
check(near(F.to_world(0.0, R, UP), 90.0), "N on a plain view is +Y")
check(near(F.to_world(90.0, R, UP), 0.0), "E on a plain view is +X")
check(near(F.to_world(225.0, R, UP), 225.0), "SW on a plain view is 225")
# a view turned 30 degrees (right = 30 deg, up = 120 deg)
c, s = F.vec(30.0), F.vec(120.0)
check(near(F.to_world(0.0, c, s), 120.0), "N on a turned view follows the view's up")
for b in (0.0, 17.5, 90.0, 200.0, 359.0):
    check(near(F.to_view(F.to_world(b, c, s), c, s), b), "bearing %g there and back" % b)

check(F.label(0.0) == u"N 0°" and F.label(135.0) == u"SE 135°" and F.label(37.0) == u"37°", "labels")
check(F.label(None) == u"Auto", "Auto label")

# snapping to bends
for want, got in ((0.0, 0.0), (10.0, 0.0), (15.0, 22.5), (30.0, 22.5), (40.0, 45.0), (-50.0, -45.0), (80.0, 90.0)):
    check(F.snap_turn(want)[0] == got, "turn %g -> %g" % (want, got))

# restroom row along +X, rooms toward +Y
U_, V_ = (1.0, 0.0), (0.0, 1.0)
e = F.row_outlet(0.0, U_, V_)
check(e.side == "hi" and e.turn == 0.0 and e.note() is None, "flow +X: hi end, straight on")
e = F.row_outlet(180.0, U_, V_)
check(e.side == "lo" and e.turn == 0.0, "flow -X: lo end, straight on")
e = F.row_outlet(-45.0, U_, V_)
check(e.side == "hi" and e.turn == -45.0, "flow SE: hi end, turned toward the corridor")
e = F.row_outlet(225.0, U_, V_)
check(e.side == "lo" and e.turn == -45.0, "flow SW: lo end, turned toward the corridor")
e = F.row_outlet(135.0, U_, V_)
check(e.side == "lo" and e.turn == 45.0, "flow NW: lo end, turned into the rooms' side")
e = F.row_outlet(-90.0, U_, V_)
check(e.side == "hi" and e.turn == -90.0, "flow straight to the corridor: a long sweep at the hi end")
e = F.row_outlet(-38.0, U_, V_)
check(e.turn == -45.0 and abs(e.off - 7.0) < 1e-6 and e.note() is not None, "38 deg is built at 45 with a note")

# kitchen in a frame turned 90 degrees: U = +Y, V = -X; back wall v = 0 faces -V (= +X)
walls = {"back": ((1.0, 0.0), (0.0, 1.0)), "front": ((-1.0, 0.0), (0.0, 1.0)),
         "left": ((0.0, -1.0), (-1.0, 0.0)), "right": ((0.0, 1.0), (-1.0, 0.0))}
e = F.exit_wall(0.0, walls)
check(e.side == "back" and e.turn == 0.0, "kitchen: +X leaves through the back wall")
e = F.exit_wall(30.0, walls)
check(e.side == "back" and e.turn == 22.5, "kitchen: 30 deg turns 22.5 toward +along")
e = F.exit_wall(100.0, walls)
check(e.side == "right" and e.turn == 0.0, "kitchen: 100 deg leaves through the right wall")
lx, ly = F.turned(0.0, 1.0, 1.0, 0.0, 45.0)
check(abs(lx - ly) < 1e-9 and lx > 0, "a leg turned 45 off straight out")

# a kitchen plan: the sewer wall, the interceptor and the leg out follow the direction
import math  # noqa: E402
from commkitchen import layout as KL, mep as KM  # noqa: E402


def sewer_end(fw, frame=((1.0, 0.0), (0.0, 1.0)), **kw):
    cfg = KL.Config(**kw)
    cfg.flow_world, cfg.sewer_frame = fw, frame
    sc, _info = KL.plan(cfg)
    mp = KM.get(sc)
    for n in mp.nets:
        for i, k in n.ends.items():
            if n.key == "grease" and k == "open":
                e = n.pts[i]
                p = [n.pts[b if a == i else a] for a, b, _d, _r in n.edges if i in (a, b)][0]
                gi = [x.wall for x in sc.insts if x.key == "grease_int"]
                return KL.flow_exit(sc.cfg), gi, math.degrees(math.atan2(e[1] - p[1], e[0] - p[0]))


ex, gi, leg = sewer_end(0.0)
check(ex.side == "right" and gi == ["right"] and abs(leg) < 0.1, "kitchen: flow +X, sewer and interceptor on the right wall")
ex, gi, leg = sewer_end(300.0)
check(ex.side == "back" and abs(leg + 67.5) < 0.1, "kitchen: flow 300 deg leaves the hood wall turned 22.5")
ex, gi, leg = sewer_end(225.0)
check(ex.side == "left" and abs(leg + 135.0) < 0.1, "kitchen: flow SW leaves the left wall turned 45")
ex, gi, leg = sewer_end(0.0, ((0.0, 1.0), (-1.0, 0.0)))
check(ex.side == "back" and abs(leg + 90.0) < 0.1, "kitchen turned 90 deg in the model: flow +X is straight out of its hood wall")
ex, gi, leg = sewer_end(None)
check(ex is None and gi == ["back"], "kitchen: Auto as before")

runs, out = F.row_drain(0.0, 60.0, -3.0, "lo", 45.0)
check(runs == [[(60.0, -3.0), (0.0, -3.0)]] and out[1] == (-18.0, -3.0), "row drain falls to the lo end")
check(out[2][0] < -18.0 and out[2][1] > -3.0, "and the leg turns toward +p")

print("\n{0} failure(s)".format(len(FAILS)))
sys.exit(1 if FAILS else 0)
