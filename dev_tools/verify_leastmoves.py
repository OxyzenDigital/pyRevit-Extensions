# -*- coding: utf-8 -*-
"""Checks odishared/leastmoves.py without Revit, against trying every inch.   python dev_tools/verify_leastmoves.py"""
import os
import sys
import threading

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "ODI.extension", "lib"))
from odishared import leastmoves as LM      # noqa: E402

BAD = []


def check(cond, msg):
    if not cond:
        BAD.append(msg)
        print("FAIL " + msg)


def room(w, d, need):
    """ok() of a w x d room that passes at any of the sizes in need."""
    def ok(m):
        W, D = w + m.get("left", 0) + m.get("right", 0), d + m.get("back", 0)
        return any(W >= a and D >= b for a, b in need)
    return ok


PAIRS = (("right", "back"), ("left", "back"), ("left", "right"))
need = ((100, 80), (84, 110))
for w in range(60, 101, 7):
    for d in range(60, 111, 7):
        for tops in ({"right": 48, "back": 48, "left": 0}, {"right": 10, "back": 30, "left": 9}, {"back": 22, "left": None}):
            ok = room(w, d, need)
            if ok({}):
                continue
            t = dict((k, v or 0) for k, v in tops.items())
            got, at = LM.find(ok, tops, PAIRS), "%sx%s %s" % (w, d, tops)
            one = dict((s, n) for s in t for n in [next((i for i in range(1, t[s] + 1) if ok({s: i})), None)] if n)
            if one:
                check(dict(list(m.items())[0] for m in got) == one and all(len(m) == 1 for m in got), at + " one wall")
                check([sum(m.values()) for m in got] == sorted(one.values()), at + " least first")
                continue
            any2 = [i + j for a, b in PAIRS for i in range(1, t.get(a, 0) + 1) for j in range(1, t.get(b, 0) + 1) if ok({a: i, b: j})]
            check(bool(got) == bool(any2), at + " two walls offered when they do it: %s" % got)
            for m in got:
                check(ok(m) and all(0 < v <= t[s] for s, v in m.items()), at + " passes, within its limits")
                check(not any(ok(dict(m, **{s: m[s] - 1})) for s in m), at + " an inch less fails")
                check(sum(m.values()) <= min(any2) + 2 * LM.STEP, at + " close to the least sum")

ok = room(90, 80, ((100, 80),))
check(LM.find(ok, {}) == [] and LM.find(ok, {"right": 9}) == [], "nothing can move far enough")
check(LM.find(ok, {"right": 10}) == [{"right": 10}], "just enough")
check(LM.find(ok, {"right": 48}, sizes=lambda s: [4, 8, 12, 16]) == [{"right": 10}], "from its own sizes, down to the inch")
check(LM.find(lambda m: m.get(0, 0) >= 7 and m.get(2, 0) >= 5, {0: 48, 2: 48}, ((0, 2),)) == [{0: 7, 2: 5}], "sides by number")


def threads(fn, items):
    out = [None] * len(items)
    ts = [threading.Thread(target=lambda i=i, x=x: out.__setitem__(i, fn(x))) for i, x in enumerate(items)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    return out


for w, d in ((60, 60), (90, 70), (70, 90)):
    k = room(w, d, need), {"right": 48, "back": 48, "left": 20}, PAIRS
    check(LM.find(*k) == LM.find(*k, pmap=threads), "the same in parallel %sx%s" % (w, d))
print("%d failure(s)" % len(BAD))
sys.exit(1 if BAD else 0)
