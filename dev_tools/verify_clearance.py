# -*- coding: utf-8 -*-
"""CPython verification suite for the shared clearance zones (lib/odishared).

Run:  python dev_tools/verify_clearance.py
"""

import ast
import glob
import math
import os
import re
import sys
import uuid

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXT = os.path.join(REPO_ROOT, "ODI.extension")
LIB_DIR = os.path.join(EXT, "lib")
sys.path.insert(0, LIB_DIR)

from odishared import clearance as CL  # noqa: E402
from odishared import follow as FW  # noqa: E402
from odishared import params as P  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    print(("ok    " if cond else "FAIL  ") + msg)


def at(x, y, deg, hand=1.0, z=0.0):
    return (x, y, z, math.cos(math.radians(deg)), math.sin(math.radians(deg)), hand)


def near(a, b):
    return all(abs(p - q) < 0.02 for p, q in zip(a, b))


def test_follow():
    for hand in (1.0, -1.0):
        own, z = at(10, 20, 30, hand), at(40, 25, 75)
        t = FW.from_offset(own, FW.offset(own, z))
        check(near(t, (40, 25, 0, 75)), "offset round-trips (hand %g)" % hand)
    own, z = at(0, 0, 0), at(0, 24, 0)
    link = FW.make_link(own, z)
    check(FW.decide(link, own, z)[0] == "ok", "nothing moved: ok")
    what, t = FW.decide(link, at(100, 0, 90), z)
    check(what == "move" and near(t, (76, 0, 0, 90)), "owner moved and turned: zone follows")
    what, t = FW.decide(link, at(0, 0, 0, -1.0), z)
    check(what == "move" and near(t[:2], (0, -24)), "owner mirrored: zone goes to the other side")
    check(FW.decide(link, own, at(5, 24, 0))[0] == "keep", "zone moved by hand: kept")
    check(FW.decide(link, at(50, 0, 0), at(50, 24, 0))[0] == "keep", "both moved together: not moved twice")
    check(FW.decide(u"", own, z)[0] == "keep", "no link yet: recorded, not moved")


def test_params():
    guids = [d[1] for d in P.DEFS.values()]
    check(len(set(guids)) == len(guids) and all(uuid.UUID(g) for g in guids), "shared parameter GUIDs valid, unique")
    check(all(n in P.DEFS for n in P.CLEARANCE_PARAMS + P.ITEM_PARAMS), "every parameter is defined")
    check(CL.type_for("ada") == u"Accessibility" and CL.type_for("nope") == u"Information", "kinds map to types")
    z = CL.Zone(u"Z", "work", (0, 0), 30, 48)
    check(z.height == CL.HEADROOM == 80.0, "zones are headroom high by default")


def test_one_family():
    """No tool keeps a clearance family, line style or placing code of its own."""
    own = re.compile(r"Clearance Detail\"|Turning Space 60 Detail\"|NewDetailCurve|FilledRegion\b|LINE_STYLE")
    for pkg in ("adarestroom", "commkitchen", "walkincooler"):
        hits = [os.path.basename(f) for f in glob.glob(os.path.join(LIB_DIR, pkg, "*.py"))
                if os.path.basename(f) != "calcview.py"          # draws the calculation table, not clearances
                and own.search(open(f, encoding="utf-8").read())]
        check(not hits, "%s has no clearance graphics of its own %s" % (pkg, hits))
    for pkg in ("adarestroom", "commkitchen"):
        src = open(os.path.join(LIB_DIR, pkg, "builder.py"), encoding="utf-8").read()
        check("CL.place_all(" in src and "CL.get_kit(" in src, pkg + " places the shared zones")
    for f in glob.glob(os.path.join(EXT, "ODI.tab", "01_MODELING.panel", "Clearances.splitpushbutton", "*", "*.py")):
        ast.parse(open(f, encoding="utf-8").read())
        check(True, "parses: " + os.path.basename(os.path.dirname(f)))


if __name__ == "__main__":
    test_follow()
    test_params()
    test_one_family()
    print("\n{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
