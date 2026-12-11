# -*- coding: utf-8 -*-
"""CPython checks of the unit markers and Select Unit (lib/odishared/units.py).

Run:  python dev_tools/verify_units.py
"""

import ast
import os
import sys
import xml.dom.minidom

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
sys.path.insert(0, LIB_DIR)

from odishared import units as U  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
    print(("ok    " if cond else "FAIL  ") + msg)


def src(*path):
    return open(os.path.join(LIB_DIR, *path), encoding="utf-8").read()


check(U.from_comments("ODI_COOLER_ID=ab12|ROLE=EVAP|SIG=x") == "WIC-ab12", "a cooler's Comments tag")
check(U.from_comments("my note|ODI_RESTROOM_ID=6A320C|ROLE=wc") == "RR-6A320C", "an earlier restroom's Comments tag")
check(U.from_comments("my own note") is None and U.from_comments(None) is None, "your own comments are no unit")
check(U.from_plane("RR 6A320C - WC CL") == "RR-6A320C" and U.from_plane("RR host - soap") is None, "restroom planes")
check(U.from_plane("ODI Cooler ab12 - Door Lights 2") == "WIC-ab12"
      and U.from_plane("ODI Cooler Roof Reference - ab12") == "WIC-ab12", "cooler planes")
check(U.from_plane("Center (Left/Right)") is None, "other planes")
check(U.default_name("CK-1A2B3C") == "Commercial Kitchen 1A2B3C", "a kitchen's name")
check(U.default_name("RR-6A320C") == "ADA Restroom 6A320C" and U.default_name("XX-1") == "Unit XX-1", "names without ODI Unit")
for part, cats in (("arch", "Walls Floors Ceilings Doors Rooms"), ("equip", "PlumbingFixtures SpecialityEquipment MechanicalEquipment GenericModel"),
                   ("elec", "LightingFixtures LightingDevices ElectricalFixtures"),
                   ("systems", "PipeCurves PipeFitting PipeAccessory DuctCurves DuctTerminal Conduit ConduitFitting FlexPipeCurves")):
    check(all(U.part_of("OST_" + c) == part for c in cats.split()), "{0}: {1}".format(part, cats))
check(U.part_of("OST_GenericModel", zone=True) == "clear" and U.part_of(None, plane=True) == "planes", "clearances, planes")
A, B = (0.0, 0.0, 8.0, 8.0), (20.0, 0.0, 28.0, 8.0)
check(U.places([B, A, (1.0, 1.0, 2.0, 2.0)]) == [A, B], "two floors apart: two copies; one inside another: the same")
check(U.nearest([A, B], 9.0, 4.0) == 0 and U.nearest([A, B], 19.0, 4.0) == 1, "a part goes with the nearest copy")
u = U.Unit("RR-1", "ADA Restroom 1")
u.parts["arch"], u.parts["planes"] = [1, 2], [3]
check(u.ids(["arch"]) == [1, 2] and u.ids() == [1, 2, 3], "ids by part")
check(U.label([u], ["arch", "systems"]) == "ADA Restroom 1 - Architecture, Systems"
      and U.label([u], [k for k, _n, _t in U.PARTS]) == "ADA Restroom 1", "suggested set name")
check(U.clean("a:b {c}") == "a-b -c-", "characters Revit refuses")
for f in ("builder.py", "track.py"):
    check("stamp_unit(" in src("adarestroom", f), "restrooms are marked: " + f)
check("_mark(doc, unit" in src("commkitchen", "builder.py"), "kitchens are marked")
for f in ("units.py", "unitselect.py"):
    ast.parse(src("odishared", f))
xaml = xml.dom.minidom.parseString(src("odishared", "unitselect.xaml").encode("utf-8"))
names = set(n.getAttribute("x:Name") for n in xaml.getElementsByTagName("*"))
check(all(n in names for n in "btnPick btnSelect btnAdd btnSave cbSet chkAll pnlUnits pnlParts txtStatus btnClose".split()), "window controls")

print("\n{0} failure(s)".format(len(FAILS)))
sys.exit(1 if FAILS else 0)
