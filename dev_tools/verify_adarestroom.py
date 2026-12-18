# -*- coding: utf-8 -*-
"""CPython verification suite for the ADA Restroom rules engine (lib/adarestroom).

Run:  python dev_tools/verify_adarestroom.py
"""

import ast
import io
import re
import shutil
import os
import sys
import tempfile
import types
import xml.etree.ElementTree as ET

try:
    import builtins
except ImportError:                       # IronPython 2.7, the engine of the tools (dev_tools/ipy_tests.py)
    import __builtin__ as builtins

if not hasattr(types, "SimpleNamespace"):
    class _Namespace(object):
        def __init__(self, **kw):
            self.__dict__.update(kw)
    types.SimpleNamespace = _Namespace


def const(node):
    """The value of a literal in a syntax tree (Python 3: Constant; 2.7: Str, Num, the name None); else None."""
    if hasattr(ast, "Constant"):
        return node.value if isinstance(node, ast.Constant) else None
    return node.s if isinstance(node, ast.Str) else node.n if isinstance(node, ast.Num) else None


def run_defs(nodes, path, scope):
    """Run some functions, classes or assignments of a file in scope. IronPython compiles a syntax tree wrongly (a loop
    variable of a comprehension gets lost), so there their source text is run."""
    if hasattr(ast, "Constant"):
        exec(compile(ast.fix_missing_locations(ast.Module(body=nodes, type_ignores=[])), path, "exec"), scope)
        return
    if not os.path.isfile(path):
        path = os.path.join(LIB_DIR, "adarestroom", path)
    with io.open(path, encoding="utf-8") as f:
        lines = f.read().split(u"\n")
    for node in nodes:
        a = node.lineno - 1
        indent = len(lines[a]) - len(lines[a].lstrip())
        for b in range(a + 1, len(lines) + 1):              # the first text where a full statement ends
            rest = lines[b] if b < len(lines) else u"end"
            if rest.strip() and len(rest) - len(rest.lstrip()) <= indent:
                try:
                    code = compile(u"\n" * a + u"\n".join(x[indent:] for x in lines[a:b]) + u"\n", path, "exec")
                    break
                except SyntaxError:                         # inside brackets or a text: further down
                    continue
        exec(code, scope)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LIB_DIR = os.path.join(REPO_ROOT, "ODI.extension", "lib")
BTN_DIR = os.path.join(REPO_ROOT, "ODI.extension", "ODI.tab", "01_MODELING.panel", "Restrooms.pulldown",
                       "ADA Restroom.pushbutton")
if LIB_DIR not in sys.path:
    sys.path.insert(0, LIB_DIR)

from adarestroom import catalog as C  # noqa: E402
from adarestroom import layout as L  # noqa: E402
from adarestroom import plumbing as P  # noqa: E402
from adarestroom import editmath as EM  # noqa: E402
from adarestroom import dwvmath as DW  # noqa: E402
from adarestroom import roommodel as RM  # noqa: E402
from adarestroom import rules as RR  # noqa: E402
from adarestroom import sprites as SP  # noqa: E402
from adarestroom import standards as ST  # noqa: E402

FAILS = []


def check(cond, msg):
    if not cond:
        FAILS.append(msg)
        print("FAIL  " + msg)
    else:
        print("ok    " + msg)


def test_power_circuits():
    from adarestroom import powercheck
    records = [
        {"kind": "receptacle", "name": "outlet", "key": "outlet", "element_id": 123, "circuits": []},
        {"kind": "light", "name": "light", "key": "light",
         "circuits": [{"number": "L1", "panel": False, "rating": 20.0, "current": 21.0}]},
        {"kind": "fan", "name": "fan", "key": "fan",
         "circuits": [{"number": "F1", "panel": True, "rating": 20.0, "current": 0.0}]},
        {"kind": "heater", "name": "water heater", "key": "water heater", "circuits": []},
    ]
    results = powercheck.checks(records)
    check(any("outlet" in c.text and "no power circuit" in c.text for c in results),
          "power check flags an uncircuited outlet")
    check(any(getattr(c, "element_id", None) == 123 for c in results),
          "power check carries the device id for selection")
    check(any("L1" in c.text and "no assigned panel" in c.text for c in results) and
          any("L1" in c.text and "exceeds" in c.text for c in results),
          "power check flags an unassigned and overloaded circuit")
    check(any("F1" in c.text and "no usable" in c.text for c in results),
          "power check does not treat an unmodeled load as adequate")
    check(any("water heater" in c.text and "no power circuit" in c.text for c in results),
          "power check flags an uncircuited water heater")
    check(any("Preliminary" in c.text and c.severity == "info" and c.ok for c in results),
          "power check emits Preliminary disclaimer as info check")
    check(any("No light recognized" in c.text for c in powercheck.checks([])),
          "power check reports equipment that was not recognized")


def test_wye_measurements():
    plan = {"main": 4.0, "lines": [
        {"m": 2.0, "members": [{"join": "line"}]},
        {"m": 3.0, "members": [{"join": "bend"}]},
        {"m": 2.0, "members": [{"join": "line"}]},
    ]}
    check(DW.missing_wye_sizes(plan, None) == [2.0, 4.0],
          "DWV requires measured wyes for the main and side branches, without duplicates")
    check(DW.missing_wye_sizes(plan, {4.0: (1, 1, 1)}) == [2.0],
          "DWV identifies an unmeasured side-branch size")
    check(not DW.missing_wye_sizes(plan, {2.0: (1, 1, 1), 4.0: (1, 1, 1)}),
          "DWV accepts measured sizes without requiring a wye for a bend-only line")


def test_water_tap_priority():
    from adarestroom import supplymath as S

    def taps():
        return [(44.0, [(0, [S.Fixture("wc1", {}, 0, 0, {})])]),
                (48.0, [(0, [S.Fixture("lav1", {}, 0, 0, {})])]),
                (52.0, [(0, [S.Fixture("ur1", {}, 0, 0, {})])])]

    ordered = taps()
    check(S._tap_positions(ordered, 1.0) == [38.0, 48.0, 58.0],
          "water tees preserve the lavatory position ahead of WC and urinal without reversing flow")
    check(S._tap_positions(list(reversed(ordered)), -1.0) == [58.0, 48.0, 38.0],
          "water tee priority works from the opposite compass feed")
    spaced = [ordered[0], (64.0, ordered[1][1]), (84.0, ordered[2][1])]
    check(S._tap_positions(spaced, 1.0) == [44.0, 64.0, 84.0],
          "water tee priority leaves adequately spaced fixtures unchanged")
    wc, lav = C.WATER_CLOSETS[0], C.LAVATORIES[0]

    def fixture(key, spec, a):
        con = {"cw": ((a + 4, 2, 20), (a + 4, -4))}
        if spec.hw:
            con["hw"] = ((a - 4, 2, 20), (a - 4, -4))
        return S.Fixture(key, con, spec.wsfu * 0.5, spec.wsfu_h * 0.5,
                         {"cw": spec.cw, "hw": spec.hw})

    for feed in ("lo", "hi"):
        clear = S.plan([fixture("wc1", wc, 12), fixture("lav1", lav, 48)], -4, 96, 0, 80, feed)
        crowded = S.plan([fixture("wc1", wc, 42), fixture("lav1", lav, 48)], -4, 96, 0, 80, feed)
        check(not S.clearance_errors(clear),
              "normal WC/lav route reserves insulation with {0} feed".format(feed))
        check(bool(S.clearance_errors(crowded)),
              "crowded WC/lav route reports rather than accepts insulated clashes with {0} feed".format(feed))


def test_project_pipe_dimensions():
    from adarestroom import supplymath as S
    fixture = S.Fixture("lav", {}, 2, 2, {"hw": 0.5})
    narrow = [(0.5, 0.4, 0.6), (0.75, 0.7, 0.9)]
    wide = [(0.5, 0.7, 0.8), (0.75, 0.8, 1.0)]
    check(S.size_main("hw", [fixture], narrow)[0] == 0.75 and
          S.size_main("hw", [fixture], wide)[0] == 0.5,
          "water sizing uses the selected segment's inside diameter")
    plan = S.Plan({"cw": [(0.5, 0.4, 1.0)], "hw": [(0.5, 0.4, 2.0)]})
    plan.run("cw", (0, 0, 0), (10, 0, 0), 0.5, "sup_main")
    plan.run("hw", (0, 0, 4.499), (10, 0, 4.499), 0.5, "sup_main")
    check(bool(S.clearance_errors(plan)), "water clearance uses each selected segment's outside diameter")
    plan.runs[1] = ("hw", (0, 0, 4.5), (10, 0, 4.5), 0.5, "sup_main")
    check(not S.clearance_errors(plan), "selected segment insulation can touch at its actual spacing")


ROUGH_POINTS = [      # two mirrored men's rooms as read from Revit: key, system, at, way out, size, outside, depth, load
    ('wc1', 'san', (169.5, 12.5, -0.5), (0.0, 0.0, -1.0), 3.0, 3.5, 0.0, 4),
    ('wc1', 'cw', (175.5, 0.5, 8.0), (0.0, -1.0, 0.0), 0.5, 0.63, 3.5, 5.0),
    ('switch 1', 'el', (149.0, 84.5, 0.0), (0.0, 1.0, 0.0), 0.75, 0.92, 1.5, 0.0),
    ('lav1', 'san', (187.5, 67.5, 17.0), (1.0, 0.0, 0.0), 1.5, 1.91, 3.5, 1),
    ('lav1', 'cw', (187.5, 63.5, 21.0), (1.0, 0.0, 0.0), 0.5, 0.63, 3.5, 2.0),
    ('lav1', 'hw', (187.5, 71.5, 21.0), (1.0, 0.0, 0.0), 0.5, 0.63, 3.5, 1.5),
    ('ur1', 'san', (115.5, 0.5, 17.0), (0.0, -1.0, 0.0), 2.0, 2.38, 3.5, 4),
    ('ur1', 'cw', (115.5, 0.5, 44.0), (0.0, -1.0, 0.0), 0.75, 0.88, 3.5, 5.0),
    ('receptacle 1', 'el', (104.0, 0.5, 0.0), (0.0, -1.0, 0.0), 0.75, 0.92, 1.5, 0.0),
    ('fd1', 'san', (178.5, 37.5, -4.0), (0.0, 0.0, -1.0), 2.0, 2.38, 0.0, 2),
    ('fd1', 'cw', (176.0, 37.5, -2.75), (-1.0, 0.0, 0.0), 0.5, 0.63, 4.5, 1.0),
    ('exhaust fan1', 'exh', (151.5, 60.5, 104.0), (0.0, 0.0, 1.0), 6.0, 6.0, 0.0, 70.0),
    ('wc2', 'san', (18.5, 12.5, -0.5), (0.0, 0.0, -1.0), 3.0, 3.5, 0.0, 4),
    ('wc2', 'cw', (24.5, 0.5, 8.0), (0.0, -1.0, 0.0), 0.5, 0.63, 3.5, 5.0),
    ('switch 2', 'el', (39.0, 84.5, 0.0), (0.0, 1.0, 0.0), 0.75, 0.92, 1.5, 0.0),
    ('lav2', 'san', (0.5, 67.5, 17.0), (-1.0, 0.0, 0.0), 1.5, 1.91, 3.5, 1),
    ('lav2', 'cw', (0.5, 71.5, 21.0), (-1.0, 0.0, 0.0), 0.5, 0.63, 3.5, 2.0),
    ('lav2', 'hw', (0.5, 63.5, 21.0), (-1.0, 0.0, 0.0), 0.5, 0.63, 3.5, 1.5),
    ('ur2', 'san', (72.5, 0.5, 17.0), (0.0, -1.0, 0.0), 2.0, 2.38, 3.5, 4),
    ('ur2', 'cw', (72.5, 0.5, 44.0), (0.0, -1.0, 0.0), 0.75, 0.88, 3.5, 5.0),
    ('receptacle 2', 'el', (84.0, 0.5, 0.0), (0.0, -1.0, 0.0), 0.75, 0.92, 1.5, 0.0),
    ('fd2', 'san', (9.5, 37.5, -4.0), (0.0, 0.0, -1.0), 2.0, 2.38, 0.0, 2),
    ('fd2', 'cw', (7.0, 37.5, -2.75), (-1.0, 0.0, 0.0), 0.5, 0.63, 10.0, 1.0),
    ('exhaust fan2', 'exh', (36.5, 60.5, 104.0), (0.0, 0.0, 1.0), 6.0, 6.0, 0.0, 70.0),
]


def test_roughin():
    """roughmath: every connection point reaches its main, nothing touches, the cut-offs hold while fixtures move, and
    a system that cannot be drawn says so. The distances are checked with a routine of this file's own."""
    import math
    import random
    from adarestroom import roughmath as R
    env = {"side": "hi", "invert": None, "depth": 84.5, "slope": 0.25, "p_wall": -3.0, "a_lo": 0.0, "a_hi": 188.0,
           "ceiling": 96.0}
    sizes = {"san": (4.0, 4.5), "cw": (1.5, 1.625), "hw": (0.75, 0.875), "exh": (7.0, 7.0), "el": (0.75, 0.922)}

    def points(move=None):
        out = []
        for k, s, at, way, dia, od, dep, load in ROUGH_POINTS:
            at = list(at)
            if move and k in move:
                at[0 if abs(way[1]) > 0.7 or abs(way[2]) > 0.7 else 1] += move[k]
            out.append(R.Point(k, s, tuple(at), way, dia, od, dep, load))
        return out

    def gap(a, b, c, e, n=24):                  # between two straight pieces, by stepping along one of them
        def to_seg(p):
            v = [y - x for x, y in zip(c, e)]
            L2 = sum(x * x for x in v)
            t = max(0.0, min(1.0, sum((p[i] - c[i]) * v[i] for i in range(3)) / L2)) if L2 else 0.0
            return math.sqrt(sum((p[i] - c[i] - v[i] * t) ** 2 for i in range(3)))
        lo, hi = 0.0, 1.0
        for _ in range(4):
            ts = [lo + (hi - lo) * i / n for i in range(n + 1)]
            ds = [to_seg([a[i] + (b[i] - a[i]) * t for i in range(3)]) for t in ts]
            k = ds.index(min(ds))
            lo, hi = ts[max(k - 1, 0)], ts[min(k + 1, n)]
        return min(ds)

    def clashes(pl):
        P = pl.pieces()
        return [(x[4], y[4]) for i, x in enumerate(P) for y in P[i + 1:] if x[4] != y[4] and
                (x[3] != y[3] or not any(o.endswith("main") or o.startswith("cw:fd") for o in (x[4], y[4]))) and
                gap(x[0], x[1], y[0], y[1]) < (x[2] + y[2]) / 2.0 - 0.01]
    pl = R.solve(points(), env, sizes)
    check(not pl.missed, "rough-in: every point of two mirrored rooms is reached " + str([(p.key, p.sys) for p, _w in pl.missed]))
    check(not clashes(pl), "rough-in: no pipe, duct or conduit of one system touches another's, nor one branch another " + str(clashes(pl)[:3]))
    check(len(pl.primers) == 2, "rough-in: each floor drain takes cold water from a riser")
    san = pl.systems["san"]
    check(san.main[0][2] > san.main[-1][2] or san.main[-1][2] > san.main[0][2], "rough-in: the drain main falls")
    check(min(p[2] for p in san.main) == [p for p in san.main if abs(p[0] - san.cut.at[0]) < 0.01][0][2],
          "rough-in: the drain is lowest at its cut-off")
    cuts = dict((s, R.Cut(y.cut.at, y.cut.out, y.dia, True)) for s, y in pl.systems.items() if y.cut is not None)
    check(sorted(cuts) == ["cw", "exh", "hw", "san"], "rough-in: each piped and ducted system has a cut-off")
    rnd, bad, off, tight = random.Random(3), 0, 0, 0
    for _ in range(12):
        move = dict((k, rnd.choice((-6, -3, 3, 6))) for k in ("lav1", "lav2", "ur1", "ur2", "exhaust fan1"))
        q = R.solve(points(move), env, sizes, cuts)
        bad += bool(q.missed)
        tight += bool(clashes(q))
        for s, c in cuts.items():
            y = q.systems[s]
            off += not y.main or tuple(y.cut.at) != c.at or \
                min(math.sqrt(sum((u - w) ** 2 for u, w in zip(e, c.at))) for e in y.main + y.leg) > 0.01
    check(bad <= 1 and not tight and not off,
          "rough-in: 12 updates with fixtures moved keep every cut-off and touch nothing ({0} {1} {2})".format(bad, tight, off))
    wall = [((-60.0, p, -40.0 + 4.0 * k), (260.0, p, -40.0 + 4.0 * k), 4.0, "yours", "yours:1")
            for p in (20.0, 60.0) for k in range(10)]
    q = R.solve(points(), env, sizes, None, wall)
    check(not clashes(q) and all(w for _p, w in q.missed), "rough-in: what is in the way is gone round or reported, never drawn through")
    vent = [((a, -3.0, 19.0), (a, -3.0, 121.0), 1.9, "vent", "yours:2") for a in (20.0, 75.0, 110.0)]
    q = R.solve(points(), env, sizes, None, vent)
    near = min(gap(x[0], x[1], y[0], y[1]) - (x[2] + y[2]) / 2.0 for x in q.pieces() for y in vent)
    check(near > 0.0 and len(q.missed) <= 1, "rough-in: new pipes go clear of vents that stand ({0:.2f} in, {1})".format(
        near, [(p.key, p.sys) for p, _w in q.missed]))
    wall_pts = [p for p in points() if p.sys == "san" and p.in_wall]
    pm = wall_pts[0].at[1] + wall_pts[0].out[1] * wall_pts[0].depth
    q = R.solve(points(), env, sizes, {"san": R.Cut((200.0, pm, -30.0), (1.0, 0.0, 0.0), 4.0, True)})
    check(all(abs(b.pts[-2][0] - b.pts[-1][0]) + abs(b.pts[-2][1] - b.pts[-1][1]) > 0.1 for b in q.systems["san"].branches),
          "rough-in: no drain drops straight onto the falling main, where a tee would not fit")


def test_systems():
    """systems.options / wanted / circuit_options: what the saved settings ask of the rough-in."""
    from adarestroom import catalog as C
    from adarestroom import systemaudit as SA
    path = os.path.join(LIB_DIR, "adarestroom", "systems.py")
    tree = ast.parse(io.open(path, encoding="utf-8").read())
    keep = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in ("_opt", "options", "wanted", "circuit_options")
            or isinstance(n, ast.Assign) and n.targets[0].id in ("ASKED", "ORDER")]
    scope = {"C": C, "SA": SA}
    run_defs(keep, path, scope)
    st = {"chkDwv": True, "chkPipes": True, "chkHvacDuct": True, "chkConduit": False, "chkElecCircuits": True,
          "tbInvert": "48", "dwv_outlet": "lo", "dwv_pipe_type": "PVC", "ceiling_h": C.CEILING_HEIGHTS[0].Key, "elec_panel": "12"}
    o = scope["options"](st)
    check(o["invert"] == 48.0 and o["outlet"] == "lo" and o["pipe_type"] == "PVC" and
          o["ceiling_h"] == C.CEILING_HEIGHTS[0].inches and o["cw_pipe_type"] is None, "settings become rough-in options")
    check(scope["options"]({})["ceiling_h"] == 96.0 and scope["options"]({"tbInvert": "x"})["invert"] is None,
          "missing or unreadable settings fall back to defaults")
    check(scope["wanted"](st) == ("san", "cw", "hw", "exh", "sup"), "the ticked boxes are the systems drawn")
    check(scope["wanted"](st, {"dwv": SA.ACTION_KEEP_TIEIN, "water": SA.ACTION_PROPOSE_REBUILD}) ==
          ("cw", "hw", "exh", "sup"), "what the audit keeps is not drawn again")
    check(scope["circuit_options"](st) == {"action": SA.ACTION_KEEP_TIEIN, "panel_id": 12} and
          scope["circuit_options"]({}) is None, "an update keeps the circuits that fit")
    lib = os.path.join(LIB_DIR, "adarestroom")
    ri = io.open(os.path.join(lib, "roughin.py"), encoding="utf-8").read()
    check(not re.search(r"(?<!with )(?<!\w)(Sub)?Transaction(Group)?\(doc", ri), "every transaction of the rough-in is a with-block")
    check("_vent" not in ri.split("def take_out")[1].split("def _put_back")[0] and
          "TI.purge(doc, row, pipes, notes, keep)" in ri and "remove_network(doc, list(row.rids), keep)" in ri,
          "an update takes out no vent")
    check("Delete(" not in io.open(os.path.join(lib, "vents.py"), encoding="utf-8").read(), "vents.py only reads the model's pipes")
    check("wye" not in ri.lower(), "the rough-in takes its fittings from the pipe type, no fittings of its own")
    ct = io.open(os.path.join(lib, "createtab.py"), encoding="utf-8").read()
    check("DWV.build" not in ct and "HVAC.build" not in ct and "SYS.build(" in ct, "Place and Update go through systems.build")


def test_network_atomicity():
    class Status(object):
        Started, Committed, RolledBack = "started", "committed", "rolled back"

    class Group(object):
        def __init__(self, doc, name):
            self.doc, self.status = doc, None

        def Start(self):
            self.before = list(self.doc)
            self.status = Status.Started
            return self.status

        def GetStatus(self):
            return self.status

        def RollBack(self):
            self.doc[:] = self.before
            self.status = Status.RolledBack
            return self.status

        def Assimilate(self):
            self.status = Status.Committed
            return self.status

    def dwv(doc, app, ids, opt, resources_dir=None, extra_rids=None):
        doc.append("dwv")
        return (["drain"], "wye")

    def water(doc, ids, opt):
        if opt.get("fail"):
            raise ValueError("water failed")
        doc.append("water")
        return ["water"]

    db = types.SimpleNamespace(TransactionGroup=Group, TransactionStatus=Status)
    package = types.SimpleNamespace(supply=types.SimpleNamespace(build=water))
    real_import = builtins.__import__

    def fake_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return db
        if name == "adarestroom" and "supply" in fromlist:
            return package
        return real_import(name, globals, locals, fromlist, level)

    path = os.path.join(LIB_DIR, "adarestroom", "dwv.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_networks")
    scope = {"build": dwv, "__builtins__": dict(builtins.__dict__, __import__=fake_import)}
    run_defs([node], path, scope)
    build = scope["build_networks"]
    doc = ["existing"]
    res_fail = build(doc, None, [], {"fail": True})
    check(doc == ["existing", "dwv"] and res_fail["dwv"] == ["drain"] and res_fail["water"] == []
          and any("water failed" in e for e in res_fail["errors"]),
          "water build failure preserves committed DWV and records Water's error")
    doc = ["existing"]
    result = build(doc, None, [], {})
    check(doc == ["existing", "dwv", "water"] and result["dwv"] == ["drain"] and result["water"] == ["water"]
          and result["errors"] == [],
          "successful selected plumbing networks commit together")
    doc = []
    build(doc, None, [], {}, want_dwv=False)
    check(doc == ["water"], "water-only selection does not build DWV")
    tabpath = os.path.join(LIB_DIR, "adarestroom", "createtab.py")
    tree = ast.parse(open(tabpath, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_plumbing_failed")
    scope = {}
    run_defs([node], tabpath, scope)
    class Lines(list):
        ok = False
    check(scope["_plumbing_failed"](Lines(["Pipes, ducts and conduit:"])) and
          not scope["_plumbing_failed"](["Pipes, ducts and conduit:"]),
          "plumbing rollback is reported as a failure rather than a successful placement")

    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_apply_layout_and_networks")
    scope.update({"_run_systems": lambda doc, win, ids, extra: (doc.append("plumbing") or Lines(["test failure"]))})
    scope["__builtins__"] = dict(builtins.__dict__, __import__=fake_import)
    run_defs([node], tabpath, scope)
    doc = ["existing layout"]
    def layout():
        doc.append("new layout")
        return {"restrooms": [7]}
    result, lines = scope["_apply_layout_and_networks"](doc, None, layout)
    check(doc == ["existing layout", "new layout", "plumbing"] and result["restrooms"] == [7]
          and scope["_plumbing_failed"](lines),
          "failed plumbing preserves the committed room layout and surfaces MEP failures")
    doc = ["existing layout"]
    scope["_run_systems"] = lambda doc, win, ids, extra: (doc.append("plumbing") or ["success"])
    result, lines = scope["_apply_layout_and_networks"](doc, None, layout)
    check(doc == ["existing layout", "new layout", "plumbing"] and result["restrooms"] == [7] and lines == ["success"],
          "successful layout and plumbing commit together")
    doc = ["existing layout"]
    def failed_layout():
        doc.append("partial layout")
        raise ValueError("layout failed")
    try:
        scope["_apply_layout_and_networks"](doc, None, failed_layout)
    except ValueError as ex:
        check(doc == ["existing layout"] and "layout failed" in str(ex),
              "layout errors also roll back and retain their cause")
    else:
        check(False, "layout group rejects failed placement")


def test_water_route_trials():
    from adarestroom import supplymath as S

    class Status(object):
        Started, Committed, RolledBack = "started", "committed", "rolled back"

    class Trial(object):
        def __init__(self, doc):
            self.doc, self.status = doc, None

        def Start(self):
            self.before = list(self.doc)
            self.status = Status.Started
            return self.status

        def GetStatus(self):
            return self.status

        def RollBack(self):
            self.doc[:] = self.before
            self.status = Status.RolledBack
            return self.status

        def Commit(self):
            self.status = Status.Committed
            return self.status

    attempted = []
    blocked = set([0.0])

    def build_row(doc, row, opt, ties, main_z_offset=0):
        attempted.append(main_z_offset)
        doc.append(main_z_offset)
        plan = S.Plan()
        plan.run("cw", (0, 0, 0), (12, 0, 0), 0.5, "sup_main")
        clashes = ["pipe conflict"] if main_z_offset in blocked else []
        issues = [{"pt": (1.0, 2.0, 3.0), "message": "pipe conflict"}] if main_z_offset in blocked else []
        return {"plan": plan, "ids": [1], "notes": [], "failed": clashes, "clashes": clashes, "issues": issues}

    db = types.SimpleNamespace(SubTransaction=Trial, TransactionStatus=Status)
    mock_pc = types.SimpleNamespace(
        place_issue_markers=lambda *a, **k: [99],
        clear_issue_markers=lambda *a, **k: 0,
    )
    real_import = builtins.__import__

    def fake_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return db
        if name == "adarestroom" and "pipeclash" in fromlist:
            return types.SimpleNamespace(pipeclash=mock_pc)
        if name == "adarestroom.pipeclash":
            return mock_pc
        return real_import(name, globals, locals, fromlist, level)

    path = os.path.join(LIB_DIR, "adarestroom", "supply.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_clear_row")
    scope = {"build_row": build_row, "S": S, "B": types.SimpleNamespace(eid_val=int),
             "MAIN_Z_OFFSETS": (0.0, -3.0, -6.0),
             "__builtins__": dict(builtins.__dict__, __import__=fake_import)}
    run_defs([node], path, scope)
    doc = ["existing"]
    result = scope["build_clear_row"](doc, None, {}, {})
    check(attempted == [0.0, -3.0] and doc == ["existing", -3.0]
          and result["notes"] and result.get("markers") == [],
          "water routing rolls back a conflicting trial and commits the first clear offset without markers")
    attempted[:] = []
    blocked.update((-3.0, -6.0))
    doc = ["existing"]
    result = scope["build_clear_row"](doc, None, {}, {})
    check(attempted == [0.0, -3.0, -6.0, 0.0] and doc == ["existing", 0.0] and result.get("markers") == [99]
          and any("3D red issue sphere" in n for n in result["notes"]),
          "water routing commits best partial offset with 3D issue markers when all offsets clash")

    def broken_build(doc, row, opt, ties, main_z_offset=0):
        doc.append(main_z_offset)
        raise ValueError("fixture connection failed")

    scope["build_row"] = broken_build
    doc = ["existing"]
    try:
        scope["build_clear_row"](doc, None, {}, {})
    except ValueError as ex:
        check("fixture connection failed" in str(ex) and doc == ["existing"],
              "water routing rolls back and reports non-clash failures without retrying")
    else:
        check(False, "water routing rejects a fixture connection failure")


def test_obstacle_checks():
    class Element(object):
        def __init__(self, eid, category, box, refs=()):
            self.Id, self.Category, self.box, self.refs = eid, types.SimpleNamespace(Id=category, Name=str(category)), box, refs

    class Pipe(Element):
        IsPlaceholder = False

    class Collector(object):
        def __init__(self, doc):
            self.elements = doc

        def OfCategory(self, category):
            self.elements = [e for e in self.elements if e.Category.Id == category]
            return self

        def OfClass(self, cls):
            self.elements = [e for e in self.elements if isinstance(e, cls)]
            return self

        def WhereElementIsNotElementType(self):
            return self

        def __iter__(self):
            return iter(self.elements)

    class Doc(list):
        def GetElement(self, eid):
            return next(e for e in self if e.Id == eid)

    box = ((0, 0, 0), (1, 1, 1))
    distant = ((1.3, 0, 0), (2, 1, 1))
    fitting = Element(1, 10, box, refs=(2,))
    connected = Pipe(2, 12, box, refs=(1,))
    duct = Element(3, 11, box)
    other_fit = Element(4, 10, box)
    pipe = Pipe(5, 12, box)
    doc = Doc([fitting, connected, duct, other_fit, pipe])
    bic = types.SimpleNamespace(OST_PipeFitting=10, OST_PipeAccessory=13)
    path = os.path.join(LIB_DIR, "adarestroom", "pipeclash.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in
             ("_boxes_near", "_obstacle_checks")]
    scope = {"BuiltInCategory": bic, "Pipe": Pipe, "FilteredElementCollector": Collector,
             "Transform": types.SimpleNamespace(Identity=None), "B": types.SimpleNamespace(eid_val=int),
             "OBSTACLES": (10, 11), "GAP": 0.25, "WATER_INSULATION": 0.0,
             "_box": lambda e, transform: e.box, "_insulation": lambda d, e: 0,
             "_connected_ids": lambda e: (dict((x, []) for x in e.refs), {})}
    run_defs(nodes, path, scope)
    check_boxes = scope["_boxes_near"]
    check(not check_boxes(box, distant, 0.25) and check_boxes(box, ((1.25, 0, 0), (2, 1, 1)), 0.25),
          "obstacle bounding boxes respect the quarter-inch clearance boundary")
    errors = scope["_obstacle_checks"](doc, [1, 2], [(doc, None, "host")])
    check(any("11 3" in e for e in errors) and any("10 4" in e for e in errors)
          and any("pipe 5" in e for e in errors) and not any("pipe 2" in e for e in errors),
          "fitting checks flag ducts, unrelated fittings and pipes but allow direct connections")
    linked = Doc([Element(1, 11, box)])
    errors = scope["_obstacle_checks"](doc, [1, 2], [(linked, None, "link")])
    check(any("11 1 in link" in e for e in errors),
          "linked obstacles are not skipped when their IDs match host elements")


def test_formatting():
    check(C.fmt_ft_in(91) == "7'-7\"", "fmt 91in")
    check(C.fmt_ft_in(60.5) == "5'-0 1/2\"", "fmt 60.5in")
    for txt, want in ((u"7'-4\"", 88.0), (u"7' 4\"", 88.0), (u"7'4", 88.0), (u"7'-4 1/2\"", 88.5), (u"88\"", 88.0),
                      (u"7.5'", 90.0), (u"7", 84.0), (u"7 4", 88.0), (u"5'", 60.0), (u"88 1/2\"", 88.5),
                      (u"6'-0\"", 72.0), (u"abc", None), (u"", None)):
        got = C.parse_ft_in(txt)
        check(got == want, "parse %r -> %r (got %r)" % (txt, want, got))
    check(C.parse_ft_in(u"88", bare="in") == 88.0, "bare inches")
    for v in (60.0, 88.5, 91.125):
        check(abs(C.parse_ft_in(C.fmt_ft_in(v)) - v) < 1e-9, "round trip %r" % v)
    check(C.fmt_pipe(1.25) == '1-1/4"', "pipe 1-1/4")
    check(C.fmt_pipe(0.75) == '3/4"', "pipe 3/4")
    check(C.fmt_pipe(3.0) == '3"', "pipe 3")


def test_geometry():
    check(L.Rect(0, 0, 10, 10).overlaps(L.Rect(5, 5, 15, 15)), "rect overlap")
    check(not L.Rect(0, 0, 10, 10).overlaps(L.Rect(10, 0, 20, 10)), "touching rects do not overlap")
    check(L.quadrant_hits((0, 0), 36, 1, 1, L.Rect(10, 10, 20, 20)), "quadrant hit")
    check(not L.quadrant_hits((0, 0), 36, 1, 1, L.Rect(30, 30, 40, 40)), "quadrant miss beyond radius")


def test_plumbing():
    calc = P.calculate([P.FixtureLoad("WC", C.WATER_CLOSETS[0]), P.FixtureLoad("LAV", C.LAVATORIES[0])])
    check(calc["dfu"] == 5, "DFU WC+LAV = 5")
    check(calc["sanitary_branch"] == 3.0, "WC forces 3in sanitary branch")
    check(calc["vent_branch"] == 2.0, "2in branch vent with WC")
    check(calc["pressure_ok"], "60 psi is enough for tank WC")
    v = P.calculate([P.FixtureLoad("WC", C.WATER_CLOSETS[1])], static_psi=30.0, loss_psi=8.0)
    check(not v["pressure_ok"], "30 psi too low for 25 psi flush valve after losses")
    check(v["cw_main"] >= 1.0, "flush valve needs 1in min supply")
    check(any("not PEX" in line for line in P.summary_lines(v)), "copper sizing is identified as not PEX")
    check(P.aquapex_for_flow(5.0, 8.0) == 0.75 and
          abs(P.aquapex_velocity(5.0, 0.75) - 5.0 / (2.448 * 0.671 ** 2)) < 1e-9,
          "AquaPEX sizing uses the manufacturer's inside diameter")
    cap = 2.448 * 0.862 ** 2 * 8.0
    check(P.aquapex_for_flow(cap, 8.0) == 1.0 and P.aquapex_for_flow(cap + 0.01, 8.0) is None,
          "AquaPEX sizing respects the one-inch documented red/blue limit")
    check(v["pex_cw"] is None, "flush-valve demand beyond one-inch AquaPEX is not silently undersized")
    over = P.calculate([P.FixtureLoad("LAV", C.LAVATORIES[0], qty=100)])
    check(any("capped" in note for note in over["notes"]), "demand above the table is identified as capped")
    hi = P.calculate([P.FixtureLoad("LAV", C.LAVATORIES[0])], static_psi=95.0)
    check(any("80 psi" in n for n in hi["notes"]), "PRV note above 80 psi")
    check(P.vent_size(3.0) == 1.5 and P.vent_size(1.5) == 1.25, "IPC 906.2 vent sizing")
    check(P.exhaust_cfm(1, 1)[0] == 140, "70 cfm per WC/urinal")


def test_optimizer():
    best, per = L.optimize(L.Config(), use_cache=False)
    check(best is not None and best.passed, "unisex optimum passes")
    check(best.W * best.D <= 96 * 96, "unisex optimum smaller than 8x8")
    check(best.turning is not None, "turning circle found")
    gs = best.item("grab_side")
    check(gs.along - gs.width / 2.0 <= 12.0 and gs.along + gs.width / 2.0 >= 54.0, "side grab bar 12-54")
    tp = best.item("tp")
    check(7.0 <= tp.along - best.cfg.wc.depth <= 9.0, "TP 7-9in ahead of WC")
    inn, _ = L.optimize(L.Config(swing="in"), use_cache=False)
    check(inn is not None and inn.passed and inn.swing == "in", "in-swing optimum passes")
    men, _ = L.optimize(L.Config(room_type="men", urinal=C.URINALS[0]), use_cache=False)
    check(men is not None and men.passed and men.item("urinal") is not None, "men's room with urinal passes")
    # a WC that stands in an existing room is held: every arrangement has it where it is, facing the way it does
    allow_ = L.step_templates(L.Config(), {}, ("right", "left"))
    for nm_, box_, face_ in (("far wall, left corner", (2.0, 66.0, 22.0, 96.0), (0.0, -1.0)),
                             ("left wall", (0.0, 40.0, 30.0, 60.0), (1.0, 0.0)),
                             ("far wall, right side", (60.0, 66.0, 80.0, 96.0), (0.0, -1.0))):
        sp_ = dict(along=84.0, deep=96.0, door=None, obstacles=(), wc=(u"WC", box_ + (0.0, 30.0), 999, face_))
        lays_ = L.room_layouts(L.Config(), sp_, allow_)
        bad_ = []
        for l_ in lays_:
            f_, _wx, _dy = L.view(l_, l_.cfg.hand)
            it_ = l_.item("wc")
            x_, y_ = f_(it_.along, it_.proj / 2.0)
            bx_, by_ = f_(it_.along, it_.proj / 2.0 + 1.0)
            if getattr(l_.cfg, "held_wc", None) != 999 or abs(x_ - (box_[0] + box_[2]) / 2.0) > 0.5 or \
                    abs(y_ - (box_[1] + box_[3]) / 2.0) > 0.5 or (bx_ - x_) * face_[0] + (by_ - y_) * face_[1] < 0.99:
                bad_.append(l_.short())
        check(lays_ and not bad_, "existing WC held (%s): %d arrangements, all with it where it is %s" % (
            nm_, len(lays_), bad_[:2]))
    # wet fixtures gathered by the WC come first among the options that pass (same swing)
    for lay_, per_ in ((best, per), (men, L.optimize(L.Config(room_type="men", urinal=C.URINALS[0]))[1])):
        same = [l for l in per_ if l.passed and l.swing == lay_.swing]
        least = min(l.W * l.D for l in same)
        check(lay_.W * lay_.D <= least * 1.05 + 0.01, "no room given: within 5% of the smallest ({0})".format(lay_.short()))
        same = [l for l in same if l.W * l.D <= least * 1.05 + 0.01]
        check(L.wet_spread(lay_) == min(L.wet_spread(l) for l in same),
              "first option keeps the wet fixtures nearest the WC (%s, spread %d)" % (lay_.short(), L.wet_spread(lay_)))
    for lay in (best, inn, men):
        wcc = lay.clearance("wc_clear").rect
        check(not any(it.key in ("lav", "urinal") and it.rect.overlaps(wcc) for it in lay.items),
              "no lav/urinal in WC clearance ({0})".format(lay.describe()))


def test_air_and_strobe():
    acc = set(["mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "strobe", "supply"])
    lay, _ = L.optimize(L.Config(acc=acc), use_cache=False)
    check(lay is not None and lay.passed, "optimum with strobe + supply passes")
    sg = lay.item("supply_grille")
    fan = lay.item("exhaust_fan")
    check(sg is not None and lay.supply is not None, "supply grille placed")
    check(lay.supply < lay.exhaust[0], "supply cfm below exhaust (negative room)")
    check(abs(sg.u - fan.u) + abs(sg.v - fan.v) >= 24.0, "supply grille away from exhaust fan")
    half = C.SUPPLY_GRILLE.width / 2.0
    check(half <= sg.u <= lay.W - half and half <= sg.v <= lay.D - half, "supply grille inside the ceiling")
    st = lay.item("strobe")
    check(st is not None and 80.0 <= st.z0 and st.z1 <= 96.0, "strobe lens 80-96in AFF")
    none, _ = L.optimize(L.Config(), use_cache=False)
    check(none.item("supply_grille") is None and none.supply is None, "no supply grille unless chosen")


def test_baby_dryer_and_electrical():
    acc = set(["mirror", "soap", "towel", "dryer", "hook", "switch", "gfci", "sign", "baby"])
    lay, _ = L.optimize(L.Config(acc=acc), use_cache=False)
    check(lay is not None and lay.passed and lay.item("baby") is not None, "optimum with baby + dryer passes")
    for W, D in ((96, 84), (108, 72), (120, 90), (91, 80)):
        f = L.fit_fixed(L.Config(acc=acc), float(W), float(D))
        if f.item("baby") is not None:
            bad = [c for c in f.failures if c.ref == "ADA 308 / mfr"]
            check(not bad, "nothing above baby station / dryer 18in clear at {0}x{1}".format(W, D))
    full = acc | set(["emergency", "occ_ceiling"])
    lay, _ = L.optimize(L.Config(acc=full), use_cache=False)
    em = lay.item("emergency")
    check(em is not None and em.z0 >= C.DOOR_HEAD and em.z1 <= lay.cfg.ceiling_h, "emergency light over door head")
    check(lay.item("occ_ceiling") is not None, "ceiling occupancy sensor placed")
    ems = [c for c in lay.checks if c.ref == "IBC 1008.3.3"]
    check(ems and ems[0].ok, "IBC 1008.3.3 check present")
    q = L.evaluate(L.Config(acc=full), lay.W, lay.D, (lay.lav_pos, lay.door_pos, lay.swing, lay.urinal_pos), True)
    check(q.item("occ_ceiling") is None and q.passed, "quick optimizer passes skip ceiling extras")


def test_mirror_privacy():
    cfgs = [L.Config(), L.Config(swing="in"), L.Config(room_type="men", urinal=C.URINALS[0]),
            L.Config(acc=set(["mirror", "soap", "towel", "dryer", "baby", "hook", "switch", "gfci", "sign"]))]
    for cfg in cfgs:
        lay, _ = L.optimize(cfg, use_cache=False)
        check(lay.passed and not L.mirror_faces_door(lay), "mirror not facing door ({0})".format(lay.describe()))
    off, _ = L.optimize(L.Config(mirror_privacy=False), use_cache=False)
    on, _ = L.optimize(L.Config(), use_cache=False)
    check(off.W * off.D <= on.W * on.D, "privacy rule off never gives a bigger room")
    check(not any(c.ref == "Privacy" for c in off.checks), "no privacy check when switched off")


def test_family_specs_source():
    """families.py imports Revit; check the spec table textually instead."""
    src = open(os.path.join(LIB_DIR, "adarestroom", "families.py"), encoding="utf-8").read()
    check("FAMILY_VERSION" in src and "VERSION_PARAM" in src, "families are versioned")
    check('"Mounting Height + Height"' in src, "wall boxes have Mounting Height / Height parameters")
    check("C.SUPPLY_GRILLE" in src and "OST_DuctTerminal" in src, "supply grille family is an Air Terminal")
    check("OST_FireAlarmDevices" in src, "strobe family is a Fire Alarm Device")
    check('return fam, "yours (project)"' in src and 'return fam, "yours (_Resources)"' in src,
          "user-owned families are used as-is")
    bsrc = open(os.path.join(LIB_DIR, "adarestroom", "builder.py"), encoding="utf-8").read()
    check("def place_substitute(" in bsrc and "FamilyPlacementType.WorkPlaneBased" in bsrc,
          "builder places picked families by placement type")


def test_edit_math():
    # two rooms in a row, 79" boxes with a 5" partition; both grow 6"
    boxes = [{"a0": 0.0, "a1": 79.0, "grow": 6.0}, {"a0": 84.0, "a1": 163.0, "grow": 6.0}]
    rows = EM.rows(boxes)
    check(len(rows) == 1, "adjacent boxes form one row")
    fn = EM.row_shifts(rows[0])
    check(boxes[0]["shift"] == 0.0 and boxes[1]["shift"] == 6.0, "second room shifts by the first one's growth")
    check(fn(81.5) == 6.0 and fn(165.5) == 12.0, "partition moves 6in, end wall 12in")
    check(fn(-2.5) == 0.0, "wall before the row stays")
    check(fn(500.0) is None, "walls far from the row are left alone")
    check(EM.new_origin_along(84.0, 163.0, 6.0, 6.0, True) == 175.0, "mirrored room origin sits at its far end")
    check(EM.new_origin_along(0.0, 79.0, 0.0, 6.0, False) == 0.0, "first room keeps its corner")
    only = [{"a0": 0.0, "a1": 79.0, "grow": 6.0}, {"a0": 84.0, "a1": 163.0, "grow": 0.0}]
    fn2 = EM.row_shifts(EM.rows(only)[0])
    check(only[1]["shift"] == 6.0 and fn2(165.5) == 6.0, "unchanged neighbour is pushed along, not resized")
    apart = EM.rows([{"a0": 0.0, "a1": 79.0}, {"a0": 300.0, "a1": 379.0}])
    check(len(apart) == 2, "rooms far apart are separate rows")
    missing, moved = EM.audit({"wc": (18.0, 14.0, 0.0), "soap": (40.0, 0.0, 40.0), "tp": (30.0, 0.0, 19.0)},
                              {"wc": (18.0, 14.0, 0.0), "soap": (40.0, 0.0, 46.0)})
    check(missing == ["tp"], "deleted item reported missing")
    check(len(moved) == 1 and moved[0][0] == "soap" and abs(moved[0][1] - 6.0) < 1e-6, "hand-moved item reported")
    check(EM.acc_from_roles(["mirror", "supply_grille", "wc", "clear_wc_clear"]) == ["mirror", "supply"],
          "accessories read back from roles")
    check(EM.room_type_from_roles(["urinal", "wc"]) == "men", "urinal means a men's room")
    d = EM.loads(EM.dumps({"W": 84.0, "pos": {"wc": [1, 2, 3]}}))
    check(d["W"] == 84.0 and EM.loads("not json") is None, "settings round-trip")
    for name in (u"G\u00e9n\u00e9rique", u"PVC \u00bd in", u"90\u00b0", u"A \u00b7 B", u"A \u2014 B"):
        check(EM.loads(EM.dumps({"cw_pipe_type": name})) == {"cw_pipe_type": name}, "a type name with a special letter is kept")


def test_corridor():
    # rooms in a row share their side walls: the door is always in the corridor (front / back) wall
    for cfg in (L.Config(row=True), L.Config(room_type="men", urinal=C.URINALS[0], row=True)):
        lay, _ = L.optimize(cfg, use_cache=False)
        check(lay is not None and lay.passed and lay.door["wall"] in ("front", "back"),
              "row optimum keeps the door off the shared walls ({0})".format(lay.describe() if lay else None))
    forced = L.fit_fixed(L.Config(row=True, door_pos="right_hi"), 78.0, 112.0)
    check(any(c.ref == "IBC 1020" and "next room" in c.text for c in forced.failures),
          "side door in a row fails 'opens into the next room'")
    # the corridor wall picks the WC orientation
    for wall, word in (("front", "faces the door"), ("back", "door wall"), ("right", "side-on")):
        lay, _ = L.optimize(L.Config(door_walls=(wall,)), use_cache=False)
        check(lay.passed and lay.door_wall == wall, "door in the {0} wall when that is the corridor".format(wall))
        check(word in lay.describe(), "{0} corridor: WC {1} ({2})".format(wall, word, lay.describe()))
    # legacy door keys still read
    check(L.parse_door("front_far")[0] == "front" and L.parse_door("side")[0] == "right", "legacy door keys map")
    # corridor side of the door
    narrow_out = L.fit_fixed(L.Config(swing="out", corridor_w=60.0), 90.0, 90.0)
    check(any(c.ref == "IBC 1005.7.1" for c in narrow_out.failures), "36in out-swing door into 60in corridor fails")
    wide_out = L.fit_fixed(L.Config(swing="out", corridor_w=74.0), 90.0, 90.0)
    check(not any(c.ref in ("IBC 1005.7.1",) for c in wide_out.failures), "out-swing ok in a 74in corridor")
    tight_in = L.fit_fixed(L.Config(swing="in", corridor_w=44.0), 90.0, 90.0)
    check(any(c.ref == "ADA 404.2.4" and "Corridor" in c.text for c in tight_in.failures),
          "in-swing push side needs 48in of corridor")
    best, _ = L.optimize(L.Config(corridor_w=60.0), use_cache=False)
    check(best.passed and best.swing == "in", "60in corridor: optimum swings the door in")
    forced_out, _ = L.optimize(L.Config(swing="out", corridor_w=60.0), use_cache=False)
    check(forced_out is not None and forced_out.swing == "out" and
          any(c.ref == "IBC 1005.7.1" for c in forced_out.failures), "forced out-swing sized, corridor flagged")
    unknown = L.fit_fixed(L.Config(corridor_w=None), 90.0, 90.0)
    check(any(c.ref == "ADA 404.2.4" and "not given" in c.text for c in unknown.warnings), "unknown corridor warns")


def test_target_and_explain():
    base, _ = L.optimize(L.Config(), use_cache=False)
    rep = L.target_report(L.Config(), base.area_sf + 5.0, base)
    check(rep["fits"], "target above the optimum fits")
    acc = set(["mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "baby"])
    full, _ = L.optimize(L.Config(acc=acc), use_cache=False)
    rep = L.target_report(L.Config(acc=acc), base.area_sf + 0.5, full)
    check(not rep["fits"] and rep["options"], "tight target offers relaxations")
    check(any("baby" in s.lower() for s in rep["lines"]), "dropping the baby station is suggested")
    why = L.explain(L.Config(), base)
    check(len(why) == 2 and all(isinstance(s, type(u"")) for s in why), "explain gives a reason per axis")
    drop = L.Config(acc=acc, acc_drop=set(["baby"]))
    lay = L.fit_fixed(drop, base.W, base.D)
    check(lay.item("baby") is None and lay.passed, "baby set to 'drop' leaves a small room passing")


def test_pins():
    cfg = L.Config()
    base, _ = L.optimize(cfg, use_cache=False)
    lav = base.item("lav")
    sc = L.scene_of(base)
    li = sc.get("lav")
    pins = {"lav": dict(wall=li.wall, along=li.along + 3.0, w=li.w, d=li.d + 2.0, z0=li.z0, z1=li.z1)}
    pinned = L.fit_fixed(L.Config(pins=pins), base.W + 6.0, base.D + 6.0)
    pl = L.scene_of(pinned).get("lav")
    check(pl is not None and abs(pl.along - (li.along + 3.0)) < 0.01 and abs(pl.d - (li.d + 2.0)) < 0.01,
          "pinned lavatory stays where you put it, with its own depth")
    check(lav is not None, "lavatory placed")


def test_room_model():
    """A layout rotated / mirrored into world coordinates and read back as a room gives the same checks."""
    import math
    from adarestroom import roommodel as RM
    from adarestroom import rules as R
    check(RM.recognize("Plumbing Fixtures", "Kohler Toilet", "Elongated") == "wc", "toilet family recognized")
    check(RM.recognize("Specialty Equipment", "Bobrick Toilet Paper", "B-2888") == "tp", "toilet paper before toilet")
    check(RM.recognize("Specialty Equipment", "Paper Towel Dispenser", "") == "towel", "paper towel")
    check(RM.recognize("Generic Models", "ODI - ADA Clear Floor Space", "") == RM.IGNORE, "clearance pads ignored")
    check(RM.recognize("Detail Items", "ODI - ADA Clearance Detail", "") == RM.IGNORE, "clearance details ignored")
    fr = RM.room_frame([(0, 0), (88, 0), (88, 34), (88.5, 34), (88.5, 76), (0, 76)])
    check(abs(fr["W"] - 88.0) < 0.01 and abs(fr["D"] - 76.0) < 0.01,
          "finish stopping at a door opening (longer than the finish run) keeps the finish face: %r x %r"
          % (fr["W"], fr["D"]))
    check(RM.recognize("Detail Items", "ODI - ADA Turning Space 60 Detail", "") == RM.IGNORE, "turning details ignored")
    check(RM.recognize("Plumbing Fixtures", "Mop Basin X", "", role="lav") == "lav", "tag wins over the name")
    check(RM.recognize("Furniture", "Chair", "") is None, "unrelated family not recognized")
    empty, _cfg, _unknown = RM.build_scene(96, 96, None, [])
    check(set(c.keys[0] for c in RM.fixture_presence_checks(empty)) == set(("wc", "lav")),
          "existing room without recognized WC and lavatory fails fixture presence")
    one, _cfg, _unknown = RM.build_scene(
        96, 96, None, [RM.Found(1, "wc", (9.0, 0.0, 27.0, 28.0, 0.0, 32.0))])
    check([c.keys[0] for c in RM.fixture_presence_checks(one)] == ["lav"],
          "existing room with WC still reports missing lavatory")
    cfgs = (L.Config(corridor_w=60.0), L.Config(room_type="men", urinal=C.URINALS[0], corridor_w=60.0),
            L.Config(acc=set(["mirror", "soap", "towel", "hook", "switch", "gfci", "baby"]), corridor_w=60.0))
    for cfg in cfgs:
        lay, _ = L.optimize(cfg, use_cache=False)
        W, D = lay.W, lay.D
        sc0 = L.scene_of(lay)
        for ang, mirror in ((0, False), (33, False), (-120, True)):
            ca, sa = math.cos(math.radians(ang)), math.sin(math.radians(ang))

            def w(u, v, o=True):
                u = -u if mirror else u
                return ((300 if o else 0) + ca * u - sa * v, (-80 if o else 0) + sa * u + ca * v)
            wc = sc0.get("wc").body
            fr = RM.room_frame([w(0, 0), w(W, 0), w(W, D), w(0, D)],
                               [w(wc[0], wc[1]), w(wc[2], wc[3]), w(wc[0], wc[3]), w(wc[2], wc[1])])
            found = []
            for i in sc0.insts:
                b = i.body
                pts = [RM.to_frame(fr, *w(x, y)) for x, y in ((b[0], b[1]), (b[2], b[3]), (b[0], b[3]), (b[2], b[1]))]
                key = "grab" if i.key in ("grab_side", "grab_rear") else i.key
                found.append(RM.Found(0, key, (min(p[0] for p in pts), min(p[1] for p in pts),
                                               max(p[0] for p in pts), max(p[1] for p in pts), i.z0, i.z1)))
            d = lay.door
            cu, cv = L.wall_point(d["wall"], d["center"], -2.5, W, D)
            mu, mv = L.wall_point(d["wall"], d["center"], 0.0, W, D)
            nu, nv = L.wall_normal(d["wall"])
            sg = 1.0 if d["swing"] == "in" else -1.0
            hu, hv = d["hinge"][0] - mu, d["hinge"][1] - mv
            n = math.hypot(hu, hv)
            door = RM.door_in_frame(fr, fr["W"], fr["D"], w(cu, cv), w(sg * nu, sg * nv, False),
                                    w(hu / n, hv / n, False), d["leaf"])
            sc, _cfg, unk = RM.build_scene(fr["W"], fr["D"], door, found, {"corridor_w": cfg.corridor_w})
            ch = R.check(sc)
            tag = "{0} at {1} deg{2}".format(lay.short(), ang, " mirrored" if mirror else "")
            check(abs(fr["W"] - W) < 0.01 and abs(fr["D"] - D) < 0.01, "room frame size read back: " + tag)
            check(door["wall"] == d["wall"] and door["swing"] == d["swing"] and abs(door["hinge_a"] - d["hinge_a"]) < 0.01,
                  "door read back: " + tag)
            check(sorted(i.key for i in sc.insts) == sorted(i.key for i in sc0.insts), "items read back: " + tag)
            check(not RM.fixture_presence_checks(sc), "read-back room has its required fixtures: " + tag)
            check(not [c for c in ch if not c.ok and c.severity == "fail"], "read-back room passes: " + tag)


def test_tracking():
    rec = {"at": [10.0, 5.0, 40.0], "turn": 90.0, "fam": "ODI - Soap", "typ": "Std"}
    check(EM.change(rec, (10.2, 5.0, 40.0), 90.5, "ODI - Soap", "Std") == u"", "untouched item: no change")
    check(EM.change(rec, (16.0, 5.0, 40.0), 90.0, "ODI - Soap", "Std") == u'moved 6"', "moved item says how far")
    check("swapped for Bobrick" in EM.change(rec, (10.0, 5.0, 40.0), 90.0, "Bobrick", "B-2111"), "swapped family named")
    check(EM.change(rec, (10.0, 5.0, 40.0), -90.0, "ODI - Soap", "Std") == u"turned", "turned item")
    check(EM.change({"mine": u"moved"}, (0, 0, 0), None, "x", "y") == u"moved", "a kept change stays a change")
    check(EM.change(None, (0, 0, 0), None, "x", "y") == u"", "no record: nothing to compare")
    check(EM.deleted({"wc": 1, "soap": 1}, set(["wc"])) == ["soap"], "removed item listed")
    check(EM.nearest([(130.0, 5.0, 40.0), (14.0, 5.0, 40.0)], rec["at"]) == 1, "copied room: item goes to the nearer frame")


def test_obstacles():
    W, D = 96.0, 96.0
    check(SP.obstacle("x", (0, 0, 10, 10, 90.0, 96.0), W, D) is None, "overhead object is in nobody's way")
    check(SP.obstacle("x", (0, 0, 10, 10, -4.0, 0.2), W, D) is None, "object flush with the floor neither")
    o = SP.obstacle("Bench", (80.0, 40.0, 100.0, 60.0, 0.0, 18.0), W, D, 7)
    check(o.body == (80.0, 40.0, 96.0, 60.0) and o.wall == "right" and o.spr.blocks_turning, "floor object clipped to the room")
    o = SP.obstacle("Frame", (0.0, 40.0, 2.0, 60.0, 40.0, 60.0), W, D)
    check(not o.spr.blocks_turning and o.kind == SP.ACCESSORY, "shallow wall object leaves the floor clear")
    cfg = L.Config()
    best, _p = L.optimize(cfg)
    u, v, r = best.turning
    c2 = L.Config(obstacles=(("Storage cabinet", (best.W / 2.0 - 9, best.D / 2.0 - 9, best.W / 2.0 + 9, best.D / 2.0 + 9, 0.0, 60.0), 1),))
    bad = L.evaluate(c2, best.W, best.D, best.tpl)
    check(not bad.passed and any("Storage cabinet" in c.text for c in bad.failures), "an obstacle fails the room and is named")
    b2, _p = L.optimize(c2)
    check(b2 is None or (b2.passed and b2.area_sf > best.area_sf), "the search works around an obstacle")
    found = [RM.Found(1, "wc", (9.0, 0.0, 27.0, 28.0, 0.0, 32.0)), RM.Found(2, None, (40.0, 40.0, 60.0, 60.0, 0.0, 30.0), "Locker")]
    sc, _c, unk = RM.build_scene(W, D, None, found)
    check(len(unk) == 1 and [i.key for i in sc.insts if i.other] == ["Locker"], "Check room: unrecognized object is an obstacle")
    check(any("Locker" in c.text for c in RR.check(sc)) or RR.turning_obstacles(sc), "and the turning circle avoids it")
    check(RM.recognize("Pipe Fittings", "Elbow", "Std") == RM.IGNORE, "pipe fittings are not obstacles")


def _fx(key, kind, out, stack, drain, vent, dfu, rim, side=False, wc=False):
    return dict(key=key, kind=kind, out=out, stack=stack, drain=drain, vent=vent, dfu=dfu, rim=rim, side=side, wc=wc)


def _row_fixtures():
    """Two rooms, the second mirrored: urinals back to back across the shared partition."""
    return [
        _fx("wc1", "floor", (18.5, 12.5, 0), (18.5, -2.5), 3, 2, 4, 17, wc=True),
        _fx("lav1", "wall", (60, 6, 17), (60, -2.5), 1.5, 1.25, 1, 34),
        _fx("ur1", "wall", (76, 40, 17), (81.5, 40), 2, 1.5, 4, 17, side=True),
        _fx("fd1", "fd", (40, 50, -3), (40, -2.5), 2, 1.5, 2, 0),
        _fx("wc2", "floor", (144.5, 12.5, 0), (144.5, -2.5), 3, 2, 4, 17, wc=True),
        _fx("lav2", "wall", (103, 6, 17), (103, -2.5), 1.5, 1.25, 1, 34),
        _fx("ur2", "wall", (87, 40, 17), (81.5, 40), 2, 1.5, 4, 17, side=True),
    ]


def test_dwv():
    check(DW.min_slope(2.0) == 0.25 and DW.min_slope(3.0) == 0.125, "IPC 704.1 slopes by size")
    check(DW.trap_arm_max(1.5) == 72 and DW.trap_arm_max(3.0) == 144, "IPC 909.1 trap arm lengths")
    check(DW.main_size(6, 1) == 3.0 and DW.main_size(16, 3) == 4.0, "main: 3in with a WC, 4in past two WCs")
    check(DW.half_size(3.0) == 1.5 and DW.half_size(1.5) == 1.25, "IPC 906.2 vent half the drain, 1-1/4 min")
    check(DW.vent_size_906(3.0, 16, 48) == 2.0, "IPC 906.1: 3in stack 16 DFU 48ft -> 2in vent")
    check(DW.vent_size_906(4.0, 600, 10) is None, "IPC 906.1: beyond the table -> None")
    # single room: WC + lavatory on the wet wall, urinal in the side wall
    one = [_fx("wc1", "floor", (18, 12, -0.5), (18, -2.5), 3, 2, 4, 17, wc=True),
           _fx("lav1", "wall", (60, 2, 17), (60, -2.5), 1.5, 1.25, 1, 34),
           _fx("ur1", "wall", (78.5, 45, 17), (82, 45), 2, 1.5, 4, 17, side=True)]
    for outlet in ("hi", "lo"):
        r = DW.plan(one, DW.Options(p_main=-2.5, a_lo=0, a_hi=79, outlet=outlet))
        check(r["ok"], "single room plans clean, outlet {0}: {1}".format(
            outlet, [c.text for c in r["checks"] if not c.ok]))
        f = r["f"]
        was = [w["W"][0] * f for w in r["main_wyes"]]
        check(was == sorted(was), "wyes in flow order ({0})".format(outlet))
        zs = [w["W"][2] for w in r["main_wyes"]]
        check(all(zs[i] > zs[i + 1] for i in range(len(zs) - 1)), "main falls toward the outlet ({0})".format(outlet))
        check(r["out_end"][0] * f > max(was) and r["up_end"][0] * f < min(was), "cleanout upstream, outlet downstream")
        stacks = [it["stack"][0] * f for it in r["fixtures"]]
        check(r["up_end"][0] * f < min(stacks) - 3, "upper cleanout clear of the risers ({0})".format(outlet))
        side = [it for it in r["fixtures"] if it["side"]]
        check(side and side[0]["join"] == "line_end" and "R" in side[0] and "Q" in side[0],
              "side-wall urinal: under-slab line ending in a bend, with its own vent run")
        check(all(it["H"][2] >= 34 + 6 for it in r["fixtures"]), "IPC 905.4: vents 6in over the flood rim")
    # lavatory + urinal in one side wall: one line, one wye on the main, a wye on the line for the nearer riser
    two = [_fx("wc1", "floor", (18, 12, -0.5), (18, -2.5), 3, 2, 4, 17, wc=True),
           _fx("lav1", "wall", (78, 15, 17), (81.5, 15), 1.5, 1.25, 1, 34, side=True),
           _fx("ur1", "wall", (78, 45, 17), (81.5, 45), 2, 1.5, 4, 17, side=True)]
    r = DW.plan(two, DW.Options(p_main=-2.5, a_lo=0, a_hi=79))
    check(r["ok"], "lav + urinal in one side wall plan clean: {0}".format([c.text for c in r["checks"] if not c.ok]))
    check(len(r["lines"]) == 1 and len(r["main_wyes"]) == 2, "one side line, two wyes on the main")
    ln = r["lines"][0]
    near_, far_ = ln["members"]
    check(near_["join"] == "line" and far_["join"] == "line_end", "nearer riser joins the line by a wye, farther ends it")
    check(abs(near_["B"][1] - near_["stack"][1]) < 1e-6 and abs(near_["B"][0] - near_["stack"][0]) < 1e-6,
          "line wye's bend sits right under its riser")
    check(near_["B"][2] < near_["T"][2] - DW.tee_gap(near_["nd"]) + 1e-6, "riser has room between bend and tee")
    check(far_["R"][2] > near_["LW"][2] > ln["B0"][2], "line falls toward the main")
    # a side-wall riser 3.5" off the main: its vent junction would sit 3.5" from the header's - it jogs out
    near = [_fx("wc1", "floor", (18, 12, -0.5), (18, -2.5), 3, 2, 4, 17, wc=True),
            _fx("lav1", "wall", (78, 1.0, 17), (81.5, 1.0), 1.5, 1.25, 1, 34, side=True),
            _fx("lav2", "wall", (78, 6.0, 17), (81.5, 6.0), 1.5, 1.25, 1, 34, side=True)]
    r = DW.plan(near, DW.Options(p_main=-2.5, a_lo=0, a_hi=79))
    lns = [l for l in r["lines"]]
    qs = [-2.5] + [it["Q"][1] for l in lns for it in l["members"]]
    gaps = [abs(qs[i + 1] - qs[i]) for i in range(len(qs) - 1)]
    v = max(l["vent"] for l in lns) if lns else 1.25
    jogged = [it for l in lns for it in l["members"] if it.get("jog")]
    check(lns and min(gaps) >= DW.vent_gap(v) - 1e-6 and jogged,
          "vent junctions a fitting apart, the near vents jogged out (gaps %s)" % [round(g, 1) for g in gaps])
    check(all(it["jog"][0][2] >= 34 + 6 and it["jog"][1][2] < it["Q"][2] and
              abs(abs(it["jog"][1][1] - it["jog"][0][1]) - (it["jog"][1][2] - it["jog"][0][2])) < 1e-6 and
              abs(it["jog"][1][1] - it["jog"][0][1]) >= DW.jog_min(it["vent"]) - 1e-6 for it in jogged),
          "vent jogs 45 deg, above the flood rim, below its junction")
    check(r["ok"], "near side vents plan clean: {0}".format([c.text for c in r["checks"] if not c.ok]))
    # two risers over the main 4" apart: their header junctions a fitting apart, one jogs along the header
    close = [_fx("wc1", "floor", (18, 12, -0.5), (18, -2.5), 3, 2, 4, 17.0, wc=True),
             _fx("lav1", "wall", (22, 2, 17), (22, -2.5), 1.5, 1.25, 1, 34.0),
             _fx("lav2", "wall", (60, 2, 17), (60, -2.5), 1.5, 1.25, 1, 34.0)]
    r = DW.plan(close, DW.Options(p_main=-2.5, a_lo=0, a_hi=79))
    ha = sorted([h["H"][0] for h in r["headers"]] + [r["vent_riser"][0]])
    gaps = [ha[i + 1] - ha[i] for i in range(len(ha) - 1)]
    check(min(gaps) >= DW.vent_gap(r["vent_header"]) - 1e-6 and any(it.get("jog") for it in r["fixtures"]),
          "header junctions a fitting apart, the close riser jogged along the header (%s)" % [round(g, 1) for g in gaps])
    check(not [c for c in r["checks"] if not c.ok and "vent" in c.text.lower()],
          "close risers: no vent check fails: {0}".format([c.text for c in r["checks"] if not c.ok]))
    check(near_["Q"][2] < near_["H"][2] and far_["Q"][2] < near_["Q"][2], "vent line rises toward the header")
    check(all(abs(x["stack"][0] - ln["a"]) < 1e-6 and abs(x["T"][0] - ln["a"]) < 1e-6 for x in ln["members"]),
          "risers of one side wall line up over their drain line")
    check(all(DW.math.hypot(arm["T"][0] - arm["fx"]["out"][0], arm["T"][1] - arm["fx"]["out"][1])
              >= DW.min_arm(arm["fx"]["drain"]) - 1e-6 for x in ln["members"] for arm in x["arms"]),
          "side-wall trap arms leave room for the tee hub")
    # mirrored row: back-to-back urinals share a riser; two back-to-back WCs never do
    r = DW.plan(_row_fixtures(), DW.Options(p_main=-2.5, a_lo=0, a_hi=163))
    check(r["main"] == 3.0 and r["dfu"] == 20 and r["ok"], "row: 3in main, 20 DFU, passes")
    shared = [it for it in r["fixtures"] if it["shared"]]
    check(len(shared) == 1 and len(shared[0]["members"]) == 2, "back-to-back urinals on one riser (common vent)")
    # back-to-back lavatories in a thin partition: flagged with the depth the double fitting needs
    thin = [_fx("wc1", "floor", (18, 12, -0.5), (18, -2.5), 3, 2, 4, 17, wc=True),
            _fx("lavA", "wall", (78, 15, 17), (81.4, 15), 1.5, 1.25, 1, 34, side=True),
            _fx("lavB", "wall", (84.8, 15, 17), (81.4, 15), 1.5, 1.25, 1, 34, side=True)]
    rt = DW.plan(thin, DW.Options(p_main=-2.5, a_lo=0, a_hi=163))
    check(any(c.ref == "Layout" and "back to back" in c.text and not c.ok for c in rt["checks"]),
          "back-to-back in a thin partition fails with the depth it needs")
    sh = [it for it in rt["fixtures"] if it["shared"]]
    check(len(sh) == 1 and abs(sh[0]["stack"][0] - 81.4) < 1e-6, "back-to-back riser stays on the partition centre")
    wcs = [_fx("wcA", "floor", (80, 12, 0), (80, -2.5), 3, 2, 4, 17, wc=True),
           _fx("wcB", "floor", (81, 12, 0), (81, -2.5), 3, 2, 4, 17, wc=True)]
    r2 = DW.plan(wcs, DW.Options(p_main=-2.5, a_lo=0, a_hi=163))
    check(any(c.ref.startswith("IPC 706.3") and not c.ok for c in r2["checks"]),
          "two WCs on one double sanitary tee fail (Table 706.3)")
    # invert: too shallow fails, auto passes
    shallow = DW.plan(_row_fixtures(), DW.Options(p_main=-2.5, a_lo=0, a_hi=163, invert=12))
    check(not shallow["ok"] and any("too shallow" in c.text for c in shallow["checks"]), "shallow sewer invert fails")
    check(any("too shallow" in text for text in DW.build_errors(shallow)),
          "shallow sewer invert blocks network build")
    empty = DW.plan([], DW.Options(p_main=-2.5, a_lo=0, a_hi=79))
    check(any("No fixtures" in text for text in DW.build_errors(empty)),
          "missing sanitary connectors block network replacement")
    # 1/8"/ft is too flat for a 2" main
    flat = DW.plan([_fx("lav1", "wall", (60, 2, 17), (60, -2.5), 1.5, 1.25, 1, 34)],
                   DW.Options(p_main=-2.5, a_lo=0, a_hi=79, slope=0.125))
    check(any(c.ref == "IPC 704.1" and not c.ok for c in flat["checks"]), "1/8in/ft on a 2in main fails")
    # wye-geometry formulas match the generated family
    check(abs(DW.wye_l1(3.0) - 3.8) < 1e-9 and abs(DW.wye_l2(3.0) - 2.3) < 1e-9, "wye laying lengths match family")
    # a riser squeezed between two junctions finds a spot clear of both with room for its jog (it used to bounce)
    g_, j_ = DW.vent_gap(2.5), DW.jog_min(1.5)
    q_ = DW._free_spot(9.5, [203.0, -3.0, 18.5], g_, j_, 203.0)
    check(all(abs(q_ - x) >= g_ - 1e-6 for x in (203.0, -3.0, 18.5)) and abs(q_ - 9.5) >= j_ - 1e-6,
          "vent junction squeezed between two others moves clear of both (%.1f)" % q_)
    # a measured wye family (Revit's own) drives the plan, and the next plan without one is back on the formulas
    big = DW.plan(_row_fixtures(), DW.Options(p_main=-2.5, a_lo=0, a_hi=163, wye={3.0: (6.0, 5.0, 7.0),
                                                                                  4.0: (7.5, 6.5, 9.0)}))
    msz = big["main"]
    got = (DW.wye_l1(msz), DW.wye_l2(msz), DW.wye_l3(msz))
    base = DW.plan(_row_fixtures(), DW.Options(p_main=-2.5, a_lo=0, a_hi=163))
    ws = sorted(w["wa"] for w in big["main_wyes"])
    check(got[0] in (6.0, 7.5) and abs(DW.wye_l1(3.0) - 3.8) < 1e-9 and big["ok"] == base["ok"]
          and all(ws[i + 1] - ws[i] >= got[0] + got[1] + 1.0 - 1e-6 for i in range(len(ws) - 1)),
          "measured wye lengths used for one plan, wyes spaced by them (%s)" % (got,))
    fsrc = open(os.path.join(LIB_DIR, "odishared", "dwvfit.py"), encoding="utf-8").read()   # the shared wye
    check('"Nominal Diameter * 1.1 + 0.5\\""' in fsrc and '"Nominal Diameter * 0.6 + 0.5\\""' in fsrc
          and '"Nominal Diameter * 1.3 + 0.5\\""' in fsrc, "family formulas are the ones dwvmath mirrors")


def test_fixed_fail():
    lay = L.fit_fixed(L.Config(), 60.0, 60.0)
    check(not lay.passed, "5x5 room fails")
    check(any("604.3" in c.ref for c in lay.failures) or any("fit" == c.ref for c in lay.failures),
          "5x5 failure cites WC clearance or fit")


def test_wet_together():
    """Together is near, not on one wall: round a corner counts as near, across the room does not."""
    class Lay(object):
        W, D = 96.0, 110.0

        def __init__(self, wall, along):
            self.its = {"wc": (("back", 18.0, 20.0)), "lav": (wall, along, 20.0)}

        def item(self, k):
            if k not in self.its:
                return None
            o = type("It", (), {})()
            o.wall, o.along, o.width = self.its[k]
            return o
    check(L.wet_gap(Lay("back", 78.0), "lav") == 40.0 and L.wet_gap(Lay("left", 70.0), "lav") == 68.0,
          "wet fixtures: measured along the walls, round the corner")
    check(L.wet_spread(Lay("left", 70.0)) == L.wet_spread(Lay("back", 78.0)) == 0,
          "wet fixtures: near round a corner counts as much as along the WC's own wall")
    check(L.wet_spread(Lay("front", 60.0)) > 0 and L.wet_spread(Lay("right", 100.0)) > 0, "wet fixtures: across is apart")
    for who in ({}, dict(room_type="men", urinal=C.URINALS[0]), dict(room_type="men", urinal=C.URINALS[0], acc=("baby", "soap", "towel"))):
        cfg = L.Config(**who)
        lay = L.optimize(cfg)[0]
        less = [t for t in L.templates(cfg) if t[2] == lay.swing for W in range(60, 121, 2) for Dd in range(60, 121, 2)
                if W * Dd * 1.05 < lay.W * lay.D and L.evaluate(cfg, float(W), float(Dd), t, quick=True).passed]
        check(not less, "no room given: nothing passes more than 5% below {0} x {1} {2}".format(lay.W, lay.D, less[:2]))


def test_sewer_direction():
    """The compass: the WC's wall goes toward the sewer where that passes, in a new room and within walls."""
    from adarestroom import roughmath as RMT
    rooms = {}
    for name, way in (("in", (0, 1)), ("right", (1, 0)), ("out", (0, -1)), ("left", (-1, 0)), ("auto", None)):
        cfg = L.Config(sewer=way, floor_drain=False)
        cfg.sewer_hands = L.step_templates(cfg, {})
        best, per = L.optimize(cfg)
        hand = L.sewer_hand(cfg, best, L.hands_of(cfg, best.tpl), "right")
        rooms[name] = best
        check(best.passed and L.sewer_side(cfg, best, hand) == 0, "sewer {0}: passes, the WC's wall on its side".format(name))
        small = min(l.W * l.D for l in per if l.swing == best.swing) * 1.05 + 0.01
        check(L.wet_spread(best) == min(L.wet_spread(l) for l in per if l.swing == best.swing and l.W * l.D <= small),
              "sewer {0}: the wet fixtures stay gathered".format(name))
    check(len(set(rooms[k].door_wall for k in ("in", "right", "out"))) == 3, "each direction has its own arrangement")
    check(rooms["auto"].area_sf <= min(l.area_sf for l in rooms.values()) + 0.01, "Auto keeps the smallest room")
    space = dict(along=110.0, deep=110.0, obstacles=(), door=None)
    for way in ((1, 0), (-1, 0), (0, 1)):
        lay = L.room_layouts(L.Config(sewer=way), space, None)[0]
        check(lay.passed and L.sewer_side(lay.cfg, lay, lay.cfg.hand) == 0, "within walls, sewer {0}: followed".format(way))
    kw = dict(corridor_w=36.0)
    check(L.templates(L.Config(**kw)), "a corridor too narrow for either swing still has layouts to show, failing")
    side = RMT.outlet_side
    check((side(0.0, (1, 0), (0, 1)), side(180.0, (1, 0), (0, 1)), side(90.0, (1, 0), (0, 1), "lo"),
           side(None, (1, 0), (0, 1), "lo"), side(90.0, (1, 0), (0, 1))) == ("hi", "lo", "lo", "lo", "hi"),
          "the row's end follows the direction; square to the row the chosen end holds")
    src = io.open(os.path.join(LIB_DIR, "adarestroom", "roughin.py"), encoding="utf-8").read()
    check("_other_end(doc, rf, env[" in src and '"side": r["side"]' in src,
          "an update takes the cut-offs to the other end when the direction is turned")


def test_existing_room():
    """Placing in a room that is there: the real door stays, both mirror images are tried."""
    cfg = L.Config(row=False, floor_drain=True)
    for left, hinge in ((True, 8.0), (False, 112.0)):
        kw = dict(door_leaf=36.0, swing="in", door_at=8.0, row=False)
        space = dict(along=120.0, deep=100.0, obstacles=(), door=dict(hinge=hinge, left=left, leaf=36.0, swing="in"))
        ls = L.room_layouts(L.Config(**kw), space, None)
        check(ls and ls[0].passed, "10' x 8'-4 room with a {0}-hinged door passes".format("left" if left else "right"))
        check(all(l.cfg.hinge_off == 8.0 and l.swing == "in" for l in ls), "the door stays where it is")
        check(all(sorted((l.W, l.D)) == [100.0, 120.0] for l in ls), "the room keeps its size")
    ls = L.room_layouts(cfg, dict(along=120.0, deep=100.0, obstacles=(), door=None), None)
    check(ls[0].passed and len(set(l.cfg.hand for l in ls)) == 2, "no door: both mirror images are tried")
    cabinet = ("Cabinet", (96.0, 76.0, 120.0, 100.0, 0.0, 84.0), 1)          # far right corner, seen from the corridor
    ls = L.room_layouts(cfg, dict(along=120.0, deep=100.0, obstacles=(cabinet,), door=None), None)
    check(ls[0].passed and all(len(l.cfg.obstacles) == 1 for l in ls), "a cabinet in the corner is worked around")
    check(L.Config(door_at=46.5).hinge_off == 46.5 and L.Config(hinge_off=46.5).hinge_off == C.HINGE_OFF_MAX,
          "a real door may stand past the offset you can type")
    tab = open(os.path.join(LIB_DIR, "adarestroom", "createtab.py"), encoding="utf-8").read()
    check('kw["door_at"] = self._door_at[1]' in tab, "editing keeps a door that stands past it")

    wc = RM.Found(1, "wc", (0, 0, 20, 30, 0, 30), family="WC", category="Plumbing Fixtures")
    lav = RM.Found(2, "lav", (0, 40, 20, 60, 0, 30), family="Lav", category="Plumbing Fixtures")
    unknown = RM.Found(3, None, (20, 40, 30, 60, 0, 30), family="Unknown", category="Plumbing Fixtures")
    bar = RM.Found(4, "grab", (0, 0, 2, 40, 30, 32), family="Bar")
    check(RM.existing_item_conflicts([wc, lav, unknown, bar], ["wc", "lav", "grab_side"], 1) ==
          [lav, unknown, bar], "existing items not safely reused block placement; held WC is kept")
    check(not RM.existing_item_conflicts([wc], ["wc"], 1), "held WC does not block placement")
    check(RM.existing_item_conflicts([wc], ["wc"], None) == [wc], "unheld WC blocks duplicate")

    tree = ast.parse(tab)
    same = next(node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name == "same_space")
    scope = {}
    run_defs([same], "createtab.py", scope)
    space = dict(along=120.0, deep=100.0, door=dict(hinge=8.0, left=True, leaf=36.0, swing="in"),
                 door_id=10, wc=("WC", (0, 0, 20, 30, 0, 30), 1), obstacles=(cabinet,))
    changed = dict(space, wc=("WC", (1, 0, 21, 30, 0, 30), 1))
    check(scope["same_space"](space, dict(space)), "unchanged room keeps its preview")
    check(not scope["same_space"](space, changed), "moving the held WC invalidates the preview")
    check(not scope["same_space"](space, dict(space, door_id=11)), "replacing the door invalidates the preview")
    check(not scope["same_space"](space, dict(space, obstacles=(("Cabinet", cabinet[1], 2),))),
          "replacing an obstacle invalidates the preview")

    cls = next(node for node in tree.body if isinstance(node, ast.ClassDef) and node.name == "CreateTab")
    place = next(node for node in cls.body if isinstance(node, ast.FunctionDef) and node.name == "_place_in_room")

    class Box(object):
        pass

    class Window(object):
        def __init__(self, initial, fresh):
            self.space, self.fresh = initial, fresh
            self.layout = Box()
            self.layout.cfg, self.layout.items = Box(), []
            self.layout.cfg.held_wc = None
            self.layout.passed = True
            self._computing = False
            self.saved = False
            self.resources_dir = "resources"
            self.calc = {}
            self.built = []
            self.done_calls = []
            self.app = Box()
            self.app.after_build = lambda res: self.built.append(res)

        def _read_space(self, room, wall):
            self.space = self.fresh
            return True

        def _read_back(self, res, what, edit):
            self.app.after_build(res)
            self.editing = edit

        wall_moves = {}

        def _walls_question(self):
            return u"The walls stay. "

        def _plan_now(self):
            self.planned = True

        def _done(self, message, sev=None):
            self.done_calls.append((message, sev))
            return message

        def _failed(self, message):
            self.done_calls.append((message, "fail"))
            return message

        def _save_last(self):
            self.saved = True

        def hand(self):
            return "right"

        def save_store(self):
            return {}

        def _dispatch(self, fn):
            fn()

        def _sync_enabled(self):
            pass

        def chk(self, name):
            return name == "chkPipes"

    doc, host, uidoc, severity = Box(), Box(), Box(), Box()
    doc.GetElement = lambda eid: eid
    host.doc, host.uidoc = doc, uidoc
    severity.FAIL = "fail"
    scope.update({"HOST_APP": host, "SV": severity, "pick_space": lambda unused: ("room", "wall")})
    run_defs([place], "createtab.py", scope)
    fresh = dict(space, room="room", wall="wall", found=[])
    window = Window(None, fresh)
    result = scope["_place_in_room"](window)
    check(window.planned and not window.saved and "preview refreshed" in result,
          "picking a room refreshes the preview without applying")
    window = Window(fresh, dict(fresh, wc=changed["wc"]))
    result = scope["_place_in_room"](window)
    check(window.planned and not window.saved and "preview refreshed" in result,
          "a changed room refreshes the preview without applying")
    window = Window(fresh, dict(fresh, found=[unknown]))
    result = scope["_place_in_room"](window)
    check(not window.saved and "cannot yet be safely reused" in result,
          "an unrecognized plumbing fixture blocks apply before model changes")
    reusable = dict(fresh, found=[wc], a=0.0, R=120.0, Y=100.0, wall_t=5.0, name="Restroom 101")
    wc_item = Box()
    wc_item.key = "wc"
    applied = []
    alerts = [False]
    opts_box = Box()
    opts_box.wall_finish = Box()
    opts_box.wall_finish.thickness = 0.5
    severity.OK, severity.WARN = "ok", "warn"
    scope.update({
        "_confirm_failures": lambda lay, verb: True,
        "forms": Box(),
        "_options": lambda win, n=1: opts_box,
        "frame_from": lambda *a: "frame",
        "_ensure": lambda *a: ({}, {}),
        "_apply_layout_and_networks": lambda doc, win, fn, resources_dir=None: (applied.append(fn()) or applied[-1], []),
        "build_in_room": lambda *a: {"rid": 42, "name": "Restroom 101", "notes": []},
        "_summary": lambda *a: "",
        "_plumbing_failed": lambda lines: False,
    })
    scope["forms"].alert = lambda *a, **k: alerts[0]

    window = Window(reusable, reusable)
    window.layout.items = [wc_item]
    window.layout.cfg.held_wc = 1
    result = scope["_place_in_room"](window)
    check(result == "Not placed." and not applied and window.space == reusable,
          "reusable existing items pass audit and cancel cleanly when user declines")

    alerts[0] = True
    window = Window(reusable, reusable)
    window.layout.items = [wc_item]
    window.layout.cfg.held_wc = 1
    scope["_place_in_room"](window)
    check(len(applied) == 1 and window.saved and window.space is None and len(window.built) == 1
          and any("Placed in Restroom 101" in msg for msg, _s in window.done_calls),
          "reusable existing items pass audit and invoke apply_layout_and_networks when confirmed")


def test_fixture_connectors():
    def record(connectors, **extra):
        return dict({"key": "other", "name": "Fixture", "connectors": connectors}, **extra)

    def conn(system, connected, assigned):
        return {"system": system, "connected": connected, "assigned": assigned}

    checks = RM.fixture_connector_checks([record([conn("cw", False, None)])])
    check(len(checks) == 1 and not checks[0].ok and checks[0].severity == "fail",
          "open fixture connector fails")
    for rec in (record([]), record(None, error="unavailable"), record([conn("cw", None, None)]),
                record([conn(None, True, True)]),
                record([conn("cw", True, False)])):
        checks = RM.fixture_connector_checks([rec])
        check(len(checks) == 1 and not checks[0].ok and checks[0].severity == "warn",
              "unknown fixture connector state remains unverified")
    checks = RM.fixture_connector_checks([record([conn("cw", True, True)]),
                                          record([conn("cw", False, None)])])
    check(len(checks) == 2 and checks[0].ok and not checks[1].ok and "sizing" in checks[0].text,
          "fixture connector results are independent and do not claim sizing")
    checks = RM.fixture_connector_checks([record([conn("cw", True, True), conn("san", True, True)], key="lav")])
    check(len(checks) == 1 and not checks[0].ok and "hot water" in checks[0].text,
          "a lavatory without a recognized hot-water connector requires review")


def _box(x0, y0, z0, x1, y1, z1):
    return [(x, y, z) for x in (x0, x1) for y in (y0, y1) for z in (z0, z1)]


def test_standards():
    """Prepare Family: measuring a vendor family, its size in the catalog, and back."""
    wc = ST.BY_NAME[C.WATER_CLOSETS[0].family]
    bowl, tank = _box(-7, -20, 0, 7, 6, 17.5), _box(-9, 2, 16, 9, 9, 30)        # front to -Y, back at y = 9
    turned = [(y, -x, z) for x, y, z in bowl + tank]
    check(ST.guess_turn(bowl + tank) == 0, "tank at the back: as modelled")
    t = ST.guess_turn(turned)
    r0, r1 = ST.fit(wc, bowl + tank, "level", 0), ST.fit(wc, turned, "level", t)
    check(t in (90, 270) and [r1[k] for k in "wdh"] == [18.0, 29.0, 30.0], "turned family: turned back, same size")
    check([r0[k] for k in ("w", "d", "h", "face", "bottom")] == [18.0, 29.0, 30.0, 17.5, 0.0], "WC size and seat height")
    check(not ST.remarks(wc, r0, ("Sanitary", "DomesticColdWater")), "a good WC: nothing to look at")
    low = dict(r0, face=16.5)
    check(any("604.4" in x for x in ST.remarks(wc, low)) and any("any size" in x for x in ST.remarks(wc, low)),
          "a low seat is said, and that no room size helps")
    tp = [s for s in ST.SLOTS if s.key == "tp"][0]
    check(any("307.2" in x for x in ST.remarks(tp, dict(w=6, d=6.5, h=11, bottom=19.0))), "a deep dispenser is said")
    # connectors: the ODI outlet (12" from the wall, down) and supply, in the vendor family's own axes
    prims = [("cylz", 0.0, -12.0, 1.5, -0.5, 0.0, "m", None), ("box", -7.0, -5.0, -1.0, 0.0, 7.0, 9.0, "m", None)]
    cons = [("Sanitary", 3.0, 0, (0, 0, -1)), ("DomesticColdWater", 0.5, 1, (0, 1, 0))]
    got = ST.rough_in(prims, cons, bowl + tank, r0)                 # its back is at y = 9
    check(got == [("Sanitary", 3.0, (0, -3.0, -0.5), (0, 0, -1)), ("DomesticColdWater", 0.5, (-6.0, 9.0, 8.0), (0, 1, 0))]
          or [tuple(round(float(v), 6) + 0.0 for v in g[2] + g[3]) for g in got] ==
          [(0.0, -3.0, -0.5, 0.0, 0.0, -1.0), (-6.0, 9.0, 8.0, 0.0, 1.0, 0.0)], "ODI connectors in the vendor family")
    for turn in (0, 90, 180, 270):
        p = (3.0, -5.0, 7.0)
        q = ST.unseen(ST.seen([p], "level", turn)[0], "level", turn)
        check(max(abs(q[i] - p[i]) for i in range(3)) < 1e-9, "axes there and back, turned {0}".format(turn))
    p = ST.unseen(ST.seen([(3.0, -5.0, 7.0)], "wall")[0], "wall")
    check(p == (3.0, -5.0, 7.0), "axes there and back, on the wall")
    base = L.optimize(L.Config(row=False))[0]
    rev = C.REVISION[0]
    try:
        ST.apply({wc.name: dict(r0, d=34.0, family="Vendor", type="A", file="Vendor.rfa")})
        o = C.WATER_CLOSETS[0]
        check(o.depth == 34.0 and o.seat == 17.5 and "Vendor" in o.Label and C.REVISION[0] > rev, "catalog has the real size")
        lay = L.optimize(L.Config(row=False))[0]
        check(lay is not None and [i for i in lay.items if i.key == "wc"][0].proj == 34.0, "the layout is planned for it")
    finally:
        ST.apply({})
    again = L.optimize(L.Config(row=False))[0]
    check((again.W, again.D) == (base.W, base.D) and C.WATER_CLOSETS[0].depth == ST.original(C.WATER_CLOSETS[0]).depth,
          "back to the ODI family")
    tmp = tempfile.mkdtemp()
    try:
        ST.put(tmp, wc.name, dict(r0, family=u"V\u00e9ndor", type="A", file="v.rfa"))
        check(ST.load(tmp)[wc.name]["family"] == u"V\u00e9ndor" and not ST.sync(tmp), "record is saved and read")
        ST.put(tmp, wc.name, None)
        check(not ST.load(tmp) and not ST.current(), "record is taken away")
    finally:
        shutil.rmtree(tmp)
        ST.apply({})


def test_selection_routing():
    path = os.path.join(LIB_DIR, "adarestroom", "app.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    cls = next(node for node in tree.body if isinstance(node, ast.ClassDef) and node.name == "RestroomApp")
    route = next(node for node in cls.body if isinstance(node, ast.FunctionDef) and node.name == "route")

    class Box(object):
        pass

    class Create(object):
        def __init__(self):
            self.calls = []

        def start_new(self):
            self.calls.append("new")

        def _smallest(self, sender, args):
            self.calls.append("smallest")

        def open_room(self, room, mine, fresh=True):
            self.calls.append(("open", room, mine, fresh))
            return True

        def start_edit(self, element):
            self.calls.append("edit")
            return True

    class Window(object):
        def __init__(self):
            self.create, self.tabs = Create(), Box()
            self.tabCreate, self.tabCheck = object(), object()
            self.selected = set()

        def load(self, room):
            self.loaded = room
            self.rr, self.restroom = Box(), standing["restroom"]
            self.rr.ok, self.rr.found = True, standing["found"]

    standing = {"found": [], "restroom": None}
    host, room_reader, edit, builder = Box(), Box(), Box(), Box()
    host.doc, host.uidoc = object(), Box()
    host.uidoc.Selection = Box()
    room_reader.selected_room = lambda doc, uidoc: "room"
    edit.belongs = lambda doc, ids: None
    builder.eid_val = lambda value: value
    scope = {"HOST_APP": host, "RS": room_reader, "E": edit, "B": builder}
    run_defs([route], path, scope)

    for first in (True, False):
        host.uidoc.Selection.GetElementIds = lambda: []
        window = Window()
        scope["route"](window, first=first)
        check(window.create.calls == ["new", "smallest"] and window.tabs.SelectedItem is window.tabCreate,
              "empty selection starts smallest new layout (first={0})".format(first))
    host.uidoc.Selection.GetElementIds = lambda: [1]
    for what, found, inside, picked, first in (
            ("empty room", [], None, None, True), ("room with fixtures of others", ["wc"], None, None, True),
            ("room with a restroom of the tool, the Room itself selected", ["wc"], 7, None, True),
            ("room with a restroom of the tool, a part selected", ["wc"], 7, 1, False)):
        edit.belongs = lambda doc, ids: picked
        standing.update(found=found, restroom=inside)
        window = Window()
        scope["route"](window, first=first)
        check(window.loaded == "room" and window.create.calls == [("open", "room", picked or inside, first)],
              "selected {0}: Check and Create both take it".format(what))
        check(window.tabs.SelectedItem is window.tabCreate, "selected {0}: opens on Create".format(what))
    scope["route"](window, prefer="check")
    check(window.tabs.SelectedItem is window.tabCheck, "asked for Check: opens on Check")


def test_read_back():
    """A build that stands is never reported as not placed because reading it back failed."""
    folder = os.path.join(LIB_DIR, "adarestroom")
    src = io.open(os.path.join(folder, "createtab.py"), encoding="utf-8").read()
    cls = next(n for n in ast.parse(src).body if isinstance(n, ast.ClassDef) and n.name == "CreateTab")
    fn = next(n for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == "_read_back")
    import traceback
    scope = {"traceback": traceback, "SV": types.SimpleNamespace(WARN="warn")}
    run_defs([fn], "createtab.py", scope)

    def run(edit, after=None, start=None):
        said, errors, calls = [], [], []

        def step(name, ex):
            def go(x):
                calls.append(name)
                if ex:
                    raise ex
            return go
        tab = types.SimpleNamespace(
            app=types.SimpleNamespace(after_build=step("check", after), _show_error=lambda t, d: errors.append(d)),
            start_edit=step("edit", start), _done=lambda t, sev=None: said.append((t, sev)), _dispatch=lambda g: g())
        scope["_read_back"](tab, {"restrooms": [1]}, u"Placed", edit)
        return said, errors, calls
    check(run(True) == ([], [], ["check", "edit"]) and run(False)[2] == ["check"], "read back: Check, then Create to edit")
    for kw in ({"after": ValueError("x")}, {"start": ValueError("x")}):
        said, errors, _c = run(True, **kw)
        check(len(said) == 1 and said[0][0].startswith("Placed, but") and said[0][1] == "warn" and "ValueError" in errors[0],
              "read back fails: says it is placed, with the details")
    both = src + io.open(os.path.join(folder, "multitab.py"), encoding="utf-8").read()
    check(both.count("self._read_back(") == 5 and both.count("app.after_build(") == 1,
          "every Place and Update reads back apart from the build")


def test_button_files():
    xaml = os.path.join(LIB_DIR, "adarestroom", "app.xaml")
    ET.parse(xaml)
    check(True, "app.xaml parses")
    names = set()
    for el in ET.parse(xaml).iter():
        n = el.attrib.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name")
        if n:
            names.add(n)
    from adarestroom import settings as SET
    xaml_names = set(names)
    names |= set(SET.names())                       # the settings column is built in code (ui.form)
    tab = open(os.path.join(LIB_DIR, "adarestroom", "createtab.py"), encoding="utf-8").read()
    used = set(re.findall(r'"((?:rb|cb|tb|chk|txt|lb|cv|btn|exp|pnl|grid|edit|acc|fam)[A-Z][A-Za-z]*)"', tab))
    missing = sorted(n for n in used if n not in names)
    check(not missing, "every control createtab.py names is in app.xaml {0}".format(missing))
    app_src = open(os.path.join(LIB_DIR, "adarestroom", "app.py"), encoding="utf-8").read()
    used = set(re.findall(r"self\.((?:rb|cb|tb|chk|txt|lb|cv|btn|exp|pnl|tab)[A-Z][A-Za-z]*)", app_src))
    missing = sorted(n for n in used if n not in names)
    check(not missing, "every control app.py uses is in app.xaml {0}".format(missing))
    for n in ("rbWcLeft", "rbWcRight", "rbSwingAuto", "rbLavBeside", "chkTarget", "tbTarget", "pnlThemes", "pnlPresets", "lbWhy", "pnlWall", "tbWallDim",
              "cbSelWall", "tbSelOff", "chkSelInclude", "rbPlaceWall", "tbOffAlong", "tbOffDepth",
              "cbStepDoor", "cbStepWc", "cbStepLav", "cbStepUrinal", "txtRoomHead", "btnSmallest", "tbHingeOff", "txtHingeNote",
              "chkSizeLock", "chkKeepMine", "cvPlan", "btnPlace", "tbCorridorW", "tabs", "tabCheck", "tabCreate",
              "rbPlaceRoom", "pnlPlaceRoom", "btnPickRoom", "btnPlane", "pnlChecks", "pnlCkChecks", "txtPickRoom", "btnSelectWhole", "btnUpdateSystems", "lbChanged", "expChanged", "cvCheck", "cbCkSwap", "cbSelFam"):
        check(n in names, "xaml has " + n)
    check(len(xaml_names) == len([1 for el in ET.parse(xaml).iter()
                                  if el.attrib.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name")]),
          "control names are unique")
    both = sorted(xaml_names & set(SET.names()))
    check(not both, "no control is both in app.xaml and in the settings list {0}".format(both))
    btn_src = open(os.path.join(os.path.dirname(BTN_DIR), "ADA Restroom.pushbutton", "script.py"), encoding="utf-8").read()
    check(btn_src.index("layout.warm_up()") < btn_src.index("from adarestroom import app"),
          "the button warms the engine up before it builds the window")
    th = L.warm_up() or None
    if th is not None:
        th.join()
    check(L._WARM and L.warm_up() is None, "the warm-up runs once")
    for btn in ("ADA Restroom.pushbutton",):
        src = open(os.path.join(os.path.dirname(BTN_DIR), btn, "script.py"), encoding="utf-8").read()
        ast.parse(src)
        check("app.launch(" in src, btn + " opens the shared window")
    src = open(os.path.join(os.path.dirname(BTN_DIR), "Prepare Family.pushbutton", "script.py"), encoding="utf-8").read()
    ast.parse(src)
    check("prepare.run(" in src, "Prepare Family button")
    pre = set(el.attrib.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name")
              for el in ET.parse(os.path.join(LIB_DIR, "adarestroom", "prepare.xaml")).iter())
    psrc = open(os.path.join(LIB_DIR, "adarestroom", "prepare.py"), encoding="utf-8").read()
    used = set(re.findall(r"self\.((?:cb|tb|chk|txt|lbl|btn|row)[A-Z][A-Za-z]*)", psrc))
    check(used and not used - pre, "every control prepare.py uses is in prepare.xaml {0}".format(sorted(used - pre)))
    for mod in ("families.py", "builder.py", "edit.py", "fittings.py", "dwv.py", "modelscene.py", "roomscene.py", "track.py",
                "overlay.py", "planview.py", "createtab.py", "app.py", "prepare.py", "standards.py"):
        ast.parse(open(os.path.join(LIB_DIR, "adarestroom", mod), encoding="utf-8").read())
        check(True, mod + " parses")



def test_window():
    """The window follows the ODI UI standard (docs/UI_STANDARD.md): no style block and no colours of its own
    (odishared.ui.theme), the kit's checks list and severity words, Create and Check tabs, the standard's words."""
    lib = os.path.join(LIB_DIR, "adarestroom")
    xaml = io.open(os.path.join(lib, "app.xaml"), encoding="utf-8").read()
    src = u"".join(io.open(os.path.join(lib, n), encoding="utf-8").read() for n in ("app.py", "createtab.py"))
    check("Window.Resources" not in xaml and "StaticResource" not in xaml, "no style block of its own in app.xaml")
    check(not re.search(r'"#[0-9A-Fa-f]{6}"', xaml), "no colours in app.xaml: Kit* brushes only")
    check("FromArgb" not in src and "FromRgb" not in src and "def brush(" not in src, "no colours of its own in the Python")
    check("UT.apply(self)" in src and "UC.fill(" in src and "SV.headline(" in src,
          "the window takes the kit's theme, checks list and headline")
    for old in (u"Check room", u"Create new", u"Smallest passing room", u"Pick room and wall", u"checks pass",
                u"check(s) fail"):
        check(old not in xaml and old not in src, "the standard's words: no " + old)
    for word in (u"Arrange for me", u"Pick room or line", u"Reference plane", u'Header="  Create  "',
                 u'Header="  Check  "'):
        check(word in xaml, "app.xaml says " + word)
    check(xaml.index(u'x:Name="tabCreate"') < xaml.index(u'x:Name="tabCheck"'), "Create is the first tab")
    check("UW.Bridge" in src and "UW.launch(" in src and "def run_in_revit" not in src,
          "launch, run_in_revit and dispatch come from odishared.ui.window")
    pv = io.open(os.path.join(lib, "planview.py"), encoding="utf-8").read()
    check("RV.marker(" in pv and "RV.show(" in src and "chkMarks" in xaml and "chkCkMarks" in xaml,
          "review markers on both plans; Check zooms to the item in Revit")
    check("TaskDialog" not in src and src.count("forms.alert(") == 5,
          "results in the window; dialogs confirm placement, repair actions and letting hand work go")
    for name in ("btnUpdateSystems", "pnlCkSystems", "expSystems", "txtSysResult"):
        check('x:Name="{0}"'.format(name) in xaml, "app.xaml has " + name)
    check("pnlSystemAudit" in xaml, "app.xaml has pnlSystemAudit")
    # three columns in both tabs: settings left, the plan in the middle, Checks first on the right (UI_STANDARD 1)
    xn = "{http://schemas.microsoft.com/winfx/2006/xaml}Name"
    parent = dict((ch, p) for p in ET.fromstring(xaml.encode("utf-8")).iter() for ch in p)
    named = dict((e.attrib[xn], e) for e in parent if xn in e.attrib)

    def column(name):
        e = named[name]
        while not any(k.endswith("Grid.ColumnDefinitions") and len(k2) == 5 for k2, k in
                      [(list(ch), ch.tag) for ch in parent[e]]):
            e = parent[e]
        return int(e.attrib.get("Grid.Column", 0))
    for col, what in ((0, "pnlRoom pnlForm pnlTarget editPanel tbCorridor chkFollow"),
                      (2, "cvPlan btnMLeft btnMRemove btnMUndo btnSmallest btnMArrange chkMarks chkZones cvCheck chkCkMarks"),
                      (4, "pnlFix pnlChecks pnlSel pnlMulti pnlWall pnlSystemAudit expPlaced lbWhy pnlCkChecks pnlCkSel "
                          "pnlCkSystems btnUpdateSystems lbCkItems lbChanged lbUnknown")):
        wrong = [n for n in what.split() if column(n) != col]
        check(not wrong, "column {0} holds {1} {2}".format(col, what, wrong))
    for tabs in ("tabsCreate", "tabsCheck"):
        heads = [ch.attrib.get("Header") for ch in named[tabs]]
        check(heads[:3] == ["Checks", "Selection", "Systems"], "right of the plan: Checks first, then Selection, Systems")
    check(xaml.index('"pnlFix"') < xaml.index('"pnlChecks"'), "How to pass stands above the Checks")
    check(xaml.count("<GridSplitter") == 4, "splitters between the columns")
    check("expPlaced" in xaml and "_show_placed(" in src, "the result of Place / Update shows under Placed last")



def near(a, b, tol=0.05):
    return abs(a - b) <= tol


def test_toolbar():
    """The toolbar over the plan, single-user rooms: the arrows take an item to its next place, the others making room,
    Take out leaves it out, and Undo brings back each arrangement in turn (createtab's own methods on stand-in controls,
    with the real engine)."""
    import copy
    from adarestroom import arrange as AR
    path = os.path.join(LIB_DIR, "adarestroom", "createtab.py")
    tree = ast.parse(io.open(path, encoding="utf-8").read())
    cls = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == "CreateTab")
    want = ("_arrangement", "_standing", "_stand", "_note_change", "undo", "take_out", "step_item", "_on_screen", "_pin", "_pins_in", "_try_in",
            "_moved", "_say_moved", "by_hand", "_let_go")
    funcs = ("view_walls", "view_offset", "with_user_pins")
    NS = types.SimpleNamespace
    said = []
    scope = {"copy": copy, "SV": NS(WARN="warn"), "STEP_COMBOS": (("a", (), "lav"),), "_role_label": lambda k: k.title(),
             "MT": NS(UNDO_MAX=50, shift_down=lambda: False), "AR": AR, "PINNABLE": AR.MOVABLE, "C": C, "L": L, "VWALL_NAME": {"back": u"Back wall"},
             "FL": NS(to_view=lambda w, *v: w), "PV": NS(VIEW=())}
    run_defs([n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in funcs] +
                            [n for n in cls.body if isinstance(n, ast.FunctionDef) and n.name in want], path, scope)
    cfg = L.Config(acc=("mirror", "soap", "towel", "dryer", "hook", "switch", "gfci", "sign"))
    first = L.evaluate(cfg, 110.0, 110.0, ("back", "front_lo", "in", None))

    class Tab(object):
        def __init__(self):
            self.layout, self.res = first, {"cfg": cfg, "mode": "space"}
            self.plan = NS(data=NS(f=lambda u, v: (u, v)))
            self.flow_world, self.flow_lead, self.compass = None, [], NS(set=lambda b: None)
            self.c = dict((n, NS(IsEnabled=True, IsChecked=n == "chkSelInclude", Text="x"))
                          for n in ("btnMLeft", "btnMRemove", "chkSelInclude", "chkFitSpace", "tbAlong", "tbDeep", "tbHingeOff"))
            self.acc_boxes = {"soap": NS(IsChecked=True)}
            self.user_pins, self.pick, self.space, self.step = {}, None, None, "auto"
            self.sundo, self._now, self._filling, self._computing = [], None, False, False
            self.wall_moves, self.edit = {}, None
            self.wc_at = self._walk = self._move_note = None
            self.sel_key = "lav"
            self.app = NS(say=lambda *a: said.append(a[0]))

        def chk(self, n): return self.c[n].IsChecked
        def is_multi(self): return False
        def hand(self): return "right"
        def step_key(self, k): return self.step
        def set_steps(self, v): self.step = v["lav"]
        def set_hand(self, hand): pass
        def room_type(self): return NS(Key="men")
        def _sync_enabled(self): pass

        def recompute(self):                        # the real one notes the change, then lays out: pins are honoured
            self._note_change()
            self.layout = L.evaluate(scope["with_user_pins"](cfg, first, "right", self.user_pins), first.W, first.D, first.tpl)
            self._say_moved()
    for n in want:
        setattr(Tab, n, scope[n])

    def at(t, key="lav"):
        return (t.layout.item(key).wall, t.layout.item(key).along)
    t = Tab()
    t.recompute()
    check(not t.sundo and not t.user_pins, "toolbar: nothing to undo at first")
    a0 = at(t)
    t.step_item(1, True)
    check(at(t)[0] == a0[0] and near(at(t)[1], a0[1] + 1.0) and len(t.sundo) == 1, "toolbar: Shift and an arrow move 1 in")
    t.step_item(1)
    a1 = at(t)
    check(a1[0] == a0[0] and a1[1] > a0[1] + 3.0 and t.by_hand() == ["lav"],
          "toolbar: an arrow takes it to the next place, and only that item counts as placed by you {0}".format(a1))
    check(near(at(t, "mirror")[1], a1[1]) and "Went along" in said[-1] and "soap" in said[-1],
          "toolbar: the lavatory takes its mirror and soap along, and says so: " + said[-1])
    t.step_item(1)
    check(at(t)[0] != a0[0], "toolbar: past the end of the wall it goes round the corner")
    t.sel_key, t._walk = "hook", None
    t.step_item(1)
    check(sorted(t.by_hand()) == ["hook", "lav"] and t.user_pins["lav"].get("soft"),
          "toolbar: what was placed before stays, and gives way to what is moved now")
    n = len(t.sundo)
    t.acc_boxes["soap"].IsChecked = False
    t.recompute()
    t.undo()
    check(t.acc_boxes["soap"].IsChecked and len(t.sundo) == n, "toolbar: Undo puts back what was taken out")
    while t.sundo:
        t.undo()
    check(at(t) == a0 and not t.user_pins, "toolbar: Undo goes back to the first arrangement")
    t.sel_key = "mirror"
    t.step_item(1)
    check(not t.user_pins and "stays over the lavatory" in said[-1], "toolbar: the mirror is moved by the lavatory")
    t.sel_key = "lav"
    t.flow_world = 90.0
    t.recompute()
    t.undo()
    check(t.flow_world is None, "toolbar: Undo brings back the sewer's direction too")
    t.plan.data.f = lambda u, v: (-u, -v)               # the Revit view shows the room turned half round
    t.step_item(1, True)
    check(near(at(t)[1], a0[1] - 1.0), "toolbar: the right arrow goes right on the screen, however the plan is turned")
    t.undo()
    t.plan.data.f = lambda u, v: (u, v)
    t.step_item(-1, True)
    t.space = {"name": "another room"}
    t.recompute()
    check(not t.sundo, "toolbar: another room starts with nothing to undo")
    t.take_out()
    check(t.c["chkSelInclude"].IsChecked is False, "toolbar: Take out leaves the item out")


def test_arrange():
    """Moving an item to its next place (arrange.py): every item both ways in several rooms. Nothing breaks, nothing is
    left out, nothing overlaps, what serves something stays by it, and the floor never gives way to the walls."""
    import copy
    from adarestroom import arrange as AR
    kit = ("hook", "strobe", "grab_vert", "dryer", "mirror", "towel", "napkin", "sign", "soap", "switch", "gfci",
           "seat_cover", "emergency")

    def trier(cfg, lay, key):
        def pin(i, wall, along, **kw):
            return dict(wall=wall, along=along, w=i.width, d=i.proj, z0=i.z0, z1=i.z1, **kw)

        def go(wall, along, free=()):
            c = copy.copy(cfg)
            c.pins = dict((k, pin(lay.item(k), w, a, soft=k != key, loose=k in free)) for k, (w, a) in
                          AR.wanted(lay, key, wall, along).items())
            return L.evaluate(c, lay.W, lay.D, lay.tpl)
        return go
    men = L.Config(acc=kit, urinal=C.URINALS[0], room_type="men")
    baby = L.Config(acc=kit + ("baby",), urinal=C.URINALS[0], room_type="men")
    rooms = [("smallest unisex", L.optimize(L.Config())[0]), ("smallest men's", L.optimize(men)[0])]
    for name, cfg, size in (("10' x 10'", baby, 120.0), ("9' x 9'", L.Config(acc=kit), 108.0)):
        rooms.append((name, L.room_layouts(cfg, dict(along=size, deep=size, obstacles=(), door=None), None)[0]))
    went, changed, floor_first = {}, 0, 0
    for name, start in rooms:
        bad = []
        for key in [k for k in AR.MOVABLE if start.item(k) is not None]:
            for way in (1, -1):
                cur = start
                for _ in range(5):
                    r = AR.move(cur, key, way, trier(start.cfg, cur, key))
                    if not r.ok:
                        if not r.why:
                            bad.append((key, "refused without a reason"))
                        break
                    new, where = r.lay, (key, way, r.wall, round(r.along, 1))
                    went.setdefault(key, set()).add((name, r.wall, round(r.along)))
                    changed += bool(AR.moved(cur, new, key))
                    if set(AR.problems(new)) - set(AR.problems(cur)):
                        bad.append((where, "new problem"))
                    if set(i.key for i in cur.items) != set(i.key for i in new.items):
                        bad.append((where, "left out"))
                    for k in AR.SERVES:
                        i = new.item(k)
                        if i is not None and not L.at_home(L.home(new, k), i.wall, i.along):
                            bad.append((where, k + " away from what it serves"))
                    if key not in L.FLOOR:
                        floor_first += 1
                        if [k for k in AR.moved(cur, new) if k in L.FLOOR]:
                            bad.append((where, "a fixture gave way to it"))
                    ws = [i for i in new.items if i.wall and i.plane == "wall" and i.key in AR.MOVABLE]
                    for n, a in enumerate(ws):
                        for b in ws[n + 1:]:
                            if a.wall == b.wall and a.z0 < b.z1 - 0.1 and b.z0 < a.z1 - 0.1 and \
                                    abs(a.along - b.along) < (a.width + b.width) / 2.0 - 0.1:
                                bad.append((where, a.key + " on " + b.key))
                    cur = new
        check(not bad, "moving every item round a {0} room: nothing breaks {1}".format(name, bad[:3]))
    check(changed > 20 and floor_first > 100, "moving: the others make room ({0} times)".format(changed))
    check(len(set(w for _n, w, _a in went["lav"])) > 1 and len(set(w for _n, w, _a in went["hook"])) > 2,
          "moving: the lavatory and the hook go round the corner to other walls")

    # changing places with a neighbour on the same wall
    swaps = []
    for _n, lay in rooms:
        soap, gfci = lay.item("soap"), lay.item("gfci")
        if soap.wall == gfci.wall:
            d = 1 if gfci.along > soap.along else -1
            r = AR.move(lay, "soap", d * dict(AR.ROUND)[soap.wall], trier(lay.cfg, lay, "soap"))
            if r.ok and "gfci" in AR.moved(lay, r.lay, "soap"):
                swaps.append((lay, soap, gfci, d, r))
    check(swaps, "moving: there is a room where the soap passes the receptacle")
    lay, soap, gfci, d, r = swaps[0]
    check(soap.wall == gfci.wall and r.ok and r.wall == soap.wall and "gfci" in AR.moved(lay, r.lay, "soap") and
          (r.lay.item("gfci").along - r.along) * d < 0, "moving: the soap changes places with the receptacle beside it")
    r = AR.to_wall(lay, "soap", "front", trier(lay.cfg, lay, "soap"))
    check(not r.ok and "lavatory" in r.why, "moving: the soap is not let onto a wall away from the lavatory: " + r.why)
    r = AR.to_wall(lay, "towel", "right", trier(lay.cfg, lay, "towel"))
    check(r.ok and r.wall == "right", "moving: the towel dispenser goes onto a wall you pick")
    r = AR.nudge(lay, "towel", 1.0, trier(lay.cfg, lay, "towel"))
    check(r.ok and near(r.along, lay.item("towel").along + 1.0), "moving: a nudge is 1 in")

    # no place in the smallest room: the smallest larger one
    small = rooms[0][1]
    r = AR.move(small, "lav", 1, trier(small.cfg, small, "lav"))
    c = copy.copy(small.cfg)
    c.pins = dict((k, dict(wall=small.item(k).wall, along=small.item(k).along, w=small.item(k).width, d=small.item(k).proj,
                           z0=small.item(k).z0, z1=small.item(k).z1, soft=True)) for k in AR.holds(small, "lav") + ["lav"])
    got = AR.larger(small, "lav", 1, lambda W, D: L.evaluate(c, W, D, small.tpl), lambda g: trier(small.cfg, g, "lav"))
    check(not r.ok and got is not None and got[1].ok and got[0].area_sf > small.area_sf and got[1].lay.passed,
          "moving: no place in the smallest room, so it grows to the smallest that has one" +
          ("" if got is None else " {0:g} x {1:g}".format(got[0].W, got[0].D)))

    # the order WC, lavatory, urinal, changing station: each finds a place both ways, the ones after it making room
    n, stuck, wc = 0, [], []
    for who in (dict(), dict(room_type="men", urinal=C.URINALS[0])):
        for acc in (("mirror", "soap", "towel", "hook", "switch", "gfci", "sign"), kit, kit + ("baby",)):
            for along, deep in ((92, 84), (90, 90), (96, 96), (108, 96), (120, 108), (144, 120)):
                for side in ("left", "right") if along > 90 or "baby" not in acc else ():
                    if (along, deep) == (92, 84) and "baby" in acc:
                        continue                                # full: everything has its one place
                    cfg, sp = in_room(along, deep, side, acc, **who)
                    lay = L.room_layouts(cfg, sp, None)[0]
                    for key in AR.ORDER[1:]:
                        if lay.item(key) is None:
                            continue
                        for way in (1, -1):
                            n += 1
                            r = AR.move(lay, key, way, trier(lay.cfg, lay, key), settle=True)
                            if not r.ok:
                                stuck.append((key, along, deep, side, len(acc), r.why))
                            elif any(abs(r.lay.item(k).along - lay.item(k).along) > 0.01 for k in ("wc", "grab_side", "grab_rear", "tp")):
                                wc.append((key, along, deep, side))
    for along in range(94, 143, 16):                            # nowhere else: along its own wall, as far as it goes
        for deep in (86, 110, 126):
            for side in ("left", "right"):
                cfg, sp = in_room(along, deep, side, ("mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "baby"),
                                  room_type="men", urinal=C.URINALS[0])
                lay = L.room_layouts(cfg, sp, None)[0]
                for way in (1, -1) if lay.item("baby") is not None else ():
                    n += 1
                    r = AR.move(lay, "baby", way, trier(lay.cfg, lay, "baby"), settle=True)
                    if not r.ok:
                        stuck.append(("baby", along, deep, side, r.why))
                    elif len(r.lay.failures) > len(lay.failures):
                        check(AR.small_price(lay, r.lay, "baby"), "moving: the changing station costs a small check only")
    check(n > 200 and not stuck, "moving: {0} of {1} fixture moves in rooms 92 x 84 and up find a place {2}".format(
        n - len(stuck), n, stuck[:3]))
    check(not wc, "moving: the WC with its bars and paper never gives way {0}".format(wc[:3]))
    e = [l.item("emergency") for _n, l in rooms if l.item("emergency") is not None]
    check(e and all(AR.SERVES["emergency"] == "door" for _ in e), "moving: the emergency light stays with the door")


def test_wc_corners():
    """The WC's eight places (each corner, on either wall): the steps ask for each, and the layout has it there."""
    from adarestroom import arrange as AR
    check(len(set(AR.WC_SPOTS)) == 8 and len(set(frozenset(s) for s in AR.WC_SPOTS)) == 4, "WC: four corners, twice each")
    check(AR.wc_walk(("back", "left"), 1)[0] == ("back", "right") and AR.wc_walk(("back", "left"), -1)[0] == ("left", "back"),
          "WC: the next corner along its wall, or round the corner")
    there = []
    for spot in AR.WC_SPOTS:
        cfg = L.Config()
        allow = L.step_templates(cfg, {"wc_at": spot})
        cfg.only = frozenset(allow)
        lay = L.optimize(cfg)[0]
        hand = allow[(lay.tpl[0], lay.tpl[1], None)][0]
        vm = L.view_map(cfg, lay.door_pos, hand)[0]
        cl = lay.item("wc").along
        there.append((vm["back"], vm["left"]) == spot and lay.passed and 16.0 <= cl <= 18.0)
    check(all(there), "WC: a passing room for each of them, 16-18 in off the side wall {0}".format(there))


def test_wc_turns_in_place():
    """A placed restroom whose WC goes to another corner: the same room, its door and what stands in it unmoved, only the
    frame it is built in turns."""
    from adarestroom import arrange as AR
    n, odd = 0, []
    for tpl in (("back", "front_lo", "in", None), ("right", "right_hi", "in", None)):
        for hand in ("left", "right"):
            lay = L.evaluate(L.Config(), 112.0, 100.0, tpl)
            box = (u"Column", (100.0, 2.0, 108.0, 10.0, 0.0, 96.0), 7)
            sp = L.standing_space(lay, hand, (box,))
            cfg0 = L.Config(door_leaf=36.0, swing="in", door_at=sp["door"]["off"])
            for spot in AR.WC_SPOTS:
                allow = L.step_templates(cfg0, {"wc_at": spot})
                for new in L.room_layouts(L._relaxed(cfg0, only=frozenset(allow)), sp, allow)[:3]:
                    n += 1
                    g = L.turned(lay, hand, new, new.cfg.hand)
                    pts = [(lay.door[k], new.door[k]) for k in ("hinge_a", "latch_a")]
                    off = max(abs(p - q) for a, b in pts for p, q in zip(
                        L.wall_point(lay.door["wall"], a, 0.0, lay.W, lay.D), g(*L.wall_point(new.door["wall"], b, 0.0, new.W, new.D))))
                    col = L.box_map(g, new.cfg.obstacles[0][1])
                    if off > 0.05 or max(abs(a - b) for a, b in zip(col, box[1])) > 0.05 or \
                            sorted((new.W, new.D)) != sorted((lay.W, lay.D)):
                        odd.append((tpl, hand, spot, off, col))
    check(n > 30 and not odd, "placed: the WC turns to another corner, the room stays ({0} layouts) {1}".format(n, odd[:2]))


def in_room(along, deep, side, acc=("mirror", "soap", "towel", "hook", "switch", "gfci", "sign"), **kw):
    """(cfg, space) of a room with its door 14 in off the left or right corner, in the middle, or without one."""
    d = None
    if side is not None:
        h = {"left": 14.0, "right": along - 14.0, "mid": (along - 36.0) / 2.0}[side]
        d = dict(hinge=h, left=side != "right", leaf=36.0, swing="in", off=h if side != "right" else along - h)
        kw.update(door_leaf=36.0, swing="in", door_at=d["off"])
    return L.Config(acc=acc, **kw), dict(along=float(along), deep=float(deep), obstacles=(), door=d, wc=None)


def test_wall_moves():
    """A room that fails: the least wall move that makes it pass, an inch less fails, and nothing beyond a limit."""
    def passes(cfg, sp, moves):
        s2 = L.moved_space(sp, moves)
        c = L._relaxed(cfg, hinge_off=s2["door"]["off"]) if s2["door"] else cfg
        return L.room_layouts(c, s2, None)[0].passed
    n, odd = 0, []
    for who in ({}, dict(room_type="men", urinal=C.URINALS[0])):
        for along, deep in ((88, 76), (64, 64), (72, 96), (110, 64)):
            for side in ("left", "right", "mid", None):
                cfg, sp = in_room(along, deep, side, **who)
                if L.room_passes(cfg, sp, None):
                    continue
                got = L.least_moves(cfg, sp, None)
                n += 1
                if not got:
                    odd.append((along, deep, side, "no offer"))
                for m in got:
                    if not passes(cfg, sp, m):
                        odd.append((along, deep, side, m, "fails"))
                    for k in m:
                        if passes(cfg, sp, dict(m, **{k: m[k] - 1})):
                            odd.append((along, deep, side, m, "an inch less of " + k + " passes"))
    check(n > 20 and not odd, "wall moves: {0} failing rooms get the least move that passes {1}".format(n, odd[:3]))
    cfg, sp = in_room(88, 76, "left")
    got = L.least_moves(cfg, sp, None, {"back": 5.0, "right": 0.0, "left": None})
    check([list(m) for m in got] == [["left"]], "wall moves: a wall that cannot go, or not far enough, is not offered {0}".format(got))
    check(L.least_moves(cfg, sp, None, {"back": 0.0, "right": 0.0, "left": 0.0}) == [], "wall moves: all fixed, no offer")
    got = L.least_moves(cfg, sp, None, {"back": 0.0, "right": 0.0, "left": 0.0, "front": 40.0})
    check([list(m) for m in got] == [["front"]], "wall moves: the corridor wall can go when it may, its door with it")
    tight = L._relaxed(cfg, corridor_w=60.0, swing="in")
    far = L.least_moves(tight, sp, None, {"back": 0.0, "right": 0.0, "left": 0.0, "front": 40.0})
    check(far == got and L.least_moves(L._relaxed(cfg, corridor_w=44.0, swing="in"), sp, None,
                                       {"back": 0.0, "right": 0.0, "left": 0.0, "front": 40.0}) == [],
          "wall moves: the corridor wall only goes as far as the corridor stays wide enough {0}".format(far))
    sp = dict(sp, obstacles=((u"Column", (70.0, 60.0, 80.0, 76.0, 0.0, 96.0), 1),), wc=(u"WC", (8.0, 48.0, 28.0, 76.0, 0.0, 30.0), 2))
    s2 = L.moved_space(sp, {"left": 10, "front": 6, "back": 3, "right": 2})
    check((s2["along"], s2["deep"]) == (100.0, 85.0) and s2["obstacles"][0][1][:4] == (80.0, 66.0, 90.0, 82.0) and
          s2["wc"][1][:2] == (18.0, 54.0) and s2["door"]["hinge"] == 24.0 and s2["door"]["off"] == 24.0,
          "wall moves: what stands in the room and its door stay where they are")


def test_layout_standard():
    """docs/LAYOUT_STANDARD.md, "Testing it": a grid of rooms, each arranged or given an offer that passes."""
    import time
    clock = getattr(time, "process_time", time.time)            # not the time other programs take
    men = dict(room_type="men", urinal=C.URINALS[0])
    for who, kw in (("unisex", {}), ("men", men)):
        worst, none, odd, offers, bad = 0.0, [], [], 0, []
        for side in (None, "left", "right", "mid"):
            good = {}
            for along in range(64, 137, 12):
                for deep in range(64, 137, 12):
                    cfg, sp = in_room(along, deep, side, **kw)
                    t0 = clock()
                    lays = L.room_layouts(cfg, sp, None)
                    worst = max(worst, clock() - t0)
                    if not lays:
                        none.append((side, along, deep))
                        continue
                    good[along, deep] = lays[0].passed
                    if lays[0].passed or (along + deep - 128) % 24:
                        continue
                    got = L.least_moves(cfg, sp, None)
                    offers += 1
                    if not got:
                        bad.append((side, along, deep))
                    for m in got[:1]:
                        s2 = L.moved_space(sp, m)
                        c2 = L._relaxed(cfg, hinge_off=s2["door"]["off"]) if s2["door"] else cfg
                        if not L.room_layouts(c2, s2, None)[0].passed:
                            bad.append((side, along, deep, m))
            for (a, d), ok in good.items():
                # the door's corner is the same, so a larger room holds everything the smaller one does
                if not ok and side in (None, "left", "right") and any(g and x <= a and y <= d for (x, y), g in good.items()):
                    odd.append((side, a, d))
        check(not none, "standard, {0}: every room has an arrangement {1}".format(who, none[:3]))
        check(not odd, "standard, {0}: a room never fails when a smaller one inside it passes {1}".format(who, odd[:4]))
        check(offers > 5 and not bad, "standard, {0}: {1} failing rooms get an offer that passes {2}".format(who, offers, bad[:3]))
        check(worst < 1.0, "standard, {0}: the slowest room takes {1:.2f} s".format(who, worst))
    cfg, sp = in_room(100, 100, None, **men)          # no door: both mirror images come from one layout
    lays = L.room_layouts(cfg, sp, None)
    own = [L.evaluate(x.cfg, x.W, x.D, x.tpl) for x in lays]
    at = lambda x: ([(i.key, i.wall, i.along, i.u, i.v) for i in x.items], [(c.ok, c.ref, c.text) for c in x.checks], x.turning)
    check(len(lays) == 192 and [at(x) for x in lays] == [at(x) for x in own] and
          sorted(x.cfg.hand for x in lays) == ["left"] * 96 + ["right"] * 96 and
          len(set(id(i) for x in lays for i in x.items)) == sum(len(x.items) for x in lays),
          "standard: each mirror image is what it would be laid out on its own, with its own items")
    col = ((u"Column", (0.0, 110.0, 12.0, 120.0, 0.0, 96.0), 5),)
    cfg, sp = in_room(120, 120, "left")
    wc = (u"WC", (92.0, 92.0, 112.0, 120.0, 0.0, 30.0), 9)
    lays = L.room_layouts(cfg, dict(sp, obstacles=col, wc=wc), None)
    where = set()
    for l in lays:
        f, it = L.view(l, l.cfg.hand)[0], l.item("wc")
        where.add(tuple(round(x) for x in f(*L.wall_point(it.wall, it.along, 0.0, l.W, l.D))))
    check(lays and where == set([(102, 120)]), "standard: a WC that stands never moves {0}".format(where))


def test_mid_wall_door():
    """A door in mid-wall: every corner is tried, on both walls; what does not pass has a fixture's or the door's reason."""
    from adarestroom import arrange as AR
    tried, passed, why = [], 0, set()
    for along, deep in ((120, 120), (144, 120)):
        cfg, sp = in_room(along, deep, "mid")
        for spot in AR.WC_SPOTS:
            al = L.step_templates(cfg, {"wc_at": spot})
            lays = L.room_layouts(L._relaxed(cfg, only=frozenset(al)), sp, al)
            tried.append(bool(lays))
            passed += bool(lays and lays[0].passed)
            if lays and not lays[0].passed:
                why |= set(c.zone or "" for c in lays[0].failures)
    check(all(tried), "mid-wall door: all eight places tried")
    check(passed >= 12, "mid-wall door: {0} of 16 pass {1}".format(passed, why))


def test_accessories_give_way():
    """No corner is refused to the WC because of an accessory: it goes elsewhere; only a fixture, a clearance or the door
    rules a corner out."""
    from adarestroom import arrange as AR
    n, odd = 0, []
    for acc in (("mirror", "soap", "towel", "hook", "switch", "gfci", "sign", "napkin"),
                ("hook", "strobe", "dryer", "mirror", "towel", "napkin", "sign", "soap", "switch", "gfci", "seat_cover")):
        for along, deep in ((76, 100), (76, 124), (88, 88), (88, 112), (100, 100), (124, 88)):
            for side in ("left", "mid", None):
                cfg, sp = in_room(along, deep, side, acc=acc)
                for spot in AR.WC_SPOTS:
                    al = L.step_templates(cfg, {"wc_at": spot})
                    c1 = L._relaxed(cfg, only=frozenset(al))
                    if L.room_passes(L._relaxed(c1, acc={"mirror"}), sp, al):
                        n += 1
                        if not L.room_passes(c1, sp, al):
                            odd.append((len(acc), along, deep, side, spot))
    check(n > 60 and not odd, "accessories give way to the WC in {0} corners {1}".format(n, odd[:4]))


def test_settings():
    """The settings column (settings.SPEC, built with odishared.ui.form) keeps the saved settings' contract: every key
    createtab saves and loads (COMBO_KEYS, TEXT_KEYS, CHECK_KEYS, the radio groups load_store sets) is one control of
    the right kind, so a restroom placed before reads back the same."""
    from adarestroom import settings as SET
    src = io.open(os.path.join(LIB_DIR, "adarestroom", "createtab.py"), encoding="utf-8").read()
    tree = ast.parse(src)
    consts = {}
    for node in tree.body:
        if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            try:
                consts[node.targets[0].id] = ast.literal_eval(node.value)
            except Exception:
                pass
    kinds = SET.names()
    xaml = io.open(os.path.join(LIB_DIR, "adarestroom", "app.xaml"), encoding="utf-8").read()
    hidden = set(re.findall(r'x:Name="(\w+)"', xaml))
    for key in consts["STORE_KEYS"]:
        check(kinds.get(key) == "combo", "saved setting {0} ({1}) is a combo row".format(key, consts["STORE_KEYS"][key]))
    for key in consts["TEXT_KEYS"]:
        check(kinds.get(key) == "text", "saved setting {0} is a text row".format(key))
    for key in consts["CHECK_KEYS"]:
        check(kinds.get(key) == "check" or key in hidden, "saved setting {0} is a check row (or kept in app.xaml)".format(key))
    for key in consts["LENGTH_KEYS"]:
        check(kinds.get(key) == "text", "length {0} is a text row".format(key))
    for group in (("rbUnisex", "rbMen", "rbWomen"), ("rbSwingAuto", "rbSwingIn", "rbSwingOut"),
                  ("rbPlaceRoom", "rbPlaceWall")):
        check(all(kinds.get(n) == "radio" for n in group), "radio group " + u", ".join(group))
    defaults = [r for r in SET.rows() if r[0] == "radio"]
    check(all(sum(1 for x in r[2] if x[2]) == 1 for r in defaults), "each radio group starts with one choice")
    rows = SET.rows()
    seen = [r[1] for r in rows if r[0] in ("combo", "text", "check", "info", "panel", "group")]
    check(len(seen) == len(set(seen)), "every row of the settings list has its own name")
    for r in rows:
        if r[0] == "text" and r[1] in consts["LENGTH_KEYS"] and r[3]:
            from adarestroom import catalog as C
            check(C.parse_ft_in(r[3]) is not None, "default {0} of {1} reads as a length".format(r[3], r[1]))
    for key in ("cbWC", "cbWcCl", "cbLav", "cbUrinal", "cbDoorLeaf"):
        r = [x for x in rows if x[0] == "combo" and x[1] == key][0]
        check(bool(r[3]) and "ADA" in r[3], "{0} names its ADA section in the tooltip".format(key))
    check("build_settings(app, app.pnlForm)" in src and "UF.Form(" in src, "createtab builds the column with ui.form")
    check(u"Edit restroom" not in src, "the tab stays Create while editing")
    pre = io.open(os.path.join(LIB_DIR, "adarestroom", "prepare.py"), encoding="utf-8").read()
    px = io.open(os.path.join(LIB_DIR, "adarestroom", "prepare.xaml"), encoding="utf-8").read()
    check("UT.apply(self)" in pre and "Window.Resources" not in px and "StaticResource" not in px
          and not re.search(r'"#[0-9A-Fa-f]{6}', px), "Prepare Family uses the kit theme (UI standard section 9)")
    check(px.index('x:Name="btnCancel"') < px.index('x:Name="btnPrepare"') and "txtStatus" in px,
          "Prepare Family: Primary button last, a status line")
    check("TaskDialog" not in pre and pre.count("forms.alert(") == 5,
          "Prepare Family: results in the window; dialogs only for errors that stop it and the swap choice")



def test_supply():
    """The domestic water network (supplymath): mains sized for what they carry, a branch to every connection,
    every joint where its pieces meet."""
    from adarestroom import supplymath as S
    from adarestroom import catalog as C
    from adarestroom import plumbing as P
    from adarestroom import pipegraph as G
    fixtures = [S.Fixture("wc", {"cw": ((10, 2, 20), (10, -4))}, 5, 0, {"cw": 0.5}),
                S.Fixture("lav", {"cw": ((48, 2, 21), (48, -4)), "hw": ((42, 2, 21), (42, -4))},
                          2, 1.5, {"cw": 0.5, "hw": 0.5})]
    original = S.plan(fixtures, -4, 96, 0, 96)
    shifted = S.plan(fixtures, -4, 96, 0, 96, main_z_offset=-3.0)
    cw_z = 96.0 + 12.0 + S.MAIN_ABOVE["cw"]
    obstacle = ((-4, -1, cw_z), (-4, 4, cw_z))
    def nearest(plan):
        return min(G.segment_distance(a, b, obstacle[0], obstacle[1]) for _k, a, b, _d, _role in plan.runs)
    check(nearest(original) < 1e-6 and nearest(shifted) >= 1.125 and not S.clearance_errors(shifted),
          "lowering both water mains clears a crossing pipe without creating planned internal clashes")
    check(original.ends == shifted.ends and
          all(abs(original.feed[k][2] - shifted.feed[k][2] - 3.0) < 1e-6 for k in original.feed),
          "main elevation adjustment preserves fixture endpoints and feed-side selection")
    short = ((0, 0, 0), (1.9, 0, 0))
    near_parallel = ((0, 0, 0), (10, 0.3, 0))
    elbow = ((0, 0, 0), (0, 10, 0))
    at = [(0, 0, 0)]
    check(not G.joint_clearance_ok(short, near_parallel, at, at, 1.0),
          "a short connected pipe does not exempt a nearby long parallel run")
    check(G.joint_clearance_ok(short, elbow, at, at, 1.0),
          "a short pipe connected at an elbow is allowed")
    check(not G.joint_clearance_ok(short, ((0, 0, 0), (10, 0, 0)), at, at, 1.0),
          "connected pipes with overlapping centerlines are rejected")
    check(S.feed_side("lo", 0.0, (1.0, 0.0), (0.0, 1.0)) == "hi" and
          S.feed_side("hi", 180.0, (1.0, 0.0), (0.0, 1.0)) == "lo" and
          S.feed_side("hi", None, (1.0, 0.0), (0.0, 1.0)) == "hi",
          "water feed uses the waste compass end, falling back to the selected outlet")
    clearance = S.Plan()
    clearance.run("cw", (0, 0, 0), (10, 0, 0), 0.5, "sup_main")
    clearance.run("hw", (0, 0, 3.624), (10, 0, 3.624), 0.5, "sup_main")
    check(bool(S.clearance_errors(clearance)), "water clearance rejects overlapping 1.5-inch insulation")
    clearance.runs[1] = ("hw", (0, 0, 3.625), (10, 0, 3.625), 0.5, "sup_main")
    check(not S.clearance_errors(clearance), "water clearance accepts touching 1.5-inch insulation")
    clearance.runs[1] = ("hw", (0, 0, 3.75), (10, 0, 3.75), 0.75, "sup_main")
    check(not S.clearance_errors(clearance), "water clearance accounts for unequal pipe diameters")
    clearance.runs[1] = ("hw", (0, 0, 3.749), (10, 0, 3.749), 0.75, "sup_main")
    check(bool(S.clearance_errors(clearance)), "unequal insulated pipe diameters cannot overlap")
    clearance.runs[1] = ("hw", (5.0, -5.0, 0.0), (5.0, 5.0, 0.0), 0.5, "sup_main")
    check(bool(S.clearance_errors(clearance)), "water clearance detects crossing services")
    clearance.runs[1] = ("cw", (10, 0, 0), (10, 5, 0), 0.5, "sup_main")
    clearance.joint("elbow", "cw", (10, 0, 0), "sup_main", (0, 1))
    check(not S.clearance_errors(clearance), "water clearance permits a planned elbow")
    clearance.runs[1] = ("cw", (10, 0, 0), (5, 0, 0), 0.5, "sup_main")
    check(bool(S.clearance_errors(clearance)), "water clearance rejects overlapping joined runs")
    clearance.runs[1] = ("cw", (5, -5, 0), (5, 5, 0), 0.5, "sup_main")
    check(bool(S.clearance_errors(clearance)), "an invalid joint does not exempt crossing pipes")
    empty = S.Plan()
    check(bool(S.build_errors(empty, [], [])), "water build rejects an empty plan")
    empty.run("cw", (0, 0, 0), (1, 0, 0), 0.5, "sup_main")
    check(bool(S.build_errors(empty, [], [])), "water build rejects a plan that created no elements")
    check(not S.build_errors(empty, [], [1]), "water build accepts a plan without reported failures")
    empty.problems.append("unplanned branch")
    check("unplanned branch" in S.build_errors(empty, ["failed fitting"], [1]) and
          "failed fitting" in S.build_errors(empty, ["failed fitting"], [1]),
          "water build rejects both plan problems and connection failures")
    oversized = S.Fixture("large", {"cw": ((0, 0, 0), (0, 0))}, 61.0, 0.0, {"cw": 0.5})
    try:
        S.size_main("cw", [oversized])
    except ValueError as ex:
        check("WSFU table" in str(ex), "water build refuses demand beyond the table")
    else:
        check(False, "water build refuses demand beyond the table")
    oversized = S.Fixture("large", {"cw": ((0, 0, 0), (0, 0))}, 1.0, 0.0, {"cw": 4.0})
    try:
        S.size_main("cw", [oversized])
    except ValueError as ex:
        check("sizing range" in str(ex), "water build refuses a branch larger than the sizing range")
    else:
        check(False, "water build refuses a branch larger than the sizing range")
    wc, lav, ur = C.WATER_CLOSETS[0], C.LAVATORIES[0], C.URINALS[0]

    def fx(key, spec, a):
        con = {"cw": ((a + 4, 2.0, 20.0), (a + 4, -4.0))}
        if spec.hw:
            con["hw"] = ((a - 4, 2.0, 20.0), (a - 4, -4.0))
        return S.Fixture(key, con, spec.wsfu * 0.5, spec.wsfu_h * 0.5, {"cw": spec.cw, "hw": spec.hw})
    row = [fx("wc1", wc, 12.0), fx("lav1", lav, 48.0), fx("ur1", ur, 84.0), fx("wc2", wc, 120.0), fx("lav2", lav, 156.0)]
    pl = S.plan(row, -4.0, 96.0, 0.0, 170.0)
    mains = [r for r in pl.runs if r[0] == "cw" and r[4] == "sup_main"]
    check(len(mains) == 5, "one piece of CW main per branch")
    check(all(x[3] >= y[3] for x, y in zip(mains, mains[1:])), "CW main never grows downstream")
    first = S.size_main("cw", row)
    check(mains[0][3] == first[0] and first[0] >= 1.0, "CW main at the feed sized for every fixture: "
          "{0}".format(P.fmt_pipe(first[0])))
    check(mains[-1][3] >= wc.cw or mains[-1][3] >= lav.cw, "last piece of main at least its branch")
    check(P.aquapex_velocity(first[1], first[0]) <= P.MAX_VEL_COLD + 1e-6, "CW velocity within 8 fps")
    hw = [r for r in pl.runs if r[0] == "hw" and r[4] == "sup_main"]
    check(len(hw) == 2 and all(r[3] >= 0.5 for r in hw), "HW main to the two lavatories only")
    ends = [e for e in pl.ends]
    check(len(ends) == 7, "a branch end at each of the 7 water connections ({0})".format(len(ends)))
    def meets(p, i, at):
        return any(max(abs(x - y) for x, y in zip(q, at)) < 0.05 for q in p.runs[i][1:3])
    for kind, key, at, role, idx in pl.joints:
        check(len(idx) == (3 if kind == "tee" else 2) and None not in idx and all(meets(pl, i, at) for i in idx),
              "{0} {1} at {2} joins its pieces {3}".format(key, kind, at, idx))
    tees = [j for j in pl.joints if j[0] == "tee" and j[3] == "sup_main"]
    check(all(pl.runs[j[4][0]][4] == pl.runs[j[4][1]][4] == "sup_main" for j in tees), "main tees: main in, main out")
    # back-to-back lavatories of mirrored rooms on one riser
    def b2b(key, a, side):
        return S.Fixture(key, {"cw": ((a + side * 2.0, 20.0, 21.0), (a, 20.0)), "hw": ((a + side * 2.0, 26.0, 21.0), (a, 26.0))},
                         lav.wsfu, lav.wsfu_h, {"cw": lav.cw, "hw": lav.hw})
    bb = S.plan([b2b("lav1", 80.0, -1.0), b2b("lav2", 80.0, 1.0)], -4.0, 96.0, 0.0, 160.0)
    check(not bb.problems and len(bb.ends) == 4, "back-to-back fixtures share one riser {0}".format(bb.problems))
    low = [j for j in bb.joints if j[0] == "tee" and j[3] == "sup_branch"]
    check(len(low) == 2 and all(meets(bb, i, j[2]) for j in low for i in j[4]) and
          all(bb.runs[j[4][0]][1] == bb.runs[j[4][1]][1] for j in low),
          "a tee at the foot of each shared riser, the two stubs as its run")
    # mirrored rooms: the two lavatories' risers in one wall at the same point along the main, one behind the other
    def one(key, p):
        return S.Fixture(key, {"cw": ((84.0, p, 21.0), (82.0, p))}, lav.wsfu, lav.wsfu_h, {"cw": lav.cw})
    ch = S.plan([one("a", 20.0), one("b", 28.0)], -4.0, 96.0, 0.0, 160.0)
    jt = [j for j in ch.joints if j[0] == "tee"]
    check(not ch.problems and len(jt) == 1 and all(meets(ch, i, jt[0][2]) for i in jt[0][4]),
          "two risers off one tap: the jog tees into the nearer and goes on to the farther")
    zc = set(r[1][2] for r in mains)
    zh = set(r[1][2] for r in hw)
    check(len(zc) == 1 and len(zh) == 1 and min(zh) - max(zc) >= 3.0, "HW main passes 3\" over the CW main")
    check(abs(pl.feed["cw"][0] - (-12.0)) < 1e-6, "the mains are open past the row's feed end")
    hi = S.plan(row, -4.0, 96.0, 0.0, 170.0, feed="hi")
    check(hi.feed["cw"][0] > 170.0, "feed at the other end when the outlet is there")
    close = S.plan([fx("a", wc, 10.0), fx("b", lav, 14.0)], -4.0, 96.0, 0.0, 40.0)
    tees = [r[1][0] for r in close.runs if r[0] == "cw" and r[4] == "sup_main"]
    check(not close.problems and all(y - x >= S.MIN_GAP - 1e-6 for x, y in zip(tees, tees[1:])),
          "branches too close along the main: the tee moves on {0:g}\" and the branch runs back".format(S.MIN_GAP))
    for kind, key, at, role, idx in close.joints:
        check(None not in idx and all(meets(close, i, at) for i in idx), "moved branch: {0} at {1} joins".format(kind, at))



def test_fixture_count():
    """IPC Table 2902.1 counts from occupancy and occupant load."""
    from adarestroom import fixturecount as FC
    r = FC.count("b", 100)
    check((r["men"].wc + r["men"].urinals, r["women"].wc, r["men"].lav, r["women"].lav) == (2, 2, 2, 2),
          "B, 100 occupants: 2 WC and 2 lavatories each (1 per 25 for the first 50; 1 per 40 for the first 80)")
    r = FC.count("b", 300)
    check(r["women"].wc == 2 + 2 and r["women"].lav == 2 + 1, "B, 150 a sex: 1 per 50 past 50, 1 per 80 past 80")
    check(r["men"].urinals == 2 and r["men"].wc == 2, "B: urinals for half the men's WCs (IPC 419.2)")
    r = FC.count("a2r", 150)
    check(r["men"].wc + r["men"].urinals == 1 and r["women"].lav == 1, "restaurant, 150: 1 WC, 1 lav each")
    r = FC.count("a1", 1000)
    check(r["women"].wc == 8 and r["men"].wc + r["men"].urinals == 4 and r["men"].urinals == 2,
          "theater, 1000: 1 per 65 women, 1 per 125 men, 67 % urinals keeps a WC")
    check(r["men"].ambulatory == 0 and r["women"].ambulatory == 1, "6 or more WCs and urinals: an ambulatory stall")
    check(FC.count("b", 20)["single"] and not FC.count("b", 30)["single"], "B: single-user room up to 25")
    check(FC.count("m", 100)["single"] and not FC.count("m", 101)["single"], "M: single-user room up to 100")
    check(FC.count("a2r", 15)["single"] and not FC.count("a2r", 16)["single"], "others: single-user room up to 15")
    check(not FC.needs_multi(FC.count("b", 20)) and FC.needs_multi(FC.count("b", 100)),
          "multi-stall rooms needed once a sex needs more than one WC")
    check(FC.count("e", 0)["men"].wc == 0, "nobody: no fixtures")
    check(FC.count("m", 40, men_share=0.5)["men"].occupants == 20, "occupants split evenly (IPC 2902.1.1)")



def test_multiedit():
    """Arranging a multi-stall room by hand (multiedit.py): an edit changes only what it is about, the checks see
    what is in the way, and the fixes clear it with the smallest move without re-planning the room."""
    from adarestroom import multistall as M, multiedit as E
    st = M.start_state(M.Counts(3, 2, 2), sex="men")
    lay0 = M.realize(st)
    check(lay0.passed, "start arrangement passes")
    st2 = E.move(st, "lav1", 24.0)
    check(E.position(st2, "lav1") == E.position(st, "lav1") + 24.0 and E.position(st2, "lav2") == E.position(st, "lav2")
          and st2["stalls"] == st["stalls"], "a move changes only what was moved")
    check(st["lavs"][0]["along"] == lay0.lavs[0]["along"], "an edit does not change the state it was given")
    lay2 = M.realize(st2)
    check(any(c.ref == "Overlap" and "lav1" in c.keys for c in lay2.failures), "two lavatories on one spot: overlap")
    fs = E.fixes(st2, moved="lav1")
    check(bool(fs) and fs[0].key == "lav2", "the first fix moves the other lavatory, not the one you moved {0}".format(fs))
    check(M.realize(fs[0].state).passed and E.position(fs[0].state, "lav1") == E.position(st2, "lav1"),
          "the fix clears it and keeps where you put yours")
    st3 = E.move(st, "urinal1", -6.0)
    check(any(c.ref == "IPC 405.3.1" for c in M.realize(st3).failures), "a urinal 9\" from a partition fails IPC 405.3.1")
    f3 = E.fixes(st3, moved="urinal1")
    check(any(M.realize(f.state).passed for f in f3), "a fix puts it back 15\" clear {0}".format(f3))
    st4 = E.to_wall(st, "door", "right")
    l4 = M.realize(st4)
    check(l4.door["wall"] == "right" and l4.passed, "the entry door to the right wall, where nothing is in its way "
                                                     "{0}".format([c.text for c in l4.failures]))
    st5, k = E.add(st, "lav")
    check(k == "lav3" and M.realize(st5).passed, "a lavatory added where it is clear")
    st6 = E.remove(st, "stall2")
    check(len(st6["stalls"]) == 2 and any(c.ref == "IBC 2902.1" for c in M.realize(st6).failures),
          "a stall taken out: fewer fixtures than the count asks fails")
    check(E.remove(st, "stall1") == st and not E.can_remove(st, "stall1_wc"), "the accessible stall stays")
    st7, done = E.make_room(st2, "lav1")
    check(M.realize(st7).passed and len(done) == 1, "make room: one move clears it {0}".format(done))
    # add: only where nothing new fails, else no room (and nothing changes)
    full = M.start_state(M.Counts(2, 1, 2), sex="men")
    r, k, why = E.place_new(full, "urinal")
    check(k is None and why and r == full, "add: no room for a second urinal in the tight room (%r)" % (why,))
    r, k, why = E.place_new(E.resize(full, full["W"] + 30.0, full["D"]), "urinal")
    check(k is not None and not [c for c in M.realize(r).failures if c.ref != "IBC 2902.1"],
          "add: a second urinal 30\" on, 15\" from the wall, where it just fits")
    r, k, why = E.place_new(full, "lav")
    check(k is not None and not M.realize(r).failures, "add: a lavatory where it passes")

    # read back: the arrangement as it stands in the model
    lay0 = M.realize(st)
    at = dict((x["key"] + "_wc", (x["wc_u"], 20.0)) for x in lay0.stalls)
    at.update((x["key"], (x["u"], 10.0)) for x in st["urinals"][1:])          # urinal1 deleted
    lv = st["lavs"][0]
    for x in st["lavs"]:
        u = x["along"] + (10.0 if x is lv else 0.0)
        at[x["key"]] = (u, st["D"] - 10.0) if x["wall"] == "front" else (u, 10.0)
    st9, ch = E.measured_state(st, at, dict(st["door"]))
    check([x["key"] for x in st9["urinals"]] == [x["key"] for x in st["urinals"][1:]] and
          abs(st9["lavs"][0]["along"] - lv["along"] - 10.0) < 1e-6 and len(ch) == 2 and
          all(abs(a_["u0"] - b_["u0"]) < 1e-6 for a_, b_ in zip(st9["stalls"], st["stalls"])),
          "read back: a lav moved 10\" and a deleted urinal, nothing else (%r)" % (ch,))
    st10, ch = E.measured_state(st, at, None)
    check(st10["door"] is None and any(k == "door" for k, _w in ch), "read back: the entry door deleted")
    from adarestroom import multiview as MV
    sc = MV.Scene(M.realize(E.to_wall(st, "door", "right")))
    check(sc.door["wall"] == "right" and abs(sc.door["hinge"][0] - st["W"]) < 1e-6,
          "the plan draws the entry door on its wall")
    keys = set(i.key for i in sc.insts)
    check({"stall1_wc", "urinal1", "lav1"} <= keys and all(i.body is not None for i in sc.insts),
          "the plan has every item with its outline")
    st8 = E.move(st, "stall1", 40.0)
    l8 = M.realize(st8)
    check(any("corner" in c.text for c in l8.failures), "the accessible stall out of the corner fails ADA 604.8.1.1")


def test_urinal_riser_over_main():
    """A wall-hung urinal 3.5\" in front of the main: its riser moves along the wall, still over the main, so the
    riser stands plumb from the main to its tee (a deeper riser leaned and the tee could not be made)."""
    from adarestroom import dwvmath as D

    def fx(key, wc, drain, out, kind, stack, side=False, dfu=4, vent=2.0, rim=17.0):
        return dict(key=key, wc=wc, drain=drain, out=out, dfu=dfu, side=side, vent=vent, rim=rim, kind=kind,
                    stack=stack, room=1)
    fixtures = [fx("wc1", True, 3.0, (18.0, 13.0, -0.5), "floor", (18.0, -2.5)),
                fx("wc2", True, 3.0, (79.0, 13.0, -0.5), "floor", (79.0, -2.5)),
                fx("ur1", False, 2.0, (112.0, 1.0, 17.0), "wall", (112.0, -2.5), vent=1.5),
                fx("lav1", False, 1.5, (33.0, 139.0, 17.0), "wall", (33.0, 142.5), True, 1, 1.25, 34.0),
                fx("lav2", False, 1.5, (63.0, 139.0, 17.0), "wall", (63.0, 142.5), True, 1, 1.25, 34.0)]
    opt = D.Options(a_lo=0.0, a_hi=128.0, p_main=-2.5, ceiling_h=96.0)
    res = D.plan(fixtures, opt)
    ur = [it for it in res["fixtures"] if it["arms"][0]["fx"]["key"] == "ur1"][0]
    check(abs(ur["T"][1] - opt.p_main) < 1e-6 and abs(ur["B"][1] - opt.p_main) < 1e-6 and
          abs(ur["T"][0] - ur["B"][0]) < 1e-6, "urinal riser over the main stands plumb (moved along the wall)")
    check(ur["arms"][0]["hl"] >= D.min_arm(2.0) - 1e-6, "urinal trap arm long enough for the tee hub")


def test_multistall():
    """Multi-stall rooms (multistall.py): sized from the fixture count, every check met at that size, and the checks
    catch a room that is too small."""
    from adarestroom import multistall as M, fixturecount as FC, catalog as C
    for occ, load in (("b", 120), ("b", 300), ("a1", 1000), ("a2r", 200), ("e", 400), ("m", 2000)):
        r = FC.count(occ, load)
        for sex in ("men", "women"):
            n = r[sex]
            lay = M.plan(M.Counts.of(n), sex=sex)
            check(lay.passed, "{0} {1} {2}: {3} passes {4}".format(occ, load, sex, lay.describe(),
                                                                    [c.text for c in lay.failures]))
            check(len(lay.stalls) == n.wc and len(lay.urinals) == n.urinals and len(lay.lavs) == n.lav,
                  "{0} {1} {2}: as many stalls, urinals and lavatories as counted".format(occ, load, sex))
            check(lay.stalls[0]["kind"] == "accessible" and lay.stalls[0]["u0"] == 0.0,
                  "{0} {1} {2}: the accessible stall in the corner".format(occ, load, sex))
            check(bool(n.ambulatory) == any(s["kind"] == "ambulatory" for s in lay.stalls),
                  "{0} {1} {2}: an ambulatory stall exactly when 6+ WCs and urinals".format(occ, load, sex))
            for it in lay.items:
                if it.rect is not None:
                    check(it.rect.inside(lay.W, lay.D), "{0} {1} {2}: {3} inside the room".format(occ, load, sex, it.key))
    lay = M.plan(M.Counts(4, 2, 2), sex="men")
    acc = lay.stalls[0]
    d0, d1, swing, _h = acc["door"]
    check(acc["u1"] - acc["u0"] >= 60.0 and acc["depth"] >= 59.0 and swing == "out" and acc["u1"] - d1 <= 4.0,
          "accessible stall 60\" x 59\"+, door out-swing within 4\" of the far side (ADA 604.8.1)")
    check(16.0 <= acc["wc_u"] <= 18.0, "accessible stall WC 16\"-18\" from the side wall")
    check(len(lay.screens) == 1, "a screen between two urinals")
    check(lay.door["u0"] - (lay.lavs[-1]["along"] + C.LAVATORIES[0].width / 2.0) >= M.LATCH_PUSH,
          "lavatories clear of the entry door's latch side")
    small = M.plan(M.Counts(3, 2, 2), W=150.0, D=120.0)
    refs = set(c.ref for c in small.failures)
    check({"Size", "ADA 304.3"} <= refs, "a room too small fails size and turning space {0}".format(sorted(refs)))
    check(M.plan(M.Counts(2), wc=C.WATER_CLOSETS[1]).passed, "wall-hung WC: 56\" deep stall minimum")
    for cnt in (M.Counts(2, 1, 2), M.Counts(3, 0, 2), M.Counts(4, 2, 3), M.Counts(8, 0, 3)):
        back, _e = M.back_fixtures(cnt)
        lays = M.plan(cnt)
        al = [x["along"] for x in lays.lavs]
        near = min(abs(a - b) for a in al for b in back)
        check(near >= M.DRAIN_CLEAR - 1e-6 and all(y - x >= 30.0 for x, y in zip(al, al[1:])),
              "lavatories set between the back-wall fixtures along the row ({0:g}\" from the nearest) for the "
              "drain wyes".format(near))


def test_multistall_rooms():
    """Stalls in a room that is there, by the stall setup, the urinals' privacy, and a men's and women's pair."""
    from adarestroom import multistall as M, multiedit as E, multipair as P, fixturecount as FC

    def door(W, end):
        return dict(wall="front", along={"lo": 32.0, "hi": W - 32.0, "mid": W / 2.0}[end], swing="in",
                    hinge="hi" if end == "hi" else "lo", leaf=36.0)
    bad, n = [], 0
    for sex in ("men", "women"):
        need = M.needed_size(M.first_counts(sex))
        for W in range(108, 241, 22):
            for D in range(126, 193, 22):
                for end in ("lo", "hi", "mid"):
                    d = door(float(W), end)
                    st = M.arrange(M.first_counts(sex), W, D, sex=sex, door=d)
                    if st["door"] != d or (st["W"], st["D"]) != (W, D):
                        bad.append((sex, W, D, end, "the room changed"))
                    if W >= need[0] + 12 and D >= need[1]:
                        n += 1
                        if not M.realize(st).passed:
                            bad.append((sex, W, D, end, M.realize(st).failures[0].text))
    check(n > 40 and not bad, "stalls in {0} rooms round the door that is there {1}".format(n, bad[:3]))
    col = [(u"Column", [60.0, 92.0, 72.0, 104.0, 0.0, 96.0])]
    st = M.arrange(M.first_counts("men"), 200.0, 170.0, obstacles=col)
    check(M.realize(st).passed, "stalls round a column {0}".format([c.text for c in M.realize(st).failures]))
    st["lavs"][0].update(wall="left", along=98.0)
    st["obstacles"] = [(u"Column", [0.0, 92.0, 12.0, 104.0, 0.0, 96.0])]
    check(any("Column" in c.text for c in M.realize(st).failures), "a lavatory on a column fails")
    fixed = dict(M.arrange(M.first_counts("men"), 170.0, 150.0, door=door(170.0, "lo")), door_fixed=True, in_room=True)
    fixed = E.move(fixed, "lav1", -60.0)
    check(all(f.key != "door" for f in E.fixes(fixed)), "the room's own door is never offered to move")

    # a room too small for them: the least change, each tried
    from adarestroom import multifix as X
    spec, n = (C.WATER_CLOSETS[0], C.LAVATORIES[0], C.URINALS[0]), 0
    for al, dp, cnt in ((180.0, 150.0, M.Counts(3, 2, 3)), (150.0, 140.0, M.Counts(2, 2, 2)), (170.0, 124.0, M.Counts(2, 1, 2)),
                        (110.0, 140.0, M.Counts(2, 0, 1))):
        for left in (True, False):
            sp = dict(along=al, deep=dp, obstacles=(), wc=None,
                      door=dict(hinge=14.0 if left else al - 14.0, left=left, leaf=36.0, swing="in"))
            if X.passes(cnt, sp, spec, "men"):
                continue
            got = X.room_fixes(cnt, sp, spec, "men", {"left": 0.0, "front": 0.0}, asked=cnt)
            n += 1
            for f in got:
                if f["action"] == "walls":
                    m = f["payload"][0]
                    less = dict((k, i - 1) for k, i in m.items())
                    check(X.passes(cnt, L.moved_space(sp, m), spec, "men") and not {"left", "front"} & set(m) and
                          not (len(m) == 1 and X.passes(cnt, L.moved_space(sp, less), spec, "men")),
                          "stalls: {0} is the least that fits them in {1:g} x {2:g}".format(m, al, dp))
                else:
                    kw = dict(wc=cnt.wc, urinals=cnt.urinals, lav=cnt.lav)
                    kw.update(f["payload"])
                    check(X.passes(M.Counts(**kw), sp, spec, "men") and f["left"] == 1, "stalls: " + f["label"])
            check(got, "stalls: {0:g} x {1:g} has an offer".format(al, dp))
    check(n >= 4, "stalls: rooms too small tried: {0}".format(n))

    # setup
    lay = M.realize(M.arrange(M.Counts(5, 2, 3, True, 32.0, 66.0)))
    w = [(s["kind"], s["u1"] - s["u0"]) for s in sorted(lay.stalls, key=lambda s: s["kind"])]
    check(lay.passed and sorted(set(w)) == [("accessible", 60.0), ("ambulatory", 36.0), ("standard", 32.0)] and
          all(s["depth"] == 66.0 for s in lay.stalls), "stall setup: widths, depth and an ambulatory stall {0}".format(w))

    # urinals
    for c in lay.urinals:
        edges = lay.screens + [0.0, lay.W] + [s[k] for s in lay.stalls for k in ("u0", "u1")]
        check(min([c - e for e in edges if e <= c]) <= 20.0 and min([e - c for e in edges if e >= c]) <= 20.0,
              "a partition or wall on each side of the urinal")
    check(M.screen_depth(lay) >= max(18.0, lay.urinal_spec.depth + 6.0), "screens 18 in, and 6 in past the urinal")
    st = M.arrange(M.Counts(2, 1, 2), 160.0, 140.0)
    check(not M.urinals_seen(M.realize(st)), "the arrangement keeps the urinal out of view from the corridor")
    u = st["urinals"][0]["u"]
    st2 = dict(st, door=dict(wall="front", along=min(max(u, 32.0), 128.0), swing="in", hinge="hi", leaf=36.0))
    lay2 = M.realize(st2)
    check(M.urinals_seen(lay2) == ["urinal1"] and any(c.ref == "Privacy" and not c.ok and c.severity == "warn" for c in lay2.checks),
          "a urinal straight in from the entry door is warned about")

    # occupancies
    for key, load, men, women in (("a3e", 1000, 4, 8), ("a2e", 600, 4, 4), ("a2n", 400, 5, 5), ("a4", 4000, 25, 46),
                                  ("a3w", 600, 2, 4), ("b", 200, 3, 3)):
        r = FC.count(key, load)
        got = (r["men"].wc + r["men"].urinals, r["women"].wc)
        check(got == (men, women), "IBC 2024 Table 2902.1, {0} {1}: {2}".format(key, load, got))
    keys = [o.Key for o in FC.OCCUPANCIES]
    check(len(set(keys)) == len(keys) and {"a1", "a2r", "a2n", "a3", "a3w", "b", "e", "f", "m", "s"} <= set(keys),
          "occupancies: the ones saved before are still there")
    check(sum("Event center" in o.Label for o in FC.OCCUPANCIES) == 2, "occupancies: event center by name")

    # a pair
    for occ, load in (("a3e", 500), ("a2r", 300), ("b", 300)):
        r = FC.count(occ, load)
        a, b = M.Counts.of(r["men"]), M.Counts.of(r["women"])
        for axis in P.AXES:
            W, D = P.sizes(axis, a, b)
            one = M.arrange(a, W, D, sex="men")
            two = P.other(one, axis, b, "women")
            l1, l2 = M.realize(one), M.realize(two)
            check(l1.passed and l2.passed, "pair {0} {1}: both rooms pass {2}".format(occ, axis, [c.text for c in (l1.failures + l2.failures)[:2]]))
            check(abs(l1.W - l2.W) < 0.01 if axis == "back" else abs(l1.D - l2.D) < 0.01, "pair {0} {1}: they line up".format(occ, axis))
            g, t = P.gap(axis, 0.6, 5.0, 8.0), 0.6
            to = P.to_first(axis, g, l1.W, l2.W)
            du, dv, su, sv = P.frame(axis, g, l1.W, l2.W, t)
            off = 0.0
            for q in ((0.0, 0.0), (l2.W, 0.0), (30.0, l2.D)):
                p = to(*q)                          # in the first room's frame: origin + (u + t), (v + t)
                m = (du + su * (q[0] + t), dv + sv * (q[1] + t))
                off = max(off, abs(p[0] + t - m[0]), abs(p[1] + t - m[1]))
            check(off < 1e-6, "pair {0}: the plan shows the second room where it is built".format(axis))
            near_ = {"back": to(10.0, 0.0)[1], "left": to(0.0, 10.0)[0], "right": l1.W - to(l2.W, 10.0)[0]}[axis]
            check(abs(near_ + g) < 1e-6, "pair {0}: {1:g} in apart".format(axis, g))


def test_pipegraph():
    """Tie-ins and the clean result, on a hand-made graph: two fixtures, a tee, the main out to the tie-in, your
    pipe going on past it, another room's pipe beside it."""
    from adarestroom import pipegraph as G
    def end(eid, system="cw", point=(0.0, 0.0, 0.0), direction=(1.0, 0.0, 0.0), radius=0.025):
        return {"id": eid, "system": system, "point": point, "direction": direction, "radius": radius}

    f = end((1, 0))
    p = end((2, 0), direction=(-1.0, 0.0, 0.0))
    check(G.matching_open_ends([f], [p]) == [((1, 0), (2, 0))], "exact pipe ends match")
    check(not G.matching_open_ends([f], [end((2, 0), point=(0.0, 0.0, 0.001), direction=(-1.0, 0.0, 0.0))]),
          "offset pipe ends are not moved to connect")
    for bad in (end((2, 0), system="hw", direction=(-1.0, 0.0, 0.0)),
                end((2, 0), direction=(-1.0, 0.0, 0.0), radius=0.05),
                end((2, 0), direction=(0.0, 1.0, 0.0))):
        check(not G.matching_open_ends([f], [bad]), "different system, size or direction is not connected")
    check(not G.matching_open_ends([f], [p, end((3, 0), direction=(-1.0, 0.0, 0.0))]),
          "one fixture matching two pipe ends is ambiguous")
    check(not G.matching_open_ends([f, end((4, 0))], [p]), "two fixtures matching one pipe end are ambiguous")
    fnet, pnet = dict(f, network=1), dict(p, network=2)
    check(not G.matching_open_ends([fnet], [pnet]), "different existing piping systems are not merged")
    check(G.matching_open_ends([fnet], [dict(pnet, network=1)]) == [((1, 0), (2, 0))],
          "ends in the same existing system may be matched")
    N, C = G.Node, G.Conn

    def g0():
        g = G.Graph()
        g.add(N(1, "fixture", conns={1: C((0, 0, 0), "san")}))
        g.add(N(2, "fixture", conns={1: C((4, 0, 0), "san")}))
        g.add(N(10, "pipe", "R1", "san", "dwv_arm", {1: C((0, 0, 0)), 2: C((2, 0, 0))}, ((0, 0, 0), (2, 0, 0))))
        g.add(N(11, "pipe", "R1", "san", "dwv_arm", {1: C((4, 0, 0)), 2: C((2, 0, 0))}, ((4, 0, 0), (2, 0, 0))))
        g.add(N(20, "fitting", "R1", "san", "dwv_tee", {1: C((2, 0, 0)), 2: C((2, 0, 0)), 3: C((2, 0, 0))}))
        g.add(N(12, "pipe", "R1", "san", "dwv_outlet", {1: C((2, 0, 0)), 2: C((2, 5, 0), out=(0, 1, 0))},
                ((2, 0, 0), (2, 5, 0))))
        g.add(N(30, "pipe", None, "san", None, {1: C((2, 5, 0)), 2: C((2, 9, 0))}, ((2, 5, 0), (2, 9, 0))))
        g.add(N(31, "fixture", conns={1: C((2, 9, 0), "san")}))
        g.add(N(40, "pipe", "R9", "san", "dwv_main", {1: C((9, 9, 0)), 2: C((9, 12, 0))}, ((9, 9, 0), (9, 12, 0))))
        g.link(1, 1, 10, 1)
        g.link(2, 1, 11, 1)
        g.link(10, 2, 20, 1)
        g.link(11, 2, 20, 2)
        g.link(20, 3, 12, 1)
        g.link(12, 2, 30, 1)
        g.link(30, 2, 31, 1)
        return g
    g = g0()
    fx = (1, 2)
    inside, kept = G.region(g, [1, 2, 10, 11, 12, 20], {"R1"}, fx, None, "san")
    check(inside == {10, 11, 12, 20} and dict(kept).get(30), "pipegraph: the region stops at your pipe going on")
    ex = G.exits(g, inside, fx)
    tie = G.pick_tie(g, ex, "san")
    check(tie == (12, 2), "pipegraph: the tie-in is where the outlet joins your pipe (%r)" % (tie,))
    check(G.find_tie(g, inside, (2, 5, 0)) == (12, 2), "pipegraph: a stored tie-in found by its point")
    res = G.clean(g, inside, tie, (), fx, [10, 11, 12, 20])
    check(G.is_clean(res) and res["networks"] == 1 and not res["unreached"], "pipegraph: clean as built (%r)" % (
        G.summary(res, "SAN"),))
    ns = dict(res, no_system=[101])
    check(not G.is_clean(ns) and "in no system" in G.summary(ns, "DCW"),
          "pipegraph: a fixture connector joined but in no system is not clean")
    unreached = G.clean(g, inside, tie, (), (1, 2, 99), [10, 11, 12, 20])
    check(unreached["unreached"] == [99] and not G.is_clean(unreached) and
          "not reaching" in G.summary(unreached, "SAN"),
          "pipegraph: a fixture not reaching the tie-in is not clean")
    disconnected = dict(res, reaches=False, unreached=[])
    check(not G.is_clean(disconnected) and "does not reach" in G.summary(disconnected, "SAN"),
          "pipegraph: a disconnected tie-in is not reported clean")
    # dirt: an open tee hub, a loose piece of the row's, a zero-length pipe, two pipes over each other
    g.nodes[20].conns[4] = C((2, 0, 0))
    g.add(N(50, "pipe", "R1", "san", "dwv_main", {1: C((7, 7, 0)), 2: C((7, 8, 0))}, ((7, 7, 0), (7, 8, 0))))
    g.add(N(51, "pipe", "R1", "san", "dwv_main", {1: C((2, 1, 0)), 2: C((2, 1.0001, 0))}, ((2, 1, 0), (2, 1.0001, 0))))
    g.add(N(52, "pipe", "R1", "san", "dwv_main", {1: C((2, 1, 0)), 2: C((2, 4, 0))}, ((2, 1, 0), (2, 4, 0))))
    g.link(12, 1, 51, 1)
    inside, kept = G.region(g, [1, 2, 10, 11, 12, 20, 50, 51, 52], {"R1"}, fx, (12, 2), "san")
    res = G.clean(g, inside, (12, 2), (), fx, [10, 11, 12, 20, 50, 51, 52])
    check(res["fittings"] == [20] and 51 in res["zero"] and (12, 52) in [tuple(sorted(x)) for x in res["overlaps"]]
          and res["networks"] > 1 and not G.is_clean(res),
          "pipegraph: open fitting, zero-length pipe, overlap and loose pieces found (%s)" % G.summary(res, "SAN"))
    # never into another room's pipe; a pipe lengthened past the tie-in is found to be cut
    g = g0()
    g.link(12, 2, 40, 1)
    inside, kept = G.region(g, [1, 2, 10, 11, 12, 20], {"R1"}, fx, None, "san")
    check(40 not in inside and dict(kept).get(40) == u"another room's", "pipegraph: another room's pipe is not entered")
    g = g0()
    g.nodes[12].ends = ((2, 0, 0), (2, 8, 0))
    check(G.pipe_through(g, [12], (2, 5, 0)) == 12 and G.pipe_through(g, [12], (2, 8, 0)) is None,
          "pipegraph: a pipe lengthened past the tie-in is found")
    # system names
    check(G.level_short(u"Level 1") == u"L1" and G.level_short(u"L2") == u"L2", "pipegraph: level short names")
    check(G.system_name(u"SAN", [(u"L1", u"104", u"Men's Restroom")]) == u"SAN L1-104 MEN'S RESTROOM",
          "pipegraph: one room's system name")
    check(G.system_name(u"V", [(u"L1", u"104", u"Restroom"), (u"L1", u"105", u"Restroom")]) == u"V L1-104/105 RESTROOM",
          "pipegraph: rooms sharing a name")
    nm = G.system_name(u"DCW", [(u"L1", str(100 + i), u"Restroom %d" % i) for i in range(12)])
    check(nm.startswith(u"DCW L1-100 TO 111 RESTROOMS") and len(nm) <= 60, "pipegraph: many rooms (%r)" % nm)
    check(len(G.system_name(u"SAN", [(u"L1", u"104", u"X" * 90)])) <= 60, "pipegraph: long names cut")
    check(G.unique(u"A", {u"A", u"A (2)"}) == u"A (3)", "pipegraph: unique names")
    # water: two open main ends alike - the one away from the fixtures (the feed end) is the tie-in
    g = G.Graph()
    g.add(N(1, "fixture", conns={1: C((5, 1, 0), "cw")}))
    g.add(N(10, "pipe", "R1", "cw", "sup_cw_main", {1: C((0, 0, 9)), 2: C((5, 0, 9))}, ((0, 0, 9), (5, 0, 9))))
    g.add(N(11, "pipe", "R1", "cw", "sup_cw_main", {1: C((5, 0, 9)), 2: C((6, 0, 9))}, ((5, 0, 9), (6, 0, 9))))
    g.link(10, 2, 11, 1)
    ex = [(10, 1, "open"), (11, 2, "open")]
    check(G.pick_tie(g, ex, "cw", {10: 1.0, 11: 1.0}, [1]) == (10, 1), "pipegraph: water tie-in at the feed end")
    # valve (accessory) and manifold (other) boundaries on a CW main
    for b_id, b_kind in ((20, "accessory"), (21, "other")):
        bg = G.Graph()
        bg.add(N(1, "fixture", conns={1: C((5, 1, 0), "cw")}))
        bg.add(N(11, "pipe", "R1", "cw", "sup_branch", {1: C((5, 1, 0)), 2: C((5, 0, 9))}, ((5, 1, 0), (5, 0, 9))))
        bg.add(N(10, "pipe", "R1", "cw", "sup_cw_main", {1: C((5, 0, 9)), 2: C((0, 0, 9), out=(-1, 0, 0))},
                 ((5, 0, 9), (0, 0, 9))))
        bg.add(N(b_id, b_kind, None, "cw", None, {1: C((0, 0, 9)), 2: C((-0.5, 0, 9))}))
        bg.add(N(30, "pipe", None, "cw", None, {1: C((-0.5, 0, 9)), 2: C((-5, 0, 9))}, ((-0.5, 0, 9), (-5, 0, 9))))
        bg.link(1, 1, 11, 1)
        bg.link(11, 2, 10, 1)
        bg.link(10, 2, b_id, 1)
        bg.link(b_id, 2, 30, 1)
        b_inside, b_kept = G.region(bg, [1, 10, 11], {"R1"}, (1,), None, "cw")
        b_ex = G.exits(bg, b_inside, (1,))
        b_tie = G.pick_tie(bg, b_ex, "cw", {10: 1.0, 11: 0.75}, [1])
        check(b_id not in b_inside and 30 not in b_inside and dict(b_kept).get(b_id) == G.BOUNDARY_NOTE
              and (10, 2, "joins") in b_ex and b_tie == (10, 2),
              "pipegraph: untagged {0} is kept as tie-in boundary and picked as joins exit".format(b_kind))

    from adarestroom import rules as R
    ti_path = os.path.join(LIB_DIR, "adarestroom", "tiein.py")
    ti_tree = ast.parse(io.open(ti_path, encoding="utf-8").read())
    ti_checks_fn = next(n for n in ti_tree.body if isinstance(n, ast.FunctionDef) and n.name == "checks")
    ti_scope = {"SYSTEMS": ("san", "vent", "cw", "hw"), "LABEL": {"san": u"SAN", "vent": u"V", "cw": u"DCW", "hw": u"DHW"},
                "G": G, "R": R}
    run_defs([ti_checks_fn], ti_path, ti_scope)
    clean_cw = G.clean(bg, b_inside, b_tie, (), (1,), [10, 11])
    only_bnd = ti_scope["checks"]({"cw": clean_cw}, [(20, G.BOUNDARY_NOTE)])
    with_extra = ti_scope["checks"]({"cw": clean_cw}, [(20, G.BOUNDARY_NOTE), (30, u"yours, joined to the network")])
    check(not any("piece(s) of yours" in c.text for c in only_bnd)
          and any("1 piece(s) of yours joined to the network stay: 30" in c.text for c in with_extra),
          "tiein.checks ignores BOUNDARY_NOTE for yellow kept-piece warnings")


def test_mep_budget():
    """3D MEP vertical bands (mepbudget.py) and chase spacing stay non-overlapping across ceiling heights."""
    from adarestroom import mepbudget as MB
    from adarestroom import supplymath as S

    order = ("fixture", "conduit", "duct", "cw", "hw", "vent")
    for ch in (96.0, 108.0, 120.0):
        bands = MB.plan_bands(ch)
        for lo_key, hi_key in zip(order, order[1:]):
            check(bands[lo_key]["hi"] < bands[hi_key]["lo"]
                  and not MB.bands_overlap(bands[lo_key]["lo"], bands[lo_key]["hi"],
                                           bands[hi_key]["lo"], bands[hi_key]["hi"]),
                  "ceiling {0:g}\": {1} sits strictly below {2} without overlap".format(ch, lo_key, hi_key))
        check(bands["vent"]["lo"] > bands["hw"]["hi"],
              "ceiling {0:g}\": vent band sits strictly above insulated HW band".format(ch))

    check(MB.bands_overlap(0.0, 2.0, 2.1, 4.0) and not MB.bands_overlap(0.0, 2.0, 2.25, 4.0),
          "bands_overlap enforces the quarter-inch clearance gap")
    check(MB.chase_spacing_ok(0.0, 0.5, 4.25, 0.5, insul1=1.5, insul2=1.5)
          and not MB.chase_spacing_ok(0.0, 0.5, 4.2, 0.5, insul1=1.5, insul2=1.5),
          "chase_spacing_ok accounts for radii, insulation, and gap")

    dwv_res = DW.plan(_row_fixtures(), DW.Options(p_main=-2.5, a_lo=0.0, a_hi=163.0, ceiling_h=96.0))
    sup_fixtures = [
        S.Fixture("wc1", {"cw": ((18.0, 2.0, 20.0), (18.0, -2.5))}, 2.2, 0.0, {"cw": 0.5}),
        S.Fixture("lav1", {"cw": ((48.0, 2.0, 21.0), (48.0, -2.5)),
                           "hw": ((42.0, 2.0, 21.0), (42.0, -2.5))}, 1.5, 1.5, {"cw": 0.5, "hw": 0.5}),
    ]
    sup_pl = S.plan(sup_fixtures, -2.5, 96.0, 0.0, 163.0)
    hw_z = max(r[1][2] for r in sup_pl.runs if r[0] == "hw" and r[4] == "sup_main")
    check(dwv_res["header_z"] > hw_z,
          "dwvmath header_z ({0:.1f}\") sits strictly above supplymath HW main ({1:.1f}\") at ceiling_h=96\""
          .format(dwv_res["header_z"], hw_z))


def test_system_audit():
    """Existing MEP system audit (systemaudit.decide_actions) classifies keep/tie-in, exact connect, rebuild, add, skip."""
    from adarestroom import systemaudit as SA

    required = {
        "dwv": {"drain_in": 3.0, "vent_in": 2.0},
        "water": {"cw_in": 0.75, "hw_in": 0.5},
        "hvac": {"exhaust_in": 6.0, "supply_in": 6.0, "need_supply": True},
        "elec": {"need_circuits": True, "need_conduit": True},
    }
    good = {
        "dwv": {"present": True, "drain_in": 3.0, "vent_in": 2.0, "ids": [1]},
        "water": {"present": True, "cw_in": 1.0, "hw_in": 0.75, "ids": [2]},
        "hvac": {"present": True, "exhaust_in": 6.0, "supply_in": 6.0, "has_fan": True, "has_grille": True, "ids": [3]},
        "elec": {"present": True, "circuits": [{"rating": 20.0, "current": 8.0, "panel": "LP-1"}],
                 "has_panel": True, "has_conduit": True, "ids": [4]},
    }
    dec_good = SA.decide_actions(good, required)
    check(all(dec_good[d].action == SA.ACTION_KEEP_TIEIN and dec_good[d].can_tiein for d in SA.DISCIPLINES),
          "existing sized systems keep and allow tie-in")

    exact = {
        "dwv": {"present": True, "drain_in": 3.0, "vent_in": 2.0, "exact_matches": 2, "unconnected": 2},
        "water": {"present": True, "cw_in": 0.75, "hw_in": 0.5, "exact_matches": 1, "unconnected": 1},
    }
    dec_exact = SA.decide_actions(exact, required)
    check(dec_exact["dwv"].action == SA.ACTION_CONNECT_EXACT and dec_exact["water"].action == SA.ACTION_CONNECT_EXACT,
          "sized pipes with exact open matches choose ACTION_CONNECT_EXACT")

    bad_cases = [
        ("dwv", {"dwv": {"present": True, "drain_in": 2.0, "vent_in": 2.0}}, "undersized DWV"),
        ("water", {"water": {"present": True, "cw_in": 0.5, "hw_in": 0.5}}, "undersized Water"),
        ("hvac", {"hvac": {"present": True, "exhaust_in": 4.0, "supply_in": 6.0}}, "undersized Exhaust"),
        ("elec", {"elec": {"present": True, "circuits": [{"rating": 20.0, "current": 24.0, "panel": "LP-1"}]}},
         "overloaded Electrical circuit"),
        ("elec", {"elec": {"present": True, "circuits": [{"rating": 20.0, "current": 8.0, "panel": ""}]}},
         "unassigned Electrical circuit"),
        ("hvac", {"hvac": {"present": True, "exhaust_in": 6.0, "supply_in": 6.0, "clash": "Duct hits CW main"}},
         "blocking clash"),
    ]
    for disc, ex_map, label in bad_cases:
        dec = SA.decide_actions(ex_map, required)[disc]
        check(dec.action == SA.ACTION_PROPOSE_REBUILD and bool(dec.reason),
              "{0} proposes rebuild with reason".format(label))

    dec_missing = SA.decide_actions({}, required)
    check(all(dec_missing[d].action == SA.ACTION_ADD_NEW for d in SA.DISCIPLINES),
          "missing systems choose ACTION_ADD_NEW")

    dec_skip = SA.decide_actions(good, required, enabled=dict((d, False) for d in SA.DISCIPLINES))
    check(all(dec_skip[d].action == SA.ACTION_SKIP for d in SA.DISCIPLINES),
          "disabled disciplines choose ACTION_SKIP")


def test_hvac_math():
    """HVAC duct sizing and 3D branch planning (hvacmath.py)."""
    from adarestroom import hvacmath as H
    from adarestroom import mepbudget as MB

    check(H.duct_diameter_for_cfm(70) == 6.0 and H.duct_diameter_for_cfm(56) == 6.0
          and H.duct_diameter_for_cfm(280) == 10.0 and H.duct_diameter_for_cfm(224) == 10.0,
          "duct_diameter_for_cfm sizes 70/56 CFM to 6\" and 280/224 CFM to 10\"")
    s1 = H.size_ventilation(1, 0, has_supply=True)
    check(s1["exhaust_cfm"] == 70 and s1["exhaust_dia"] == 6.0
          and s1["supply_cfm"] == 56 and s1["supply_dia"] == 6.0,
          "single-user ventilation sizing: 70 CFM (6\") exhaust, 56 CFM (6\") supply")
    s4 = H.size_ventilation(4, 0, has_supply=True)
    check(s4["exhaust_cfm"] == 280 and s4["exhaust_dia"] == 10.0
          and s4["supply_cfm"] == 224 and s4["supply_dia"] == 10.0,
          "multi-stall ventilation sizing: 280 CFM (10\") exhaust, 224 CFM (10\") supply")

    terminals = [
        {"key": "exhaust_fan", "kind": "exhaust", "pt": (48.0, 40.0, 96.0), "cfm": 70, "dia": 6.0},
        {"key": "supply_grille", "kind": "supply", "pt": (48.0, 60.0, 96.0), "cfm": 56, "dia": 6.0},
    ]
    pl = H.plan(terminals, 96.0, -2.5, 0.0, 96.0, 84.0)
    band = MB.plan_bands(96.0)["duct"]
    horiz = [r for r in pl.runs if abs(r[1][2] - r[2][2]) < 1e-6]
    check(bool(horiz) and all(band["lo"] - 1e-6 <= r[1][2] <= band["hi"] + 1e-6 for r in horiz),
          "HVAC horizontal runs sit inside BAND_DUCT")
    exits = [r for r in horiz if abs(r[2][1] - (84.0 + H.EXIT_PAST_IN)) < 1e-6]
    check(len(exits) == 2 and abs(exits[0][2][0] - exits[1][2][0]) >= 6.0 + H.HORIZ_CLEAR_IN - 1e-6,
          "aligned exhaust and supply terminals stagger cleanly along the corridor exit")
    check(not pl.problems and not H.clearance_errors(pl),
          "HVAC plan passes clearance_errors with no problems")


def test_elec_math():
    """Electrical circuit grouping and EMT conduit routing (elecmath.py)."""
    from adarestroom import elecmath as EM
    from adarestroom import mepbudget as MB

    base_devs = [
        {"key": "light1", "kind": "light", "pt": (36.0, 42.0, 96.0)},
        {"key": "switch", "kind": "switch", "pt": (12.0, 84.0, 48.0)},
        {"key": "exhaust_fan", "kind": "exhaust_fan", "pt": (60.0, 36.0, 96.0)},
        {"key": "emergency", "kind": "emergency", "pt": (72.0, 60.0, 96.0)},
        {"key": "gfci", "kind": "gfci", "pt": (24.0, 12.0, 44.0)},
        {"key": "strobe", "kind": "strobe", "pt": (48.0, 84.0, 84.0)},
    ]
    g0 = EM.group_circuits(base_devs)
    by_key0 = dict((c["key"], c) for c in g0["circuits"])
    check(set(by_key0.keys()) == set(["lighting_fan", "gfci"])
          and by_key0["lighting_fan"]["conduit_in"] == 0.5
          and set(d["kind"] for d in by_key0["lighting_fan"]["devices"]) == set(["light", "switch", "exhaust_fan", "emergency"])
          and by_key0["gfci"]["conduit_in"] == 0.75
          and g0["low_voltage_notes"] == [EM.STROBE_NOTE],
          "group_circuits groups lighting_fan (0.5\"), gfci (0.75\"), excludes absent dryer, notes strobe")

    with_dryer = base_devs + [{"key": "dryer", "kind": "dryer", "pt": (80.0, 20.0, 44.0)}]
    g1 = EM.group_circuits(with_dryer)
    by_key1 = dict((c["key"], c) for c in g1["circuits"])
    check("dryer" in by_key1 and by_key1["dryer"]["conduit_in"] == 0.75,
          "group_circuits adds dedicated 0.75\" dryer circuit when dryer is present")

    pl = EM.plan_conduit(with_dryer, 96.0, -2.5, 0.0, 96.0, 84.0)
    band = MB.plan_bands(96.0)["conduit"]
    horiz = [r for r in pl.runs if abs(r[1][2] - r[2][2]) < 1e-6]
    check(bool(horiz) and all(band["lo"] - 1e-6 <= r[1][2] <= band["hi"] + 1e-6 for r in horiz),
          "EMT conduit horizontal runs stay inside BAND_CONDUIT")
    check(not pl.problems and not EM.clearance_errors(pl),
          "conduit plan passes clearance_errors with no problems")


def test_floor_drain_trap_seal():
    """supply.build_row uses trap_seal without modeling a primer pipe unless primer_valve is chosen."""
    from adarestroom import supplymath as S

    path = os.path.join(LIB_DIR, "adarestroom", "supply.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_row")

    class Pipe(object):
        pass

    class Conn(object):
        def __init__(self):
            self.IsConnected = False

    class Net(object):
        def __init__(self, doc, rf, ss, rid, notes):
            self.ids = [1]
            self.failed = []
            self.failed_issues = []

        def pipe(self, key, a, b, dia, role):
            if isinstance(b, Conn):
                b.IsConnected = True
            return 10

        def elbow(self, p0, p1, at, tag):
            pass

        def tee(self, p0, p1, p2, at, tag):
            pass

        def keep(self, o, tag):
            pass

    primer_calls = []
    setup_calls = []
    wc_cw = Conn()
    lav_cw = Conn()

    def fake_gather(doc, row, rf, p_main):
        wc_cw.IsConnected = False
        lav_cw.IsConnected = False
        wc_fx = S.Fixture("wc1", {"cw": ((18.0, 2.0, 15.0), (18.0, -4.0))}, 2.2, 0.0, {"cw": 0.75})
        lav_fx = S.Fixture("lav1", {"cw": ((48.0, 2.0, 21.0), (48.0, -4.0))}, 2.0, 0.0, {"cw": 0.5})
        return [wc_fx, lav_fx], {"wc1": {"cw": wc_cw}, "lav1": {"cw": lav_cw}}, [], []

    def fake_setup(doc, notes, pl, ptypes, needs_primer=False):
        setup_calls.append(needs_primer)
        return {"ptypes": ptypes, "cw": 1, "hw": 2, "sizes": {}}

    real_import = builtins.__import__
    plumbing_mod = types.SimpleNamespace(Pipe=Pipe)
    clash_pkg = types.SimpleNamespace(
        pipeclash=types.SimpleNamespace(check=lambda doc, ids: [], check_detailed=lambda doc, ids: [])
    )

    def fake_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB.Plumbing":
            return plumbing_mod
        if name == "adarestroom" and fromlist and "pipeclash" in fromlist:
            return clash_pkg
        return real_import(name, globals, locals, fromlist, level)

    rf = types.SimpleNamespace(A=types.SimpleNamespace(X=1.0, Y=0.0), P=types.SimpleNamespace(X=0.0, Y=1.0))
    doc = types.SimpleNamespace(Regenerate=lambda: None, GetElement=lambda i: None)
    dwv = types.SimpleNamespace(
        gather=lambda doc, row, ch: (rf, [], {"p_main": -4.0, "a_lo": 0.0, "a_hi": 96.0}, [],
                                     types.SimpleNamespace(rid="R1")),
        Net=Net,
        _auto_fittings=lambda doc, ids: [],
        _fmt=lambda pt: str(pt),
    )
    scope = {
        "DWV": dwv,
        "S": S,
        "B": types.SimpleNamespace(parse_tag=lambda e: (None, None)),
        "ROLE": "sup_",
        "gather": fake_gather,
        "_water_type": lambda doc, key, name, notes=None: key,
        "_water_sizes": lambda doc, key, ptype: P.AQUAPEX,
        "floor_drains": lambda doc, row: ["fd1"],
        "setup": fake_setup,
        "primer": lambda *a: primer_calls.append(a),
        "__builtins__": dict(builtins.__dict__, __import__=fake_import),
    }
    run_defs([node], path, scope)

    for opt in ({}, {"trap_primer": "trap_seal"}):
        primer_calls[:] = []
        setup_calls[:] = []
        res = scope["build_row"](doc, None, opt)
        check(not res["failed"] and not primer_calls and setup_calls == [False]
              and any("trap seal device" in n for n in res["notes"]),
              "floor drain with {0} skips primer() and adds trap seal note".format(opt.get("trap_primer", "omitted")))

    primer_calls[:] = []
    setup_calls[:] = []
    res = scope["build_row"](doc, None, {"trap_primer": "primer_valve"})
    check(not res["failed"] and len(primer_calls) == 1 and setup_calls == [True]
          and set(primer_calls[0][4]) == set([wc_cw, lav_cw])
          and any("nearest fixture" in n and "ASSE 1018/1044" in n for n in res["notes"]),
          "floor drain with primer_valve passes all CW fixtures to primer() and notes nearest fixture")


def test_vent_tee_rebuild_and_odishared():
    """Verify vent header tee orientation, reusable odishared MEP engine, and Rebuild systems UI/atomicity."""

    ada_dir = os.path.join(LIB_DIR, "adarestroom")
    shared_dir = os.path.join(LIB_DIR, "odishared")

    # 1. Vent header tee orientation in dwv.py: net.tee(seg, prev_pipe, into, H, "dwv_vent")
    dwv_src = io.open(os.path.join(ada_dir, "dwv.py"), encoding="utf-8").read()
    dwv_tree = ast.parse(dwv_src)
    build_row_node = next(
        n for n in dwv_tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_row"
    )
    vent_header_tees = []
    for node in ast.walk(build_row_node):
        if not isinstance(node, ast.Call):
            continue
        func = node.func
        if isinstance(func, ast.Attribute) and func.attr == "tee" and len(node.args) >= 5:
            tag_arg = node.args[4]
            tag_val = const(tag_arg)
            arg_names = [a.id if isinstance(a, ast.Name) else None for a in node.args[:4]]
            if tag_val == "dwv_vent" and "prev_pipe" in arg_names:
                vent_header_tees.append(arg_names)
    check(vent_header_tees == [["seg", "prev_pipe", "into", "H"]],
          "dwv.py horizontal vent header calls net.tee(seg, prev_pipe, into, H, 'dwv_vent')")

    # 2. Reusable odishared MEP engine
    from odishared import mepbudget as OM
    from adarestroom import mepbudget as AM
    check(OM.plan_bands(96.0) == AM.plan_bands(96.0),
          "odishared.mepbudget.plan_bands(96.0) matches adarestroom.mepbudget.plan_bands(96.0)")

    mb_src = io.open(os.path.join(shared_dir, "mepbudget.py"), encoding="utf-8").read()
    mb_tree = ast.parse(mb_src)
    mb_revit_imports = [
        n for n in ast.walk(mb_tree)
        if (isinstance(n, ast.Import) and any(a.name.startswith("Autodesk") for a in n.names))
        or (isinstance(n, ast.ImportFrom) and (n.module or "").startswith("Autodesk"))
    ]
    check("Autodesk.Revit" not in mb_src and not mb_revit_imports,
          "odishared/mepbudget.py has zero Autodesk.Revit imports")

    mc_src = io.open(os.path.join(shared_dir, "mepclash.py"), encoding="utf-8").read()
    mc_tree = ast.parse(mc_src)
    mc_ada_imports = [
        n for n in ast.walk(mc_tree)
        if (isinstance(n, ast.Import) and any("adarestroom" in a.name for a in n.names))
        or (isinstance(n, ast.ImportFrom) and "adarestroom" in (n.module or ""))
    ]
    check(not mc_ada_imports and "adarestroom" not in mc_src,
          "odishared/mepclash.py parses cleanly via AST and has zero adarestroom imports")

    app_src = io.open(os.path.join(ada_dir, "app.py"), encoding="utf-8").read()
    create_src = io.open(os.path.join(ada_dir, "createtab.py"), encoding="utf-8").read()
    check((app_src + create_src).count("forms.alert(") == 5,
          "forms.alert( count across app.py + createtab.py is 5")

    def _method_calls_show_error(src_text, fn_name):
        tree = ast.parse(src_text)
        for node in ast.walk(tree):
            if isinstance(node, ast.FunctionDef) and node.name == fn_name:
                return any(
                    isinstance(sub, ast.Attribute) and sub.attr == "_show_error"
                    for sub in ast.walk(node)
                )
        return False

    check(
        "def _show_error(" in app_src
        and _method_calls_show_error(create_src, "_failed"),
        "_show_error defined in app.py and called from _failed",
    )


def test_vent_tee_orientation():
    """Verify deterministic vent tee sweep calibration, 180-deg reorientation, and supply routing-part notes."""
    import math

    class FakeXYZ(object):
        def __init__(self, x, y, z):
            self.X, self.Y, self.Z = float(x), float(y), float(z)

        def Add(self, other):
            return FakeXYZ(self.X + other.X, self.Y + other.Y, self.Z + other.Z)

        def Subtract(self, other):
            return FakeXYZ(self.X - other.X, self.Y - other.Y, self.Z - other.Z)

        def Multiply(self, s):
            return FakeXYZ(self.X * s, self.Y * s, self.Z * s)

        def DotProduct(self, other):
            return self.X * other.X + self.Y * other.Y + self.Z * other.Z

        def CrossProduct(self, other):
            return FakeXYZ(
                self.Y * other.Z - self.Z * other.Y,
                self.Z * other.X - self.X * other.Z,
                self.X * other.Y - self.Y * other.X,
            )

        def GetLength(self):
            return math.sqrt(self.X * self.X + self.Y * self.Y + self.Z * self.Z)

        def Normalize(self):
            n = self.GetLength()
            return FakeXYZ(self.X / n, self.Y / n, self.Z / n) if n > 1e-12 else FakeXYZ(0.0, 0.0, 0.0)

        def DistanceTo(self, other):
            return self.Subtract(other).GetLength()

    class FakeCoordSys(object):
        def __init__(self, basis_z):
            self.BasisZ = basis_z

    class FakeConnector(object):
        def __init__(self, owner, origin, basis_z):
            self.Owner = owner
            self.Origin = origin
            self.CoordinateSystem = FakeCoordSys(basis_z)
            self.AllRefs = []

        @property
        def IsConnected(self):
            return bool(self.AllRefs)

        def IsConnectedTo(self, other):
            return other in self.AllRefs

        def ConnectTo(self, other):
            if other not in self.AllRefs:
                self.AllRefs.append(other)
            if self not in other.AllRefs:
                other.AllRefs.append(self)

        def DisconnectFrom(self, other):
            if other in self.AllRefs:
                self.AllRefs.remove(other)
            if self in other.AllRefs:
                other.AllRefs.remove(self)

    class FakeCM(object):
        def __init__(self, conns):
            self.Connectors = conns

    class FakeMEPModel(object):
        def __init__(self, conns):
            self.ConnectorManager = FakeCM(conns)

    class FakePipe(object):
        def __init__(self, eid, p0, p1):
            self.Id = eid
            d = p1.Subtract(p0).Normalize()
            self._conns = [
                FakeConnector(self, p0, d.Multiply(-1.0)),
                FakeConnector(self, p1, d),
            ]
            self.ConnectorManager = FakeCM(self._conns)

    class FakeTee(object):
        def __init__(self, eid, specs, hand=None, facing=None):
            self.Id = eid
            self._conns = [FakeConnector(self, o, z) for o, z in specs]
            self.MEPModel = FakeMEPModel(self._conns)
            self.HandOrientation = hand or FakeXYZ(1.0, 0.0, 0.0)
            self.FacingOrientation = facing or FakeXYZ(0.0, 1.0, 0.0)

    def _rotate_vec_around(v, u, ang):
        c, s = math.cos(ang), math.sin(ang)
        uv = u.DotProduct(v)
        return v.Multiply(c).Add(u.CrossProduct(v).Multiply(s)).Add(u.Multiply(uv * (1.0 - c)))

    elems = {}
    rotations = []

    class FakeLine(object):
        def __init__(self, p0, p1):
            self.p0, self.p1 = p0, p1

        @staticmethod
        def CreateBound(p0, p1):
            return FakeLine(p0, p1)

    class FakeTransformUtils(object):
        @staticmethod
        def RotateElement(doc, eid, axis, angle):
            rotations.append((eid, angle))
            el = elems[eid]
            u = axis.p1.Subtract(axis.p0).Normalize()
            for c in el._conns:
                c.Origin = axis.p0.Add(_rotate_vec_around(c.Origin.Subtract(axis.p0), u, angle))
                c.CoordinateSystem.BasisZ = _rotate_vec_around(c.CoordinateSystem.BasisZ, u, angle).Normalize()
            el.HandOrientation = _rotate_vec_around(el.HandOrientation, u, angle).Normalize()
            el.FacingOrientation = _rotate_vec_around(el.FacingOrientation, u, angle).Normalize()

    dwv_path = os.path.join(LIB_DIR, "adarestroom", "dwv.py")
    dwv_tree = ast.parse(io.open(dwv_path, encoding="utf-8").read())
    wanted = ("_connectors", "_near", "_tee_geometry", "_calibrate_tee", "_tee_sweep_dir", "_orient_vent_tee")
    nodes = [n for n in dwv_tree.body if isinstance(n, ast.FunctionDef) and n.name in wanted]
    scope = {
        "math": math,
        "Line": FakeLine,
        "ElementTransformUtils": FakeTransformUtils,
    }
    run_defs(nodes, dwv_path, scope)

    # 1. Drain tee placed with sweep pointing -Z calibrates cal (both length and symmetric hand modes)
    drain_tee = FakeTee(
        10,
        [
            (FakeXYZ(0.0, 0.0, -0.16), FakeXYZ(0.0, 0.0, -1.0)),
            (FakeXYZ(0.0, 0.0, 0.12), FakeXYZ(0.0, 0.0, 1.0)),
            (FakeXYZ(0.15, 0.0, 0.0), FakeXYZ(1.0, 0.0, 0.0)),
        ],
    )
    cal = scope["_calibrate_tee"]([(drain_tee, FakeXYZ(0.0, 0.0, -1.0))])
    check(cal == {"mode": "length", "sweep_longer": True},
          "drain tee pointing -Z calibrates length mode sweep_longer=True")

    sym_drain = FakeTee(
        11,
        [
            (FakeXYZ(0.0, 0.0, -0.14), FakeXYZ(0.0, 0.0, -1.0)),
            (FakeXYZ(0.0, 0.0, 0.14), FakeXYZ(0.0, 0.0, 1.0)),
            (FakeXYZ(0.15, 0.0, 0.0), FakeXYZ(1.0, 0.0, 0.0)),
        ],
        hand=FakeXYZ(0.0, 0.0, -1.0),
        facing=FakeXYZ(1.0, 0.0, 0.0),
    )
    cal_hand = scope["_calibrate_tee"]([(sym_drain, FakeXYZ(0.0, 0.0, -1.0))])
    check(cal_hand.get("mode") == "hand" and cal_hand.get("hand_pos") is True,
          "symmetric drain tee pointing -Z calibrates hand mode")

    # 2. Horizontal vent tee facing opposite want_dir (+X) is disconnected, rotated pi, and reconnected
    doc = types.SimpleNamespace(Regenerate=lambda: None)
    run1 = FakePipe(101, FakeXYZ(5.0, 5.0, 8.0), FakeXYZ(9.84, 5.0, 8.0))
    run2 = FakePipe(102, FakeXYZ(10.12, 5.0, 8.0), FakeXYZ(15.0, 5.0, 8.0))
    branch = FakePipe(103, FakeXYZ(10.0, 5.0, 4.0), FakeXYZ(10.0, 5.0, 7.8))
    bad_tee = FakeTee(
        201,
        [
            (FakeXYZ(9.84, 5.0, 8.0), FakeXYZ(-1.0, 0.0, 0.0)),
            (FakeXYZ(10.12, 5.0, 8.0), FakeXYZ(1.0, 0.0, 0.0)),
            (FakeXYZ(10.0, 5.0, 7.8), FakeXYZ(0.0, 0.0, -1.0)),
        ],
    )
    elems[bad_tee.Id] = bad_tee
    bad_tee._conns[0].ConnectTo(run1._conns[1])
    bad_tee._conns[1].ConnectTo(run2._conns[0])
    bad_tee._conns[2].ConnectTo(branch._conns[1])

    want_dir = FakeXYZ(1.0, 0.0, 0.0)
    scope["_orient_vent_tee"](doc, bad_tee, run1, run2, branch, want_dir, cal)
    geo_after = scope["_tee_geometry"](bad_tee)
    sweep_after = scope["_tee_sweep_dir"](bad_tee, geo_after, cal)
    check(len(rotations) == 1 and rotations[0][0] == 201 and abs(rotations[0][1] - math.pi) < 1e-9,
          "mis-oriented horizontal vent tee is rotated pi around branch axis")
    check(sweep_after is not None and sweep_after.DotProduct(want_dir) > 0.99,
          "rotated horizontal vent tee sweep now aligns with want_dir")
    check(bad_tee._conns[0].IsConnectedTo(run2._conns[0])
          and bad_tee._conns[1].IsConnectedTo(run1._conns[1])
          and bad_tee._conns[2].IsConnectedTo(branch._conns[1]),
          "reoriented horizontal vent tee reconnects to (run1, run2, branch)")

    # 3. Horizontal vent tee already aligned with want_dir is NOT rotated
    rotations[:] = []
    good_run1 = FakePipe(104, FakeXYZ(5.0, 5.0, 8.0), FakeXYZ(9.88, 5.0, 8.0))
    good_run2 = FakePipe(105, FakeXYZ(10.16, 5.0, 8.0), FakeXYZ(15.0, 5.0, 8.0))
    good_branch = FakePipe(106, FakeXYZ(10.0, 5.0, 4.0), FakeXYZ(10.0, 5.0, 7.8))
    good_tee = FakeTee(
        202,
        [
            (FakeXYZ(10.16, 5.0, 8.0), FakeXYZ(1.0, 0.0, 0.0)),
            (FakeXYZ(9.88, 5.0, 8.0), FakeXYZ(-1.0, 0.0, 0.0)),
            (FakeXYZ(10.0, 5.0, 7.8), FakeXYZ(0.0, 0.0, -1.0)),
        ],
    )
    elems[good_tee.Id] = good_tee
    good_tee._conns[0].ConnectTo(good_run2._conns[0])
    good_tee._conns[1].ConnectTo(good_run1._conns[1])
    good_tee._conns[2].ConnectTo(good_branch._conns[1])

    scope["_orient_vent_tee"](doc, good_tee, good_run1, good_run2, good_branch, want_dir, cal)
    check(rotations == []
          and good_tee._conns[0].IsConnectedTo(good_run2._conns[0])
          and good_tee._conns[1].IsConnectedTo(good_run1._conns[1])
          and good_tee._conns[2].IsConnectedTo(good_branch._conns[1]),
          "aligned horizontal vent tee is not rotated and stays connected")

    # 4. supply.setup() records resolved elbow and tee labels in notes
    sup_path = os.path.join(LIB_DIR, "adarestroom", "supply.py")
    sup_tree = ast.parse(io.open(sup_path, encoding="utf-8").read())
    setup_node = next(n for n in sup_tree.body if isinstance(n, ast.FunctionDef) and n.name == "setup")
    grp = types.SimpleNamespace(Elbows="E", Junctions="J", Transitions="T")
    msc = types.SimpleNamespace(DomesticColdWater="DCW", DomesticHotWater="DHW")
    real_import = builtins.__import__

    def fake_sup_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return types.SimpleNamespace(RoutingPreferenceRuleGroupType=grp, MEPSystemClassification=msc)
        if name == "Autodesk.Revit.DB.Plumbing":
            return types.SimpleNamespace(PipingSystemType=object)
        return real_import(name, globals, locals, fromlist, level)

    def fake_routing_part(_doc, ptype, group, _size):
        return "{0}:{1}".format(ptype, group)

    sup_scope = {
        "S": types.SimpleNamespace(KEYS=("cw", "hw")),
        "PRIMER": 0.5,
        "B": types.SimpleNamespace(_pipe_setup=lambda _d: (None, {"cw": 1, "hw": 2})),
        "DWV": types.SimpleNamespace(_name=lambda x: str(x), _sym_label=lambda x: "Fam:" + str(x)),
        "_routing_part": fake_routing_part,
        "__builtins__": dict(builtins.__dict__, __import__=fake_sup_import),
    }
    run_defs([setup_node], sup_path, sup_scope)
    notes = []
    plan = types.SimpleNamespace(
        runs=[("cw", (0, 0, 0), (1, 0, 0), 0.75, "sup_main"), ("hw", (0, 0, 0), (1, 0, 0), 0.5, "sup_main")],
        sizes={"cw": [(0.75, 0.7, 0.875)], "hw": [(0.5, 0.48, 0.625)]},
    )
    sup_scope["setup"](None, notes, plan, {"cw": "Uponor PEX", "hw": "Copper"})
    check(any('CW "Uponor PEX" routing parts: elbow = Fam:Uponor PEX:E, tee = Fam:Uponor PEX:J' in n for n in notes)
          and any('HW "Copper" routing parts: elbow = Fam:Copper:E, tee = Fam:Copper:J' in n for n in notes),
          "supply.setup records resolved elbow and tee labels once per water key in notes")


def test_stepped_water_reductions():
    from adarestroom import supplymath as S
    from adarestroom import catalog as C
    from adarestroom import plumbing as P

    check(S.step_chain(1.0, 0.5, P.AQUAPEX) == [1.0, 0.75, 0.5],
          "step_chain steps through every intermediate commercial AQUAPEX size")
    check(S.one_step_down(1.0, 0.5, P.AQUAPEX) == 0.75,
          "one_step_down reduces 1.0\" by a single commercial step to 0.75\"")

    wc_valve = C.WATER_CLOSETS[1]
    lav = C.LAVATORIES[0]
    # 1. AQUAPEX (0.5, 0.75, 1.0): 1" CW main feeding 1/2" lavatory + 1" WC
    fixtures_pex = [
        S.Fixture("lav1", {"cw": ((12.0, 2.0, 21.0), (12.0, -4.0)), "hw": ((18.0, 2.0, 21.0), (18.0, -4.0))},
                  lav.wsfu, lav.wsfu_h, {"cw": lav.cw, "hw": lav.hw}),
        S.Fixture("wc1", {"cw": ((60.0, 2.0, 20.0), (60.0, -4.0))},
                  5.0, 0.0, {"cw": wc_valve.cw}, valve=False),
    ]
    # 2. Copper sizes: flush-valve WC (1" branch, 10 WSFU -> 1-1/4" main) + 1/2" lavatory
    copper_sizes = [(nom, inside, inside + 0.125) for nom, inside in P.COPPER_L_ID]
    fixtures_valve = [
        S.Fixture("lav1", {"cw": ((12.0, 2.0, 21.0), (12.0, -4.0)), "hw": ((18.0, 2.0, 21.0), (18.0, -4.0))},
                  lav.wsfu, lav.wsfu_h, {"cw": lav.cw, "hw": lav.hw}),
        S.Fixture("wc1", {"cw": ((60.0, 2.0, 20.0), (60.0, -4.0))},
                  wc_valve.wsfu, wc_valve.wsfu_h, {"cw": wc_valve.cw}, valve=wc_valve.flush_valve),
    ]
    for label, fx_list, sizes in (("AQUAPEX", fixtures_pex, P.AQUAPEX), ("Copper valve", fixtures_valve, copper_sizes)):
        pl = S.plan(fx_list, -4.0, 96.0, 0.0, 84.0, sizes={"cw": sizes, "hw": sizes})
        noms = sorted(set(round(s[0], 6) for s in sizes))
        main_tees = [j for j in pl.joints if j[0] == "tee" and j[3] == "sup_main"]
        check(bool(main_tees), "{0}: plan emits at least one tee on sup_main".format(label))
        for _kind, _key, _at, _role, idx in main_tees:
            dias = [round(pl.runs[i][3], 6) for i in idx]
            top_idx = noms.index(max(dias))
            check(all(top_idx - noms.index(d) <= 1 for d in dias),
                  "{0}: sup_main tee drops at most one commercial size ({1})".format(label, dias))
        transitions = [j for j in pl.joints if j[0] == "transition"]
        check(bool(transitions), "{0}: at least one transition joint is emitted on the vertical drop".format(label))
        for _kind, _key, _at, _role, idx in transitions:
            d_in = round(pl.runs[idx[0]][3], 6)
            d_out = round(pl.runs[idx[1]][3], 6)
            check(noms.index(d_in) - noms.index(d_out) == 1,
                  "{0}: transition joint drops one commercial size ({1} -> {2})".format(label, d_in, d_out))
        check(S.clearance_errors(pl) == [], "{0}: stepped water network plan has no clearance errors".format(label))


def test_issue_markers_and_auto_wye():
    import io
    from odishared import mepbudget as MB

    # 1. dedupe_issues merges points < 3" (< 0.25 ft) apart and keeps distinct points separate
    issues = [
        {"pt": (1.0, 2.0, 3.0), "message": u"Clash A"},
        {"pt": (1.1, 2.0, 3.0), "message": u"Clash B"},
        {"pt": (1.1, 2.0, 3.0), "message": u"Clash A"},
        {"pt": (2.0, 2.0, 3.0), "message": u"Clash C"},
    ]
    groups = MB.dedupe_issues(issues)
    check(len(groups) == 2
          and groups[0]["messages"] == [u"Clash A", u"Clash B"]
          and groups[1]["messages"] == [u"Clash C"],
          "dedupe_issues merges points < 3\" apart and keeps distinct points separate")

    # 2. AST-test dwv.wye_family with family_name=None and a PipeType Junctions rule
    dwv_path = os.path.join(LIB_DIR, "adarestroom", "dwv.py")
    tree = ast.parse(io.open(dwv_path, encoding="utf-8").read())
    nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef)
             and n.name in ("_is_single_wye_name", "_rules", "wye_family")]

    class FakeFamilySymbol(object):
        def __init__(self, fam_name, eid):
            self.FamilyName = fam_name
            self.Family = types.SimpleNamespace(Id=eid, Name=fam_name)

    class FakeRPM(object):
        def __init__(self, rules_map):
            self.rules_map = rules_map

        def GetNumberOfRules(self, group):
            return len(self.rules_map.get(group, ()))

        def GetRule(self, group, idx):
            return types.SimpleNamespace(MEPPartId=self.rules_map[group][idx])

    double_sym = FakeFamilySymbol(u"PVC Double Wye - DWV", 10)
    single_sym = FakeFamilySymbol(u"PVC DWV 45 Wye", 11)
    fake_doc = types.SimpleNamespace(GetElement=lambda eid: {10: double_sym, 11: single_sym}.get(eid))
    ptype = types.SimpleNamespace(RoutingPreferenceManager=FakeRPM({"J": [10, 11]}))

    grp = types.SimpleNamespace(Junctions="J")
    real_import = builtins.__import__

    def fake_dwv_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return types.SimpleNamespace(FamilySymbol=FakeFamilySymbol, RoutingPreferenceRuleGroupType=grp)
        return real_import(name, globals, locals, fromlist, level)

    scope = {
        "FilteredElementCollector": lambda _d: types.SimpleNamespace(
            OfClass=lambda _c: types.SimpleNamespace(OfCategory=lambda _cat: [])
        ),
        "BuiltInCategory": types.SimpleNamespace(OST_PipeFitting=1),
        "B": types.SimpleNamespace(eid_val=int),
        "OOTB_WYE": u"Wye 45 Deg - PVC - Sch 40 - DWV",
        "_name": lambda _e: u"DWV - PVC",
        "os": os,
        "__builtins__": dict(builtins.__dict__, __import__=fake_dwv_import),
    }
    run_defs(nodes, dwv_path, scope)
    fam, fname = scope["wye_family"](fake_doc, None, None, [], family_name=None, ptype=ptype)
    check(fam is single_sym.Family and fname == u"PVC DWV 45 Wye",
          "wye_family auto-selects non-double wye from PipeType Routing Preferences")


def test_piperoute_45_dodge():
    from odishared import piperoute as PR
    from adarestroom import dwvmath as DW
    from adarestroom import supplymath as S
    from adarestroom import plumbing as P

    # 1. Water plenum double-45 dodge inside plenum_zone(96.0)
    z_plenum = PR.plenum_zone(96.0)
    obs_plenum = PR.Obstacle((36.0, -20.0, 116.0), (36.0, 20.0, 116.0), 3.0)
    res_plenum = PR.route_segment(
        (0.0, -4.0, 116.0), (72.0, -4.0, 116.0), 0.75, [obs_plenum],
        zone=z_plenum, service="water", insul_in=1.5
    )
    min_leg = PR.min_segment_45(0.75, "water")
    segs_ok = all(
        S.G._dist(res_plenum.points[i], res_plenum.points[i + 1]) >= min_leg - 1e-6
        for i in range(len(res_plenum.points) - 1)
    )
    check(res_plenum.dodged and res_plenum.clear and len(res_plenum.points) == 6
          and z_plenum.contains_polyline(res_plenum.points, pad=0.75 / 2.0 + 1.5) and segs_ok,
          "water plenum double-45 dodge stays in plenum_zone with all segments >= min_segment_45")

    # 2. Tight wall-core Zone blocks dodges outside the wall core
    z_wall = PR.Zone(a_min=0.0, a_max=72.0, p_min=-4.25, p_max=-0.75, z_min=46.5, z_max=49.5)
    obs_wall = PR.Obstacle((36.0, -10.0, 48.0), (36.0, 10.0, 48.0), 2.5)
    res_wall = PR.route_segment(
        (2.0, -2.5, 48.0), (70.0, -2.5, 48.0), 0.5, [obs_wall],
        zone=z_wall, service="water", insul_in=0.0
    )
    check(not res_wall.clear and not res_wall.dodged and res_wall.clash_pt is not None,
          "tight wall-core Zone blocks dodges outside the core and reports clash_pt")

    # 3. Below-slab 3" DWV main dodge via dwvmath.dodge_below_slab
    z_slab = PR.below_slab_zone(0.0, 120.0, -20.0, 20.0)
    obs_slab = PR.Obstacle((60.0, -2.5, -20.0), (60.0, -2.5, 0.0), 3.0)
    res_dwv = DW.dodge_below_slab(
        (6.0, -2.5, -12.0), (114.0, -2.5, -14.25), 3.0, 0.25, [obs_slab], z_slab
    )
    pts = res_dwv.points
    strictly_falling = all(pts[i + 1][2] < pts[i][2] - 1e-6 for i in range(len(pts) - 1))
    below_cover = all(pt[2] < -6.0 for pt in pts)
    horiz_only = res_dwv.axis in ("+a", "-a", "+p", "-p", "+perp", "-perp")
    check(res_dwv.dodged and res_dwv.clear and res_dwv.slope_ok
          and horiz_only and strictly_falling and below_cover,
          "below-slab 3\" DWV dodge uses horizontal-only detour, strictly falling Z, and stays below -6\"")

    # 4. supplymath.apply_45_dodges on clashing horizontal CW main run -> clearance_errors == []
    pl = S.Plan(sizes={"cw": P.AQUAPEX, "hw": P.AQUAPEX})
    r_pre = pl.run("cw", (-12.0, -4.0, 116.0), (0.0, -4.0, 116.0), 0.75, "sup_main")
    r_drop0 = pl.run("cw", (0.0, -4.0, 116.0), (0.0, -4.0, 21.0), 0.5, "sup_branch")
    r_main = pl.run("cw", (0.0, -4.0, 116.0), (60.0, -4.0, 116.0), 0.75, "sup_main")
    r_drop1 = pl.run("cw", (60.0, -4.0, 116.0), (60.0, -4.0, 21.0), 0.5, "sup_branch")
    pl.joint("tee", "cw", (0.0, -4.0, 116.0), "sup_main", (r_pre, r_main, r_drop0))
    pl.joint("elbow", "cw", (60.0, -4.0, 116.0), "sup_main", (r_main, r_drop1))
    obs_cw = PR.Obstacle((30.0, -20.0, 116.0), (30.0, 20.0, 116.0), 2.0)
    out = S.apply_45_dodges(pl, [obs_cw], z_plenum)
    check(out["dodged"] == 1 and out["unresolved"] == [] and S.clearance_errors(pl) == [],
          "supplymath.apply_45_dodges resolves clashing CW main with zero clearance_errors")


def test_rebuild_fixes_and_defaults():
    """Regression checks for DWV wye spacing, water overspeed fallback, HVAC elbow rise, and persisted system defaults."""
    from adarestroom import supplymath as S
    from adarestroom import hvacmath as H
    from adarestroom import mepbudget as MB

    # a) DWV fd1 / wc1 wye spacing (dwvmath.plan)
    dwv_fx = [
        _fx("wc1", "floor", (18.0, 12.0, 0.0), (18.0, -2.5), 3.0, 2.0, 4.0, 17.0, wc=True),
        _fx("fd1", "fd", (18.0, 42.0, 0.0), (18.0, -2.5), 2.0, 1.5, 2.0, 0.0),
    ]
    res = DW.plan(dwv_fx, DW.Options(a_lo=0.0, a_hi=84.0, p_main=-2.5, outlet="hi"))
    fd_it = next(it for it in res["fixtures"] if it["fx"]["key"] == "fd1")
    m = res["main"]
    wye_need = DW.wye_l1(m) + DW.wye_l2(m) + 1.0 - 1e-6
    wye_seq = res["main_wyes"] + [{"wa": res["co_W"][0]}]
    wyes_clear = all((wye_seq[i + 1]["wa"] - wye_seq[i]["wa"]) >= wye_need for i in range(len(wye_seq) - 1))
    fd_arm_ok = bool(fd_it["arms"]) and all(arm["len"] <= DW.trap_arm_max(2.0) + 1e-6 for arm in fd_it["arms"])
    check(res["ok"] is True and not DW.build_errors(res),
          "dwvmath.plan resolves fd1/wc1 cleanly without build errors")
    check(abs(fd_it["stack"][0] - 18.0) >= 3.0,
          "dwvmath.plan relocates fd1 stack away from wc1 at 18.0\"")
    check(wyes_clear,
          "dwvmath.plan spaces all main wyes plus co_W by at least wye_l1 + wye_l2 + 1.0\"")
    check(fd_arm_ok,
          "dwvmath.plan keeps fd1 trap arm length within trap_arm_max(2.0)")

    # b) Water sizing max-diameter fallback + warning (supplymath)
    wc = S.Fixture("wc1", {"cw": ((18.0, 2.0, 12.0), (18.0, -2.5))}, 10.0, 0.0, {"cw": 1.0}, valve=True)
    small_pex = [s for s in P.AQUAPEX if s[0] <= 1.0 + 1e-6]
    raised_overspeed = False
    try:
        S.size_main("cw", [wc], small_pex)
    except ValueError:
        raised_overspeed = True
    check(raised_overspeed,
          "supplymath.size_main with default allow_overspeed=False still raises ValueError on overspeed")

    pl_sup = S.plan([wc], -2.5, 96.0, 0.0, 84.0, sizes={"cw": small_pex, "hw": small_pex})
    cw_mains = [r for r in pl_sup.runs if r[0] == "cw" and r[4] == "sup_main"]
    cw_warns = [w for w in pl_sup.warnings if w.get("key") == "cw"]
    check(not pl_sup.problems and not S.clearance_errors(pl_sup),
          "supplymath.plan succeeds with no problems or clearance errors under 1\" max pipe cap")
    check(bool(cw_mains) and all(abs(r[3] - 1.0) < 1e-6 for r in cw_mains),
          "supplymath.plan sizes flush-valve CW main at max available 1.0\"")
    check(
        len(cw_warns) == 1
        and cw_warns[0].get("pt") == pl_sup.feed["cw"]
        and '1"' in cw_warns[0].get("message", "")
        and "fps" in cw_warns[0].get("message", "")
        and any("WARNING:" in ln and '1"' in ln and "fps" in ln for ln in pl_sup.lines),
        "supplymath.plan records CW max-diameter velocity warning at pl.feed['cw'] and in pl.lines"
    )

    # c) HVAC vertical elbow clearance (hvacmath.plan)
    hi_terms = [
        {"key": "ex_hi", "kind": "exhaust", "pt": (24.0, 40.0, 103.0), "cfm": 70.0, "dia": 6.0},
        {"key": "sup_hi", "kind": "supply", "pt": (60.0, 40.0, 103.0), "cfm": 200.0, "dia": 8.0},
    ]
    pl_hi = H.plan(hi_terms, 96.0, -2.5, 0.0, 84.0, 84.0)
    ex_vert = next((r for r in pl_hi.runs if r[0] == "exhaust" and abs(r[1][0] - r[2][0]) < 1e-6 and abs(r[1][1] - r[2][1]) < 1e-6), None)
    sup_vert = next((r for r in pl_hi.runs if r[0] == "supply" and abs(r[1][0] - r[2][0]) < 1e-6 and abs(r[1][1] - r[2][1]) < 1e-6), None)
    check(ex_vert is not None and ex_vert[2][2] >= 103.0 + 1.5 * 6.0 + 2.0 - 1e-6,
          "hvacmath.plan raises 6\" exhaust vertical riser at z=103\" to >= 114.0\"")
    check(sup_vert is not None and sup_vert[2][2] >= 103.0 + 1.5 * 8.0 + 2.0 - 1e-6,
          "hvacmath.plan raises 8\" supply vertical riser at z=103\" to >= 117.0\"")
    check(not pl_hi.problems and not H.clearance_errors(pl_hi),
          "hvacmath.plan high ceiling terminal routing has no problems or clearance_errors")

    pl_std = H.plan([{"key": "ex_std", "kind": "exhaust", "pt": (24.0, 40.0, 96.0), "cfm": 70.0, "dia": 6.0}],
                    96.0, -2.5, 0.0, 84.0, 84.0)
    duct_band = MB.plan_bands(96.0)["duct"]
    std_horiz = [r for r in pl_std.runs if abs(r[1][2] - r[2][2]) < 1e-6]
    check(
        bool(std_horiz)
        and abs(duct_band["center"] - 109.5) < 1e-6
        and abs(std_horiz[0][1][2] - duct_band["center"]) < 1e-6
        and duct_band["lo"] - 1e-6 <= std_horiz[0][1][2] <= duct_band["hi"] + 1e-6,
        "hvacmath.plan keeps z=96.0\" dia=6.0\" inside MB.plan_bands(96.0)['duct'] (109.5\")"
    )

    # d) Persist & reuse default systems (app.py & createtab.py)
    ada_dir = os.path.join(LIB_DIR, "adarestroom")
    app_tree = ast.parse(io.open(os.path.join(ada_dir, "app.py"), encoding="utf-8").read())
    create_tree = ast.parse(io.open(os.path.join(ada_dir, "createtab.py"), encoding="utf-8").read())

    def _find_method(tree, name):
        for n in ast.walk(tree):
            if isinstance(n, ast.FunctionDef) and n.name == name:
                return n
        return None

    def _calls_name(fn_node, name):
        if fn_node is None:
            return False
        for n in ast.walk(fn_node):
            if isinstance(n, ast.Call):
                fn = n.func
                cname = fn.attr if isinstance(fn, ast.Attribute) else getattr(fn, "id", None)
                if cname == name:
                    return True
        return False

    start_edit_fn = _find_method(create_tree, "start_edit")

    sys_keys_node = next(
        (n.value for n in create_tree.body
         if isinstance(n, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "SYSTEM_DEFAULT_KEYS" for t in n.targets)),
        None,
    )
    sys_keys = []
    if isinstance(sys_keys_node, (ast.Tuple, ast.List)):
        for elt in sys_keys_node.elts:
            val = const(elt)
            if val is not None:
                sys_keys.append(val)
    has_sys_ref = start_edit_fn is not None and any(
        isinstance(n, ast.Name) and n.id == "SYSTEM_DEFAULT_KEYS" for n in ast.walk(start_edit_fn)
    )
    check(
        {"cw_pipe_type", "hw_pipe_type", "dwv_pipe_type", "duct_type"}.issubset(set(sys_keys)) and has_sys_ref,
        "createtab.py SYSTEM_DEFAULT_KEYS includes cw/hw/dwv/duct defaults and start_edit references it"
    )


def test_mep_null_box_vent_reconnect_and_hvac_elbow():
    """Regression checks for mepclash null bounding boxes, dwv vent tee _join + vrise cap, and hvac elbow rule."""
    import math

    def _find_fn(tree, name):
        for n in tree.body:
            if isinstance(n, ast.FunctionDef) and n.name == name:
                return n
        return None

    def _attr_pairs(node):
        out = set()
        for n in ast.walk(node):
            if isinstance(n, ast.Attribute) and isinstance(n.value, ast.Name):
                out.add((n.value.id, n.attr))
        return out

    def _call_names(node):
        names = []
        for n in ast.walk(node):
            if isinstance(n, ast.Call):
                fn = n.func
                cname = fn.attr if isinstance(fn, ast.Attribute) else getattr(fn, "id", None)
                if cname:
                    names.append((cname, getattr(n, "lineno", 0)))
        return names

    def _is_none_const(node):
        if hasattr(ast, "Constant"):
            return isinstance(node, ast.Constant) and node.value is None
        return isinstance(node, ast.Name) and node.id == "None"

    def _str_val(node):
        val = const(node)
        return val if isinstance(val, type(u"")) or isinstance(val, str) else None

    def _is_is_none_check(test, var_name):
        return (
            isinstance(test, ast.Compare)
            and isinstance(test.left, ast.Name)
            and test.left.id == var_name
            and len(test.ops) == 1
            and isinstance(test.ops[0], ast.Is)
            and len(test.comparators) == 1
            and _is_none_const(test.comparators[0])
        )

    def _is_is_not_none_check(test, var_name):
        return (
            isinstance(test, ast.Compare)
            and isinstance(test.left, ast.Name)
            and test.left.id == var_name
            and len(test.ops) == 1
            and isinstance(test.ops[0], ast.IsNot)
            and len(test.comparators) == 1
            and _is_none_const(test.comparators[0])
        )

    # a) odishared/mepclash.py null bounding boxes
    mc_path = os.path.join(LIB_DIR, "odishared", "mepclash.py")
    mc_tree = ast.parse(io.open(mc_path, encoding="utf-8").read())
    mc_nodes = [n for n in mc_tree.body if isinstance(n, ast.FunctionDef) and n.name in ("_eid_val", "_point", "_box")]

    class DummyXYZ(object):
        def __init__(self, x, y, z):
            self.X, self.Y, self.Z = float(x), float(y), float(z)

    class DummyTransform(object):
        def Multiply(self, other):
            return self

        def OfPoint(self, p):
            return p

    DummyTransform.Identity = DummyTransform()
    mc_scope = {"XYZ": DummyXYZ, "Transform": DummyTransform}
    run_defs(mc_nodes, mc_path, mc_scope)

    null_elem = types.SimpleNamespace(get_BoundingBox=lambda _v: None)
    null_err = None
    null_res = "sentinel"
    try:
        null_res = mc_scope["_box"](null_elem, DummyTransform.Identity)
    except Exception as ex:
        null_err = ex
    check(null_err is None and null_res is None,
          "mepclash._box returns None for element with null get_BoundingBox(None) without raising")

    valid_bb = types.SimpleNamespace(
        Min=DummyXYZ(1.0, 2.0, 3.0),
        Max=DummyXYZ(4.0, 5.0, 6.0),
        Transform=DummyTransform.Identity,
    )
    valid_elem = types.SimpleNamespace(get_BoundingBox=lambda _v: valid_bb)
    check(mc_scope["_box"](valid_elem, DummyTransform.Identity) == ((1.0, 2.0, 3.0), (4.0, 5.0, 6.0)),
          "mepclash._box still computes (min, max) tuple for valid BoundingBoxXYZ")

    all_box_calls = [name for name, _ln in _call_names(mc_tree) if name == "_box"]
    check(len(all_box_calls) == 5,
          "mepclash.py has 5 _box() call sites (found {0})".format(len(all_box_calls)))

    def _has_box_continue_guard(fn_node, var_name):
        guarded = 0
        for parent in ast.walk(fn_node):
            body = getattr(parent, "body", None)
            if not isinstance(body, list):
                continue
            for idx, stmt in enumerate(body[:-1]):
                if (isinstance(stmt, ast.Assign)
                        and len(stmt.targets) == 1
                        and isinstance(stmt.targets[0], ast.Name)
                        and stmt.targets[0].id == var_name
                        and isinstance(stmt.value, ast.Call)
                        and getattr(stmt.value.func, "id", None) == "_box"):
                    nxt = body[idx + 1]
                    if (isinstance(nxt, ast.If)
                            and _is_is_none_check(nxt.test, var_name)
                            and len(nxt.body) == 1
                            and isinstance(nxt.body[0], ast.Continue)):
                        guarded += 1
        return guarded

    curve_pairs_fn = _find_fn(mc_tree, "_check_curve_pairs")
    obstacle_checks_fn = _find_fn(mc_tree, "_obstacle_checks")
    check_detailed_fn = _find_fn(mc_tree, "check_detailed")
    det_has_not_none = any(
        isinstance(n, ast.If) and _is_is_not_none_check(n.test, "box")
        for n in ast.walk(check_detailed_fn)
    )
    det_has_none_cont = any(
        isinstance(n, ast.If) and _is_is_none_check(n.test, "box")
        and len(n.body) == 1 and isinstance(n.body[0], ast.Continue)
        for n in ast.walk(check_detailed_fn)
    )
    check(
        _has_box_continue_guard(curve_pairs_fn, "box") == 1
        and _has_box_continue_guard(obstacle_checks_fn, "other_box") == 3
        and det_has_not_none
        and det_has_none_cont,
        "all 5 _box() call sites in mepclash.py guard against None"
    )

    # b) adarestroom/dwv.py _orient_vent_tee + vrise tie-in cap
    dwv_path = os.path.join(LIB_DIR, "adarestroom", "dwv.py")
    dwv_tree = ast.parse(io.open(dwv_path, encoding="utf-8").read())
    orient_fn = _find_fn(dwv_tree, "_orient_vent_tee")
    rotate_lines = [
        getattr(n, "lineno", 0)
        for n in ast.walk(orient_fn)
        if isinstance(n, ast.Call)
        and isinstance(n.func, ast.Attribute)
        and n.func.attr == "RotateElement"
    ]
    conn_lines = [ln for name, ln in _call_names(orient_fn) if name == "_connectors"]
    refs_join_str = any(_str_val(n) == "_join" for n in ast.walk(orient_fn))
    calls_join_fn = any(name == "join_fn" for name, _ln in _call_names(orient_fn))
    check(
        bool(rotate_lines) and any(ln > rotate_lines[0] for ln in conn_lines)
        and refs_join_str and calls_join_fn,
        "dwv._orient_vent_tee re-fetches _connectors after RotateElement and wires _join for non-coincident pipes"
    )

    # Runtime verification with FakeTee asymmetric connectors shifted by 0.04 ft and strict ConnectTo
    class FakeXYZ(object):
        def __init__(self, x, y, z):
            self.X, self.Y, self.Z = float(x), float(y), float(z)

        def Add(self, other):
            return FakeXYZ(self.X + other.X, self.Y + other.Y, self.Z + other.Z)

        def Subtract(self, other):
            return FakeXYZ(self.X - other.X, self.Y - other.Y, self.Z - other.Z)

        def Multiply(self, s):
            return FakeXYZ(self.X * s, self.Y * s, self.Z * s)

        def DotProduct(self, other):
            return self.X * other.X + self.Y * other.Y + self.Z * other.Z

        def CrossProduct(self, other):
            return FakeXYZ(
                self.Y * other.Z - self.Z * other.Y,
                self.Z * other.X - self.X * other.Z,
                self.X * other.Y - self.Y * other.X,
            )

        def GetLength(self):
            return math.sqrt(self.X * self.X + self.Y * self.Y + self.Z * self.Z)

        def Normalize(self):
            n = self.GetLength()
            return FakeXYZ(self.X / n, self.Y / n, self.Z / n) if n > 1e-12 else FakeXYZ(0.0, 0.0, 0.0)

        def DistanceTo(self, other):
            return self.Subtract(other).GetLength()

    class FakeCoordSys(object):
        def __init__(self, basis_z):
            self.BasisZ = basis_z

    class StrictFakeConnector(object):
        def __init__(self, owner, origin, basis_z):
            self.Owner = owner
            self.Origin = origin
            self.CoordinateSystem = FakeCoordSys(basis_z)
            self.AllRefs = []

        @property
        def IsConnected(self):
            return bool(self.AllRefs)

        def IsConnectedTo(self, other):
            return other in self.AllRefs

        def ConnectTo(self, other):
            if self.Origin.DistanceTo(other.Origin) > 1e-4:
                raise RuntimeError("Connectors are not coincident")
            if other not in self.AllRefs:
                self.AllRefs.append(other)
            if self not in other.AllRefs:
                other.AllRefs.append(self)

        def DisconnectFrom(self, other):
            if other in self.AllRefs:
                self.AllRefs.remove(other)
            if self in other.AllRefs:
                other.AllRefs.remove(self)

    class FakeCM(object):
        def __init__(self, conns):
            self.Connectors = conns

    class FakeMEPModel(object):
        def __init__(self, conns):
            self.ConnectorManager = FakeCM(conns)

    class FakeLine(object):
        def __init__(self, p0, p1):
            self.p0, self.p1 = p0, p1

        def GetEndPoint(self, idx):
            return self.p0 if idx == 0 else self.p1

        @staticmethod
        def CreateBound(p0, p1):
            return FakeLine(p0, p1)

    class FakePipe(object):
        def __init__(self, eid, p0, p1):
            self.Id = eid
            d = p1.Subtract(p0).Normalize()
            self._conns = [
                StrictFakeConnector(self, p0, d.Multiply(-1.0)),
                StrictFakeConnector(self, p1, d),
            ]
            self.ConnectorManager = FakeCM(self._conns)
            pipe_ref = self

            class _Loc(object):
                def __init__(self, crv):
                    self._curve = crv

                @property
                def Curve(self):
                    return self._curve

                @Curve.setter
                def Curve(self, new_crv):
                    self._curve = new_crv
                    pipe_ref._conns[0].Origin = new_crv.GetEndPoint(0)
                    pipe_ref._conns[1].Origin = new_crv.GetEndPoint(1)

            self.Location = _Loc(FakeLine(p0, p1))

    class FakeTee(object):
        def __init__(self, eid, specs):
            self.Id = eid
            self._conns = [StrictFakeConnector(self, o, z) for o, z in specs]
            self.MEPModel = FakeMEPModel(self._conns)
            self.HandOrientation = FakeXYZ(1.0, 0.0, 0.0)
            self.FacingOrientation = FakeXYZ(0.0, 1.0, 0.0)

    def _rot(v, u, ang):
        c, s = math.cos(ang), math.sin(ang)
        uv = u.DotProduct(v)
        return v.Multiply(c).Add(u.CrossProduct(v).Multiply(s)).Add(u.Multiply(uv * (1.0 - c)))

    elems = {}

    class FakeTransformUtils(object):
        @staticmethod
        def RotateElement(_doc, eid, axis, angle):
            el = elems[eid]
            u = axis.p1.Subtract(axis.p0).Normalize()
            for c in el._conns:
                c.Origin = axis.p0.Add(_rot(c.Origin.Subtract(axis.p0), u, angle))
                c.CoordinateSystem.BasisZ = _rot(c.CoordinateSystem.BasisZ, u, angle).Normalize()
            el.HandOrientation = _rot(el.HandOrientation, u, angle).Normalize()
            el.FacingOrientation = _rot(el.FacingOrientation, u, angle).Normalize()

    wanted = ("_connectors", "_near", "_tee_geometry", "_calibrate_tee", "_tee_sweep_dir", "_orient_vent_tee", "_join")
    dwv_nodes = [n for n in dwv_tree.body if isinstance(n, ast.FunctionDef) and n.name in wanted]
    dwv_scope = {
        "math": math,
        "IN": 1.0 / 12.0,
        "Line": FakeLine,
        "ElementTransformUtils": FakeTransformUtils,
    }
    run_defs(dwv_nodes, dwv_path, dwv_scope)

    drain_tee = FakeTee(10, [
        (FakeXYZ(0.0, 0.0, -0.16), FakeXYZ(0.0, 0.0, -1.0)),
        (FakeXYZ(0.0, 0.0, 0.12), FakeXYZ(0.0, 0.0, 1.0)),
        (FakeXYZ(0.15, 0.0, 0.0), FakeXYZ(1.0, 0.0, 0.0)),
    ])
    cal = dwv_scope["_calibrate_tee"]([(drain_tee, FakeXYZ(0.0, 0.0, -1.0))])
    doc = types.SimpleNamespace(Regenerate=lambda: None)
    run1 = FakePipe(101, FakeXYZ(5.0, 5.0, 8.0), FakeXYZ(9.84, 5.0, 8.0))
    run2 = FakePipe(102, FakeXYZ(10.12, 5.0, 8.0), FakeXYZ(15.0, 5.0, 8.0))
    branch = FakePipe(103, FakeXYZ(10.0, 5.0, 4.0), FakeXYZ(10.0, 5.0, 7.8))
    asym_tee = FakeTee(201, [
        (FakeXYZ(9.84, 5.0, 8.0), FakeXYZ(-1.0, 0.0, 0.0)),
        (FakeXYZ(10.12, 5.0, 8.0), FakeXYZ(1.0, 0.0, 0.0)),
        (FakeXYZ(10.0, 5.0, 7.8), FakeXYZ(0.0, 0.0, -1.0)),
    ])
    elems[asym_tee.Id] = asym_tee
    asym_tee._conns[0].ConnectTo(run1._conns[1])
    asym_tee._conns[1].ConnectTo(run2._conns[0])
    asym_tee._conns[2].ConnectTo(branch._conns[1])

    vent_notes = []
    dwv_scope["_orient_vent_tee"](doc, asym_tee, run1, run2, branch, FakeXYZ(1.0, 0.0, 0.0), cal, vent_notes)
    check(
        vent_notes == []
        and asym_tee._conns[0].IsConnectedTo(run2._conns[0])
        and asym_tee._conns[1].IsConnectedTo(run1._conns[1])
        and asym_tee._conns[2].IsConnectedTo(branch._conns[1])
        and run1._conns[1].Origin.DistanceTo(asym_tee._conns[1].Origin) < 1e-6
        and run2._conns[0].Origin.DistanceTo(asym_tee._conns[0].Origin) < 1e-6,
        "dwv._orient_vent_tee with _join reconnects 0.04 ft shifted asymmetric tee pipes with no warning note"
    )

    build_row_dwv = _find_fn(dwv_tree, "build_row")
    vrise_lines = [
        getattr(n, "lineno", 0)
        for n in ast.walk(build_row_dwv)
        if isinstance(n, ast.Assign)
        and any(isinstance(t, ast.Name) and t.id == "vrise" for t in n.targets)
    ]
    vent_tie_if = next(
        (n for n in ast.walk(build_row_dwv)
         if isinstance(n, ast.If)
         and isinstance(n.test, ast.Call)
         and isinstance(n.test.func, ast.Attribute)
         and isinstance(n.test.func.value, ast.Name)
         and n.test.func.value.id == "ties"
         and n.test.func.attr == "get"
         and len(n.test.args) == 1
         and _str_val(n.test.args[0]) == "vent"
         and getattr(n, "lineno", 0) < vrise_lines[0]),
        None,
    )
    caps_rise_top = vent_tie_if is not None and any(
        isinstance(n, ast.Compare)
        and any(isinstance(op, ast.Lt) for op in n.ops)
        and any(isinstance(c, ast.Name) and c.id == "rise_top_z" for c in n.comparators)
        for n in ast.walk(vent_tie_if)
    ) and any(
        isinstance(n, ast.Assign)
        and any(isinstance(t, ast.Name) and t.id == "rise_top_z" for t in n.targets)
        for n in ast.walk(vent_tie_if)
    )
    check(bool(vrise_lines) and caps_rise_top,
          "dwv.build_row caps rise_top_z from ties.get('vent') (t_apz[2] < rise_top_z) before creating vrise")

    # c) adarestroom/hvac.py _has_elbow_rule & _sorted_duct_types
    hvac_path = os.path.join(LIB_DIR, "adarestroom", "hvac.py")
    hvac_tree = ast.parse(io.open(hvac_path, encoding="utf-8").read())
    has_elbow_fn = _find_fn(hvac_tree, "_has_elbow_rule")
    sorted_dt_fn = _find_fn(hvac_tree, "_sorted_duct_types")
    build_row_hvac = _find_fn(hvac_tree, "build_row")

    elbow_attrs = _attr_pairs(has_elbow_fn)
    check(
        ("RoutingPreferenceRuleGroupType", "Elbows") in elbow_attrs
        and ("ElementId", "InvalidElementId") in elbow_attrs,
        "hvac._has_elbow_rule checks RoutingPreferenceRuleGroupType.Elbows and ElementId.InvalidElementId"
    )
    check(
        any(name == "_has_elbow_rule" for name, _ln in _call_names(sorted_dt_fn)),
        "hvac._sorted_duct_types calls _has_elbow_rule"
    )

    elbow_try_handler = None
    for n in ast.walk(build_row_hvac):
        if isinstance(n, getattr(ast, "Try", None) or ast.TryExcept) and any(name == "NewElbowFitting" for name, _ln in _call_names(n)):
            if n.handlers:
                elbow_try_handler = n.handlers[0]
                break
    handler_calls = set(name for name, _ln in _call_names(elbow_try_handler)) if elbow_try_handler else set()
    handler_strs = [
        _str_val(n)
        for n in (ast.walk(elbow_try_handler) if elbow_try_handler else ())
        if _str_val(n) is not None
    ]
    check(
        elbow_try_handler is not None
        and "elem_name" in handler_calls
        and "_has_elbow_rule" in handler_calls
        and any("no elbow family in Routing Preferences" in str(s) for s in handler_strs),
        "hvac.build_row reports active DuctType name and 'no elbow family in Routing Preferences' on NewElbowFitting failure"
    )

    # Functional ranking check on extracted _has_elbow_rule / _sorted_duct_types / pick_duct_type
    hvac_nodes = [
        n for n in hvac_tree.body
        if isinstance(n, ast.FunctionDef)
        and n.name in ("_is_round_duct_type", "_has_elbow_rule", "_sorted_duct_types", "pick_duct_type")
    ]
    fake_rpm_no_elbow = types.SimpleNamespace(
        GetNumberOfRules=lambda _g: 1,
        GetRule=lambda _g, _i: types.SimpleNamespace(MEPPartId=-1),
    )
    fake_rpm_with_elbow = types.SimpleNamespace(
        GetNumberOfRules=lambda _g: 1,
        GetRule=lambda _g, _i: types.SimpleNamespace(MEPPartId=42),
    )
    dt_no_elbow = types.SimpleNamespace(Name=u"Round - No Elbows", Shape="Round", RoutingPreferenceManager=fake_rpm_no_elbow)
    dt_with_elbow = types.SimpleNamespace(Name=u"Round - With Elbows", Shape="Round", RoutingPreferenceManager=fake_rpm_with_elbow)
    dt_rect = types.SimpleNamespace(Name=u"Rect - With Elbows", Shape="Rectangular", RoutingPreferenceManager=fake_rpm_with_elbow)
    hvac_scope = {
        "ConnectorProfileType": types.SimpleNamespace(Round="Round"),
        "RoutingPreferenceRuleGroupType": types.SimpleNamespace(Elbows="Elbows"),
        "ElementId": types.SimpleNamespace(InvalidElementId=-1),
        "DuctType": object,
        "FilteredElementCollector": lambda _d: types.SimpleNamespace(
            OfClass=lambda _c: [dt_no_elbow, dt_rect, dt_with_elbow]
        ),
        "B": types.SimpleNamespace(elem_name=lambda e: e.Name),
    }
    run_defs(hvac_nodes, hvac_path, hvac_scope)
    picked_dt = hvac_scope["pick_duct_type"](None)
    check(
        not hvac_scope["_has_elbow_rule"](None, dt_no_elbow)
        and hvac_scope["_has_elbow_rule"](None, dt_with_elbow)
        and picked_dt is dt_with_elbow,
        "hvac.pick_duct_type prefers round DuctType with an elbow routing rule over one without"
    )


def test_clean_new_build_systemic_fixes():
    """Regression checks for clean-new-build systemic fixes:
    (a) mepclash._obstacle_checks new_ids self-clash suppression vs host/link clashes;
    (b) dwv._orient_vent_tee sloped-run orthogonal rotation, auto-reducer MoveElement, and setup_system fallback;
    (c) supply._water_type fallback and createtab._default_pipe_index;
    (d) elecmath ceiling conduit riser height and elec._draw_conduit_trial elbow riser_owner_map exemption.
    """
    import math

    def _find_fn(tree, name):
        for n in tree.body:
            if isinstance(n, ast.FunctionDef) and n.name == name:
                return n
        return None

    # -----------------------------------------------------------------------
    # (a) odishared/mepclash.py internal new_ids suppression vs host / link
    # -----------------------------------------------------------------------
    mc_path = os.path.join(LIB_DIR, "odishared", "mepclash.py")
    mc_tree = ast.parse(io.open(mc_path, encoding="utf-8").read())
    obs_fn = _find_fn(mc_tree, "_obstacle_checks")
    host_new_id_guards = [
        n for n in ast.walk(obs_fn)
        if isinstance(n, ast.If)
        and any(isinstance(x, ast.Name) and x.id == "host" for x in ast.walk(n.test))
        and any(isinstance(x, ast.Name) and x.id == "new_ids" for x in ast.walk(n.test))
    ]
    check(len(host_new_id_guards) >= 3,
          "mepclash._obstacle_checks guards host new_ids self-clashes across obstacle, curve, and housing loops")

    mc_wanted = ("_eid_val", "_boxes_near", "_box_gap", "_boxes_midpoint", "_issue", "_shares_fitting", "_obstacle_checks")
    mc_nodes = [n for n in mc_tree.body if isinstance(n, ast.FunctionDef) and n.name in mc_wanted]

    class MockCat(object):
        def __init__(self, cid, name):
            self.Id = cid
            self.Name = name

    class MockElem(object):
        IsPlaceholder = False

        def __init__(self, eid, cat_id, box, cat_name=u"Pipe Fitting"):
            self.Id = types.SimpleNamespace(IntegerValue=eid)
            self.Category = MockCat(cat_id, cat_name)
            self.box = box

    class MockPipe(MockElem):
        pass

    class MockDuct(MockElem):
        pass

    class MockConduit(MockElem):
        pass

    class MockDoc(object):
        def __init__(self, elements):
            self.elements = list(elements)

    class MockCollector(object):
        def __init__(self, doc):
            self._elems = list(doc.elements)

        def OfCategory(self, cat):
            self._elems = [e for e in self._elems if e.Category.Id == cat]
            return self

        def OfClass(self, cls):
            self._elems = [e for e in self._elems if isinstance(e, cls)]
            return self

        def WhereElementIsNotElementType(self):
            return self

        def __iter__(self):
            return iter(self._elems)

    bic = types.SimpleNamespace(
        OST_PipeFitting=10,
        OST_PipeAccessory=11,
        OST_DuctCurves=12,
        OST_Conduit=13,
        OST_DuctInsulations=14,
        OST_StructuralFraming=15,
    )
    mc_scope = {
        "BuiltInCategory": bic,
        "OBSTACLES": (bic.OST_PipeFitting, bic.OST_PipeAccessory, bic.OST_DuctCurves, bic.OST_Conduit, bic.OST_StructuralFraming),
        "_CURVE_OBSTACLE_CATS": (bic.OST_DuctCurves, bic.OST_Conduit),
        "_INSULATED_OBSTACLE_CATS": (bic.OST_PipeAccessory,),
        "HOUSING_CATEGORIES": (),
        "GAP": 0.25 / 12.0,
        "Pipe": MockPipe,
        "Duct": MockDuct,
        "Conduit": MockConduit,
        "FilteredElementCollector": MockCollector,
        "_box": lambda elem, _tr: elem.box,
        "_insulation": lambda _d, _e: 0.0,
        "_curve_pad": lambda _d, _e, _nh, _mi: 0.0,
        "_connected_ids": lambda _e: ({}, {}),
        "_cat_name": lambda e: e.Category.Name,
        "_curve_kind": lambda _e: u"pipe",
        "_is_round_duct": lambda _e: True,
    }
    run_defs(mc_nodes, mc_path, mc_scope)

    fit_a = MockElem(101, bic.OST_PipeFitting, ((0.0, 0.0, 0.0), (1.0, 1.0, 1.0)), u"Pipe Fittings")
    fit_b = MockElem(102, bic.OST_PipeFitting, ((0.5, 0.0, 0.0), (1.5, 1.0, 1.0)), u"Pipe Fittings")
    new_ids = set([101, 102])
    box_items = [
        {"elem": fit_a, "id": 101, "label": u"fitting", "box": fit_a.box, "pad": 0.0,
         "refs": ({}, {}), "direct": {}, "is_round_curve": False},
        {"elem": fit_b, "id": 102, "label": u"fitting", "box": fit_b.box, "pad": 0.0,
         "refs": ({}, {}), "direct": {}, "is_round_curve": False},
    ]

    host_only_doc = MockDoc([fit_a, fit_b])
    internal_issues = mc_scope["_obstacle_checks"](
        host_only_doc, box_items, new_ids, set(), [(host_only_doc, None, u"host")], 0.0
    )
    check(len(internal_issues) == 0,
          "mepclash._obstacle_checks suppresses self-clashes between two new_ids fittings in host")

    existing_beam = MockElem(201, bic.OST_StructuralFraming, ((0.2, 0.0, 0.0), (0.8, 1.0, 1.0)), u"Structural Framing")
    host_with_obs = MockDoc([fit_a, fit_b, existing_beam])
    host_issues = mc_scope["_obstacle_checks"](
        host_with_obs, box_items, new_ids, set(), [(host_with_obs, None, u"host")], 0.0
    )
    hit = [(i["other_id"], i["source"]) for i in host_issues]
    check((201, u"host") in hit and not new_ids.intersection([k for k, _s in hit]),
          "mepclash._obstacle_checks still flags existing host obstacle outside new_ids")

    linked_obs = MockElem(101, bic.OST_StructuralFraming, ((0.2, 0.0, 0.0), (0.8, 1.0, 1.0)), u"Structural Framing")
    link_doc = MockDoc([linked_obs])
    link_issues = mc_scope["_obstacle_checks"](
        host_only_doc, box_items, new_ids, set(), [(link_doc, None, u"arch.rvt")], 0.0
    )
    check(bool(link_issues)
          and any(i["other_id"] == 101 and i["source"] == u"arch.rvt" for i in link_issues),
          "mepclash._obstacle_checks still flags linked-model obstacle even when element ID collides with new_ids")

    # -----------------------------------------------------------------------
    # (b) adarestroom/dwv.py sloped _orient_vent_tee + auto-reducer + setup_system
    # -----------------------------------------------------------------------
    dwv_path = os.path.join(LIB_DIR, "adarestroom", "dwv.py")
    dwv_tree = ast.parse(io.open(dwv_path, encoding="utf-8").read())

    class FakeXYZ(object):
        def __init__(self, x, y, z):
            self.X, self.Y, self.Z = float(x), float(y), float(z)

        def Add(self, other):
            return FakeXYZ(self.X + other.X, self.Y + other.Y, self.Z + other.Z)

        def Subtract(self, other):
            return FakeXYZ(self.X - other.X, self.Y - other.Y, self.Z - other.Z)

        def Multiply(self, s):
            return FakeXYZ(self.X * s, self.Y * s, self.Z * s)

        def DotProduct(self, other):
            return self.X * other.X + self.Y * other.Y + self.Z * other.Z

        def CrossProduct(self, other):
            return FakeXYZ(
                self.Y * other.Z - self.Z * other.Y,
                self.Z * other.X - self.X * other.Z,
                self.X * other.Y - self.Y * other.X,
            )

        def GetLength(self):
            return math.sqrt(self.X * self.X + self.Y * self.Y + self.Z * self.Z)

        def Normalize(self):
            n = self.GetLength()
            return FakeXYZ(self.X / n, self.Y / n, self.Z / n) if n > 1e-12 else FakeXYZ(0.0, 0.0, 0.0)

        def DistanceTo(self, other):
            return self.Subtract(other).GetLength()

    class FakeCoordSys(object):
        def __init__(self, basis_z):
            self.BasisZ = basis_z

    class StrictFakeConnector(object):
        def __init__(self, owner, origin, basis_z):
            self.Owner = owner
            self.Origin = origin
            self.CoordinateSystem = FakeCoordSys(basis_z)
            self.AllRefs = []

        @property
        def IsConnected(self):
            return bool(self.AllRefs)

        def IsConnectedTo(self, other):
            return other in self.AllRefs

        def ConnectTo(self, other):
            if self.Origin.DistanceTo(other.Origin) > 1e-4:
                raise RuntimeError("Connectors are not coincident")
            if other not in self.AllRefs:
                self.AllRefs.append(other)
            if self not in other.AllRefs:
                other.AllRefs.append(self)

        def DisconnectFrom(self, other):
            if other in self.AllRefs:
                self.AllRefs.remove(other)
            if self in other.AllRefs:
                other.AllRefs.remove(self)

    class FakeCM(object):
        def __init__(self, conns):
            self.Connectors = conns

    class FakeMEPModel(object):
        def __init__(self, conns):
            self.ConnectorManager = FakeCM(conns)

    class FakeLine(object):
        def __init__(self, p0, p1):
            self.p0, self.p1 = p0, p1

        def GetEndPoint(self, idx):
            return self.p0 if idx == 0 else self.p1

        @staticmethod
        def CreateBound(p0, p1):
            return FakeLine(p0, p1)

    class FakePipe(object):
        def __init__(self, eid, p0, p1):
            self.Id = eid
            d = p1.Subtract(p0).Normalize()
            self._conns = [
                StrictFakeConnector(self, p0, d.Multiply(-1.0)),
                StrictFakeConnector(self, p1, d),
            ]
            self.ConnectorManager = FakeCM(self._conns)
            pipe_ref = self

            class _Loc(object):
                def __init__(self, crv):
                    self._curve = crv

                @property
                def Curve(self):
                    return self._curve

                @Curve.setter
                def Curve(self, new_crv):
                    self._curve = new_crv
                    pipe_ref._conns[0].Origin = new_crv.GetEndPoint(0)
                    pipe_ref._conns[1].Origin = new_crv.GetEndPoint(1)

            self.Location = _Loc(FakeLine(p0, p1))

    class FakeTee(object):
        def __init__(self, eid, specs):
            self.Id = eid
            self._conns = [StrictFakeConnector(self, o, z) for o, z in specs]
            self.MEPModel = FakeMEPModel(self._conns)
            self.HandOrientation = FakeXYZ(1.0, 0.0, 0.0)
            self.FacingOrientation = FakeXYZ(0.0, 1.0, 0.0)

    class FakeReducer(object):
        """Auto-reducer FamilyInstance without Location.Curve."""
        def __init__(self, eid, specs):
            self.Id = eid
            self._conns = [StrictFakeConnector(self, o, z) for o, z in specs]
            self.MEPModel = FakeMEPModel(self._conns)
            self.Location = types.SimpleNamespace()

    def _rot(v, u, ang):
        c, s = math.cos(ang), math.sin(ang)
        uv = u.DotProduct(v)
        return v.Multiply(c).Add(u.CrossProduct(v).Multiply(s)).Add(u.Multiply(uv * (1.0 - c)))

    elems = {}
    moved_calls = []

    class FakeTransformUtils(object):
        @staticmethod
        def RotateElement(_doc, eid, axis, angle):
            el = elems[eid]
            u = axis.p1.Subtract(axis.p0).Normalize()
            for c in el._conns:
                c.Origin = axis.p0.Add(_rot(c.Origin.Subtract(axis.p0), u, angle))
                c.CoordinateSystem.BasisZ = _rotate_vec(c.CoordinateSystem.BasisZ, u, angle)
            el.HandOrientation = _rot(el.HandOrientation, u, angle).Normalize()
            el.FacingOrientation = _rot(el.FacingOrientation, u, angle).Normalize()

        @staticmethod
        def MoveElement(_doc, eid, delta):
            moved_calls.append((eid, delta))
            el = elems[eid]
            for c in el._conns:
                c.Origin = c.Origin.Add(delta)

    def _rotate_vec(v, u, angle):
        return _rot(v, u, angle).Normalize()

    dwv_wanted = ("_connectors", "_near", "_tee_geometry", "_calibrate_tee", "_tee_sweep_dir", "_orient_vent_tee", "_join")
    dwv_nodes = [n for n in dwv_tree.body if isinstance(n, ast.FunctionDef) and n.name in dwv_wanted]
    dwv_scope = {
        "math": math,
        "IN": 1.0 / 12.0,
        "Line": FakeLine,
        "ElementTransformUtils": FakeTransformUtils,
    }
    run_defs(dwv_nodes, dwv_path, dwv_scope)

    drain_tee = FakeTee(10, [
        (FakeXYZ(0.0, 0.0, -0.16), FakeXYZ(0.0, 0.0, -1.0)),
        (FakeXYZ(0.0, 0.0, 0.12), FakeXYZ(0.0, 0.0, 1.0)),
        (FakeXYZ(0.15, 0.0, 0.0), FakeXYZ(1.0, 0.0, 0.0)),
    ])
    cal = dwv_scope["_calibrate_tee"]([(drain_tee, FakeXYZ(0.0, 0.0, -1.0))])
    fake_doc = types.SimpleNamespace(Regenerate=lambda: None)

    # Case 1: 1/4"/ft sloped vent header with FakePipes on run and auto-reducer on cbr
    slope_quarter = 0.25 / 12.0
    want_va = FakeXYZ(1.0, 0.0, slope_quarter).Normalize()
    p_int = FakeXYZ(10.0, 5.0, 8.0)
    br_axis = FakeXYZ(-slope_quarter, 0.0, 1.0).Normalize()
    cbr_pt = p_int.Subtract(br_axis.Multiply(0.20))

    run1 = FakePipe(301, p_int.Subtract(want_va.Multiply(5.0)), p_int.Subtract(want_va.Multiply(0.16)))
    run2 = FakePipe(302, p_int.Add(want_va.Multiply(0.12)), p_int.Add(want_va.Multiply(5.0)))
    reducer_cbr = FakeReducer(303, [
        (cbr_pt, br_axis),
        (cbr_pt.Subtract(br_axis.Multiply(0.15)), br_axis.Multiply(-1.0)),
    ])
    sloped_tee = FakeTee(401, [
        (p_int.Subtract(want_va.Multiply(0.16)), want_va.Multiply(-1.0)),
        (p_int.Add(want_va.Multiply(0.12)), want_va),
        (cbr_pt, FakeXYZ(0.0, 0.0, -1.0)),
    ])
    elems[sloped_tee.Id] = sloped_tee
    elems[reducer_cbr.Id] = reducer_cbr
    sloped_tee._conns[0].ConnectTo(run1._conns[1])
    sloped_tee._conns[1].ConnectTo(run2._conns[0])
    sloped_tee._conns[2].ConnectTo(reducer_cbr._conns[0])

    notes_slope = []
    dwv_scope["_orient_vent_tee"](fake_doc, sloped_tee, run1, run2, reducer_cbr, want_va, cal, notes_slope)
    after_geo = dwv_scope["_tee_geometry"](sloped_tee)
    check(notes_slope == []
          and after_geo is not None
          and abs(after_geo["va"].DotProduct(want_va)) > 0.9999
          and sloped_tee._conns[0].IsConnectedTo(run2._conns[0])
          and sloped_tee._conns[1].IsConnectedTo(run1._conns[1])
          and sloped_tee._conns[2].IsConnectedTo(reducer_cbr._conns[0]),
          "dwv._orient_vent_tee preserves 1/4\"/ft sloped run alignment (zero slope flip) and reconnects reducer on cbr")

    # Case 2: 1/8"/ft sloped vent header with auto-reducer shifted 0.04 ft along run (exercising MoveElement)
    moved_calls[:] = []
    slope_eighth = 0.125 / 12.0
    want_va_8 = FakeXYZ(1.0, 0.0, slope_eighth).Normalize()
    p_int_2 = FakeXYZ(20.0, 5.0, 8.0)
    br_axis_2 = FakeXYZ(-slope_eighth, 0.0, 1.0).Normalize()
    cbr_pt_2 = p_int_2.Subtract(br_axis_2.Multiply(0.20))

    run1_2 = FakePipe(311, p_int_2.Subtract(want_va_8.Multiply(5.0)), p_int_2.Subtract(want_va_8.Multiply(0.16)))
    reducer_run = FakeReducer(312, [
        (p_int_2.Add(want_va_8.Multiply(0.12)), want_va_8.Multiply(-1.0)),
        (p_int_2.Add(want_va_8.Multiply(0.27)), want_va_8),
    ])
    branch_2 = FakePipe(313, cbr_pt_2.Subtract(br_axis_2.Multiply(3.0)), cbr_pt_2)
    sloped_tee_2 = FakeTee(402, [
        (p_int_2.Subtract(want_va_8.Multiply(0.16)), want_va_8.Multiply(-1.0)),
        (p_int_2.Add(want_va_8.Multiply(0.12)), want_va_8),
        (cbr_pt_2, br_axis_2.Multiply(-1.0)),
    ])
    elems[sloped_tee_2.Id] = sloped_tee_2
    elems[reducer_run.Id] = reducer_run
    sloped_tee_2._conns[0].ConnectTo(run1_2._conns[1])
    sloped_tee_2._conns[1].ConnectTo(reducer_run._conns[0])
    sloped_tee_2._conns[2].ConnectTo(branch_2._conns[1])

    notes_reducer = []
    dwv_scope["_orient_vent_tee"](fake_doc, sloped_tee_2, run1_2, reducer_run, branch_2, want_va_8, cal, notes_reducer)
    after_geo_2 = dwv_scope["_tee_geometry"](sloped_tee_2)
    check(notes_reducer == []
          and len(moved_calls) == 1
          and moved_calls[0][0] == reducer_run.Id
          and abs(moved_calls[0][1].GetLength() - 0.04) < 1e-6
          and after_geo_2 is not None
          and abs(after_geo_2["va"].DotProduct(want_va_8)) > 0.9999
          and sloped_tee_2._conns[0].IsConnectedTo(reducer_run._conns[0])
          and sloped_tee_2._conns[1].IsConnectedTo(run1_2._conns[1])
          and sloped_tee_2._conns[2].IsConnectedTo(branch_2._conns[1]),
          "dwv._orient_vent_tee shifts 0.04 ft auto-reducer via MoveElement on 1/8\"/ft sloped run with notes == []")

    # dwv.setup_system fallback to pick_pipe_type(doc, None) and ValueError only when no PipeType exists
    setup_sys_fn = _find_fn(dwv_tree, "setup_system")
    setup_sys_calls = [n.func.id for n in ast.walk(setup_sys_fn)
                       if isinstance(n, ast.Call) and isinstance(n.func, ast.Name)]
    check(setup_sys_calls.count("pick_pipe_type") >= 2,
          "dwv.setup_system AST falls back to pick_pipe_type(doc, None) when saved pipe_type is absent")

    ss_wanted = ("_name", "_rules", "_sym_label", "_dwv_score", "pick_pipe_type", "_rules_ids", "setup_system")
    ss_nodes = [n for n in dwv_tree.body if isinstance(n, ast.FunctionDef) and n.name in ss_wanted]

    class FakePipeType(object):
        def __init__(self, name):
            self.Name = name
            self.RoutingPreferenceManager = types.SimpleNamespace(
                GetNumberOfRules=lambda _g: 0,
                GetRule=lambda _g, _i: None,
            )

    class FakeSysType(object):
        def __init__(self, eid, cls):
            self.Id = eid
            self.SystemClassification = cls

    class FakePipeSegment(object):
        pass

    class FakePipeSettings(object):
        @staticmethod
        def GetPipeSettings(_doc):
            return types.SimpleNamespace(GetPipeSlopes=lambda: [0.125 / 12.0 * 100.0, 0.25 / 12.0 * 100.0])

    fake_msc = types.SimpleNamespace(Sanitary="SAN", Vent="VENT")
    fake_grp = types.SimpleNamespace(Elbows="E", Junctions="J", Transitions="T", Caps="C", Crosses="X", Segments="S")
    real_import = builtins.__import__

    def fake_dwv_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return types.SimpleNamespace(MEPSystemClassification=fake_msc, RoutingPreferenceRuleGroupType=fake_grp)
        if name == "Autodesk.Revit.DB.Plumbing":
            return types.SimpleNamespace(
                PipeType=FakePipeType,
                PipeSettings=FakePipeSettings,
                PipingSystemType=FakeSysType,
                PipeSegment=FakePipeSegment,
            )
        return real_import(name, globals, locals, fromlist, level)

    class FakeDwvDoc(object):
        def __init__(self, pipe_types):
            self.pipe_types = list(pipe_types)
            self.sys_types = [FakeSysType(1, "SAN"), FakeSysType(2, "VENT")]

        def GetElement(self, _eid):
            return None

    class FakeDwvCollector(object):
        def __init__(self, doc):
            self._doc = doc

        def OfClass(self, cls):
            if cls is FakePipeType:
                return list(self._doc.pipe_types)
            if cls is FakeSysType:
                return list(self._doc.sys_types)
            return []

    ss_scope = {
        "DWV_TYPE_NAME": "ODI - DWV",
        "B": types.SimpleNamespace(elem_name=lambda e: e.Name),
        "D": types.SimpleNamespace(Check=lambda ok, title, msg, sev="warn": (ok, title, msg, sev)),
        "FilteredElementCollector": FakeDwvCollector,
        "__builtins__": dict(builtins.__dict__, __import__=fake_dwv_import),
    }
    run_defs(ss_nodes, dwv_path, ss_scope)

    pvc_dwv_pt = FakePipeType(u"PVC - DWV")
    dwv_notes = []
    dwv_checks = []
    ss_res = ss_scope["setup_system"](FakeDwvDoc([pvc_dwv_pt]), {"pipe_type": u"Missing Saved Type"}, dwv_notes, dwv_checks)
    check(ss_res is not None
          and ss_res["ptype"] is pvc_dwv_pt
          and any("Missing Saved Type" in n and "PVC - DWV" in n for n in dwv_notes),
          "dwv.setup_system falls back to loaded PipeType and notes missing saved name")

    empty_err = None
    try:
        ss_scope["setup_system"](FakeDwvDoc([]), {"pipe_type": u"Missing Saved Type"}, [], [])
    except ValueError as ex:
        empty_err = ex
    check(empty_err is not None and "No PipeType is loaded" in str(empty_err),
          "dwv.setup_system raises ValueError only when no PipeType exists in project")

    # -----------------------------------------------------------------------
    # (c) adarestroom/supply.py _water_type fallback & createtab._default_pipe_index
    # -----------------------------------------------------------------------
    sup_path = os.path.join(LIB_DIR, "adarestroom", "supply.py")
    sup_tree = ast.parse(io.open(sup_path, encoding="utf-8").read())
    sup_nodes = [n for n in sup_tree.body if isinstance(n, ast.FunctionDef) and n.name in ("_water_score", "_water_type")]
    sup_grp = types.SimpleNamespace(Segments="S", Elbows="E", Junctions="J", Transitions="T")

    def fake_sup_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return types.SimpleNamespace(RoutingPreferenceRuleGroupType=sup_grp)
        if name == "Autodesk.Revit.DB.Plumbing":
            return types.SimpleNamespace(PipeType=FakePipeType)
        return real_import(name, globals, locals, fromlist, level)

    pvc_pt = FakePipeType(u"PVC - DWV")
    copper_pt = FakePipeType(u"Copper - Domestic")
    sup_scope = {
        "DWV": types.SimpleNamespace(_name=lambda pt: pt.Name, _rules=lambda _d, _pt, _g: []),
        "FilteredElementCollector": FakeDwvCollector,
        "__builtins__": dict(builtins.__dict__, __import__=fake_sup_import),
    }
    run_defs(sup_nodes, sup_path, sup_scope)

    sup_notes = []
    picked_water = sup_scope["_water_type"](FakeDwvDoc([pvc_pt, copper_pt]), "cw", u"Uponor AquaPEX", sup_notes)
    check(picked_water is copper_pt
          and any("Uponor AquaPEX" in n and "Copper - Domestic" in n for n in sup_notes),
          "supply._water_type falls back to Copper - Domestic over PVC - DWV with note when Uponor AquaPEX is absent")

    ct_path = os.path.join(LIB_DIR, "adarestroom", "createtab.py")
    ct_tree = ast.parse(io.open(ct_path, encoding="utf-8").read())
    dpi_node = _find_fn(ct_tree, "_default_pipe_index")
    ct_scope = {}
    run_defs([dpi_node], ct_path, ct_scope)

    pipe_opts_copper = [
        types.SimpleNamespace(Key=None, Label=u"(Auto)"),
        types.SimpleNamespace(Key=u"PVC - DWV", Label=u"PVC - DWV"),
        types.SimpleNamespace(Key=u"Copper - Domestic", Label=u"Copper - Domestic"),
    ]
    pipe_opts_pex = [
        types.SimpleNamespace(Key=None, Label=u"(Auto)"),
        types.SimpleNamespace(Key=u"PVC - DWV", Label=u"PVC - DWV"),
        types.SimpleNamespace(Key=u"Uponor AquaPEX", Label=u"Uponor AquaPEX"),
    ]
    check(ct_scope["_default_pipe_index"](pipe_opts_copper, "water") == 2
          and ct_scope["_default_pipe_index"](pipe_opts_pex, "water") == 2
          and ct_scope["_default_pipe_index"](pipe_opts_copper, "dwv") == 1,
          "createtab._default_pipe_index picks Copper/PEX for water and index 1 for dwv")


def test_clean_new_build_conduit():
    """(d) of the above. (On its own: IronPython fails in a function with that many variables, "Sequence contains no elements".)"""
    def _find_fn(tree, name):
        return next((n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == name), None)

    # -----------------------------------------------------------------------
    # (d) adarestroom/elecmath.py ceiling conduit riser height & elec.py elbow exemption
    # -----------------------------------------------------------------------
    from adarestroom import elecmath as EM_CONDUIT
    from adarestroom import mepbudget as MB_CONDUIT

    ceiling_h = 96.0
    ceil_devs = [
        {"key": "light1", "kind": "light", "pt": (24.0, 36.0, ceiling_h), "elem_id": 1001},
        {"key": "exhaust_fan", "kind": "exhaust_fan", "pt": (48.0, 36.0, ceiling_h), "elem_id": 1002},
        {"key": "emergency", "kind": "emergency", "pt": (72.0, 48.0, ceiling_h), "elem_id": 1003},
    ]
    pl_ceil = EM_CONDUIT.plan_conduit(ceil_devs, ceiling_h, -2.5, 0.0, 96.0, 84.0)
    band = MB_CONDUIT.plan_bands(ceiling_h)["conduit"]
    risers = [r for r in pl_ceil.runs if r[4] == "elec_riser"]
    horiz = [r for r in pl_ceil.runs if abs(r[1][2] - r[2][2]) < 1e-6]
    check(not pl_ceil.problems
          and len(risers) == 3
          and all(abs(r[2][2] - r[1][2]) >= 6.0 - 1e-6 and min(r[1][2], r[2][2]) <= ceiling_h + 2.0 + 1e-6 for r in risers)
          and bool(horiz)
          and all(band["lo"] - 1e-6 <= r[1][2] <= band["hi"] + 1e-6 for r in horiz),
          "elecmath.plan_conduit ceiling risers have >= 6.0\" vertical length (z_start <= ceiling_h + 2.0) and horizontals stay in BAND_CONDUIT")

    elec_path = os.path.join(LIB_DIR, "adarestroom", "elec.py")
    elec_tree = ast.parse(io.open(elec_path, encoding="utf-8").read())
    trial_fn = _find_fn(elec_tree, "_draw_conduit_trial")
    elbow_loops = [
        n for n in ast.walk(trial_fn)
        if isinstance(n, ast.For)
        and any(isinstance(c, ast.Call) and isinstance(c.func, ast.Attribute) and c.func.attr == "NewElbowFitting"
                for c in ast.walk(n))
    ]
    maps_elbow_riser = bool(elbow_loops) and any(
        isinstance(a, ast.Assign)
        and any(isinstance(t, ast.Subscript) and isinstance(t.value, ast.Name) and t.value.id == "riser_owner_map"
                for t in a.targets)
        for a in ast.walk(elbow_loops[0])
    )
    check(maps_elbow_riser,
          "elec._draw_conduit_trial maps created riser elbows (NewElbowFitting) into riser_owner_map")


def test_compass_steps_and_baby_station():
    print("\n=== compass one step at a time; baby station: behind the door, the walkway ===")
    from adarestroom import roughmath as RMT, multistall as M, multiedit as E
    from odishared import flow as FL
    U, V = (1.0, 0.0), (0.0, 1.0)
    south, west = FL.angle(-1.0, 0.0), FL.angle(0.0, 1.0)       # south along the row, west square to it
    check(RMT.row_exit(west, U, V).side == "hi", "square to the row with nothing before: the default end")
    lead = RMT.lead_after(south, [], west)
    ex = RMT.row_exit(west, U, V, lead)
    check(ex.side == "lo" and abs(ex.turn - 90.0) < 1e-6, "south, then west: leaves at the south end, then turns west")
    check(RMT.outlet_side(west, U, V, "hi", lead) == "lo", "the systems leave from the end clicked first")
    check(RMT.lead_after(west, lead, None) == [], "Auto starts the steps again")
    check(RMT.lead_after(west, lead, west) == lead, "the same direction again changes nothing")
    for rt, ur in (("unisex", None), ("men", C.URINALS[0])):
        kw = dict(acc=("mirror", "soap", "towel", "baby", "switch", "gfci"), room_type=rt, urinal=ur)
        b8, _p = L.optimize(L.Config(hinge_off=C.ACC["baby"].proj + C.LEAF_HANDLE_GAP, **kw))
        check(b8.passed and L.baby_aside(b8) == 0, rt + ": the baby station folds behind the open door")
    for n in ((2, 1, 2), (3, 0, 2), (4, 2, 3)):
        st = M.arrange(M.Counts(*n), sex="men", baby=True)
        lay = M.realize(st)
        on = [w for w, _a, _b in M.walkway_walls(st)]
        check(st["baby"] and st["baby"]["wall"] in on and not lay.failures,
              "multi-user {0}: the baby station on a walkway wall, nothing fails".format(n))
        check(M.mirrored(st)["baby"]["wall"] in on and not M.realize(M.mirrored(st)).failures, "its mirror image too")
        check(E.remove(st, "baby")["baby"] is None and E.can_remove(st, "baby"), "it can be taken out")
        check(not M.arrange(M.Counts(*n), sex="men").get("baby"), "without it asked, none")
    st = M.arrange(M.Counts(2, 1, 2), W=150.0, D=140.0, baby=True)
    check(any("baby" in (c.keys or ()) for c in M.realize(st).failures), "a room with no place for it says so")
    st = M.arrange(M.Counts(2, 1, 2), sex="men", baby=True)
    lay = M.realize(dict(st, baby={"key": "baby", "wall": "back", "along": 200.0}))
    check(any(c.ref == "ODI" for c in lay.failures), "on the stalls' wall it fails")


def test_unread_walls_tell_the_truth():
    print("\n=== a selected room whose walls were not read: How to pass says so ===")
    path = os.path.join(LIB_DIR, "adarestroom", "createtab.py")
    tree = ast.parse(io.open(path, encoding="utf-8").read())
    scope = {"L": L, "C": C, "copy": __import__("copy")}
    run_defs([n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name in
              ("room_fixes", "nothing_passes", "_role_label")], path, scope)
    cfg = L.Config(acc=("mirror", "soap", "towel", "hook", "switch", "gfci", "sign"), room_type="women",
                   door_leaf=36.0, swing="in", door_at=13.5)
    sp = dict(along=87.0, deep=75.0, obstacles=(), wc=None,
              door=dict(leaf=36.0, left=True, hinge=13.5, swing="in", off=13.5))      # the window case "create-in-room"
    lay = L.room_layouts(cfg, sp, None)[0]
    check(not lay.passed, "the 7'-3\" x 6'-3\" room fails as it is")
    none = dict((k, 0.0) for k in L.MOVE_SIDES)
    inp = dict(cfg=cfg, space=sp, allow=None, limits=none, unread=list(L.MOVE_SIDES))
    got = scope["room_fixes"](lay, inp)
    walls = [f for f in got if f["action"] == "walls"]
    hint = [f for f in got if f["action"] == "hint"]
    check(not walls and hint and L.room_passes(cfg, L.moved_space(sp, hint[0]["payload"]), None) is not None,
          "no wall offered when none can be moved from here; the move that would pass is said, and it does "
          "{0}".format(hint[0]["payload"] if hint else None))
    free = scope["room_fixes"](lay, dict(inp, limits={}, unread=[]))
    check(any(f["action"] == "walls" for f in free), "with the walls read, a wall move is offered (the search finds it)")
    name = lambda k: u"the " + k + u" wall"
    t0, t1 = scope["nothing_passes"](none, name), scope["nothing_passes"]({"back": 0.0, "right": 6.0}, name)
    check(u"moved out" not in t0 and u"No wall" in t0, "no movable wall: the text does not claim walls were tried")
    check(u"the right wall" in t1 and u"the back wall" not in t1 and u"the left wall" in t1,
          "the text names only the walls that could move")

def test_every_wait_shows_it():
    print("\n=== every step that can take a while shows it is working (UI standard 7, Waiting) ===")
    srcs = dict((n, io.open(os.path.join(LIB_DIR, "adarestroom", n + ".py"), encoding="utf-8").read())
                for n in ("app", "createtab", "multitab"))

    def methods(text):
        parts = re.split(r"\n    def (\w+)\(", text)
        return dict(zip(parts[1::2], parts[2::2]))
    app = methods(srcs["app"])
    check(u'WK.first_text(u"the restroom") if WK.first_use(WORK_KEY)' in app["working"] and
          u"WK.ready(WORK_KEY)" in app["worked"], "the first step after Revit starts says why it is slower, once")
    threaded = []
    for name in ("createtab", "multitab"):
        for m, body in methods(srcs[name]).items():
            if u"Thread(ThreadStart(" in body:
                threaded.append(m)
                check(u"self.app.working(" in body or m == "_m_look",
                      "{0}.{1} runs in the background and shows the bar".format(name, m))
                check(u"self.app.worked()" in body, "{0}.{1}: the bar stops when it is done".format(name, m))
                check(u"_stale_done()" in body or m == "_m_look",
                      "{0}.{1}: a result that came too late stops the bar unless newer work goes on".format(name, m))
    check(set(("recompute", "_m_start", "_m_look")) <= set(threaded),
          "laying out, arranging the stalls and their fixes run in the background ({0})".format(sorted(threaded)))
    m_show = methods(srcs["multitab"])["m_show"]
    check(m_show.index(u"looking = self._m_look()") < m_show.index(u'self.app.working(u"Looking for what would make it pass') and
          m_show.rindex(u"self.app.say(") < m_show.index(u'self.app.working(u"Looking'),
          "the stalls' fixes: the bar starts after the result is said, which comes back when they are found")
    for m in ("_read_picked", "request_refresh"):
        check(u"self.working(u\"Checking the room" in app[m], "Check: {0} shows the bar while the room is read".format(m))
    go = app["_read_picked"]
    check(go.index(u"self.worked()") < go.index(u"self._create_follows("),
          "Check stops its bar before Create lays the room out (with its own bar)")
    rn = app["_refresh_now"]
    check(rn.index(u"self.worked()") < rn.index(u"self.create.room_changed("), "the same after a change in the model")
    # the stalls are arranged off the window's thread: the same arrangement as before
    path = os.path.join(LIB_DIR, "adarestroom", "multitab.py")
    tree = ast.parse(srcs["multitab"])
    from adarestroom import multistall as M
    scope = {"M": M}
    run_defs([n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_m_arrange"], path, scope)
    for sex, W, D in (("men", 200.0, 170.0), ("women", 130.0, 110.0)):
        cnt = M.first_counts(sex)
        less = [M.Counts(*n) for n in M.SMALLER[sex][1:]]
        job = dict(cnt=cnt, less=less, size=(W, D), specs=(None, None, None), sex=sex, door=None, obstacles=[],
                   baby=False, asked=cnt, typed=False, old=None,
                   extra=dict(setup=["auto"] * 4, room=None, walls={}, door_fixed=False, in_room=False))
        st = scope["_m_arrange"](job)
        want = M.arrange(cnt, W, D, None, None, None, sex, None, [], baby=False)
        if M.realize(want).failures:
            for c in less:
                w2 = M.arrange(c, W, D, None, None, None, sex, None, [], baby=False)
                if not M.realize(w2).failures:
                    want = w2
                    break
        got, exp = M.realize(st), M.realize(want)
        check((len(got.stalls), len(got.urinals), len(got.lavs)) == (len(exp.stalls), len(exp.urinals), len(exp.lavs))
              and st["assumed"] and st["setup"] == ["auto"] * 4,
              "{0}'s room {1:.0f}x{2:.0f}: arranged off the window's thread as before ({3} stalls)".format(
                  sex, W, D, len(got.stalls)))



if __name__ == "__main__":
    test_formatting()
    test_geometry()
    test_plumbing()
    test_power_circuits()
    test_wye_measurements()
    test_water_tap_priority()
    test_project_pipe_dimensions()
    test_roughin()
    test_systems()
    test_network_atomicity()
    test_water_route_trials()
    test_obstacle_checks()
    test_optimizer()
    test_air_and_strobe()
    test_baby_dryer_and_electrical()
    test_mirror_privacy()
    test_family_specs_source()
    test_edit_math()
    test_corridor()
    test_target_and_explain()
    test_pins()
    test_room_model()
    test_tracking()
    test_obstacles()
    test_dwv()
    test_fixed_fail()
    test_wet_together()
    test_sewer_direction()
    test_existing_room()
    test_fixture_connectors()
    test_standards()
    test_selection_routing()
    test_read_back()
    test_button_files()
    test_window()
    test_toolbar()
    test_arrange()
    test_wc_corners()
    test_wc_turns_in_place()
    test_wall_moves()
    test_layout_standard()
    test_mid_wall_door()
    test_accessories_give_way()
    test_settings()
    test_supply()
    test_fixture_count()
    test_multistall()
    test_multistall_rooms()
    test_urinal_riser_over_main()
    test_multiedit()
    test_pipegraph()
    test_mep_budget()
    test_system_audit()
    test_hvac_math()
    test_elec_math()
    test_floor_drain_trap_seal()
    test_vent_tee_rebuild_and_odishared()
    test_vent_tee_orientation()
    test_stepped_water_reductions()
    test_issue_markers_and_auto_wye()
    test_piperoute_45_dodge()
    test_rebuild_fixes_and_defaults()
    test_mep_null_box_vent_reconnect_and_hvac_elbow()
    test_clean_new_build_systemic_fixes()
    test_clean_new_build_conduit()
    test_compass_steps_and_baby_station()
    test_unread_walls_tell_the_truth()
    test_every_wait_shows_it()
    print("")
    print("{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
