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
import xml.etree.ElementTree as ET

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
    check(any("Preliminary" in c.text and c.severity == "warn" for c in results),
          "power check does not claim electrical code compliance")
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


def test_pipe_selection_dialog():
    import types
    path = os.path.join(LIB_DIR, "adarestroom", "pipeselection.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    node = next(n for cls in tree.body if isinstance(cls, ast.ClassDef)
                for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == "_apply")
    scope = {}
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), path, "exec"), scope)
    keys = ("cbCwPipeType", "cbHwPipeType", "cbDwvPipeType", "cbDwvWye")
    window = types.SimpleNamespace(KEYS=keys, controls=dict((k, types.SimpleNamespace(SelectedIndex=0)) for k in keys))
    for i, key in enumerate(keys):
        setattr(window, key, types.SimpleNamespace(SelectedIndex=i + 1))
    scope["_apply"](window, None, None)
    check([window.controls[k].SelectedIndex for k in keys] == [1, 2, 3, 4] and window.DialogResult is True,
          "pipe selection dialog applies all four choices")


def test_network_atomicity():
    import builtins
    import types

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
        doc.append("water")
        if opt.get("fail"):
            raise ValueError("water failed")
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
    scope = {"build": dwv, "__builtins__": dict(vars(builtins), __import__=fake_import)}
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), path, "exec"), scope)
    build = scope["build_networks"]
    doc = ["existing"]
    try:
        build(doc, None, [], {"fail": True})
    except ValueError:
        pass
    else:
        check(False, "network group surfaces a water build failure")
    check(doc == ["existing"], "water build failure rolls back the preceding DWV build")
    result = build(doc, None, [], {})
    check(doc == ["existing", "dwv", "water"] and result["dwv"] == ["drain"] and result["water"] == ["water"],
          "successful selected plumbing networks commit together")
    doc = []
    build(doc, None, [], {}, want_dwv=False)
    check(doc == ["water"], "water-only selection does not build DWV")
    tabpath = os.path.join(LIB_DIR, "adarestroom", "createtab.py")
    tree = ast.parse(open(tabpath, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_plumbing_failed")
    scope = {}
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), tabpath, "exec"), scope)
    check(scope["_plumbing_failed"](["", "Plumbing networks failed; review the error and model:"]) and
          not scope["_plumbing_failed"](["Domestic water network:"]),
          "plumbing rollback is reported as a failure rather than a successful placement")

    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_apply_layout_and_networks")
    scope.update({"_run_dwv": lambda doc, win, ids, extra, resources:
                  (doc.append("plumbing") or ["Plumbing networks failed; test failure"])})
    scope["__builtins__"] = dict(vars(builtins), __import__=fake_import)
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), tabpath, "exec"), scope)
    doc = ["existing layout"]
    def layout():
        doc.append("new layout")
        return {"restrooms": [7]}
    try:
        scope["_apply_layout_and_networks"](doc, None, layout)
    except ValueError as ex:
        check(doc == ["existing layout"] and "test failure" in str(ex),
              "failed plumbing restores the preceding room layout and reports the cause")
    else:
        check(False, "layout group rejects failed plumbing")
    scope["_run_dwv"] = lambda doc, win, ids, extra, resources: (doc.append("plumbing") or ["success"])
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

    apppath = os.path.join(LIB_DIR, "adarestroom", "app.py")
    tree = ast.parse(open(apppath, encoding="utf-8").read())
    node = next(n for cls in tree.body if isinstance(cls, ast.ClassDef)
                for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == "_reconnect")
    calls = []
    info = types.SimpleNamespace(gid=7, settings={"cw_pipe_type": "Cold", "hw_pipe_type": "Hot"})
    class Transaction(object):
        def __init__(self, doc, name):
            pass
        def Start(self):
            pass
        def RollBack(self):
            pass
    dwv = types.SimpleNamespace(fixtures_of=lambda doc, item: [],
                                reconnect=lambda doc, fixtures: (0, [("wc", "Sanitary"), ("lav", "DomesticColdWater")]),
                                options_of=lambda doc, item, infos: {"ceiling_h": 100},
                                build_networks=lambda *a, **k: calls.append((a, k)))
    scope = {"DWV": dwv, "Transaction": Transaction,
             "E": types.SimpleNamespace(all_infos=lambda *a: [], find=lambda *a: info),
             "B": types.SimpleNamespace(parse_tag=lambda e: (None, e)),
             "HOST_APP": types.SimpleNamespace(doc=object(), app=object()),
             "CT": types.SimpleNamespace(
                 PS=types.SimpleNamespace(SelectionWindow=lambda *a: types.SimpleNamespace(ShowDialog=lambda: True)),
                 _dwv_options=lambda win: {"pipe_type": "Drain", "wye_family": "Wye",
                                           "cw_pipe_type": "Cold", "hw_pipe_type": "Hot"}),
             "forms": types.SimpleNamespace(alert=lambda *a, **k: True),
             "role_name": lambda role: role}
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), apppath, "exec"), scope)
    class Window(object):
        restroom = 7
        create = types.SimpleNamespace(level=None, resources_dir="resources", c={})
        def run_in_revit(self, go, done, message):
            go()
    scope["_reconnect"](Window(), None, None)
    check(len(calls) == 1 and calls[0][1] == {"want_dwv": True, "want_water": True},
          "reconnect rebuilds selected DWV and water networks in the same transaction group")
    check(calls[0][0][3]["cw_pipe_type"] == "Cold" and calls[0][0][3]["hw_pipe_type"] == "Hot",
          "reconnect uses the selected water pipe types")


def test_water_route_trials():
    import builtins
    import types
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
        return {"plan": plan, "ids": [1], "notes": [], "failed": clashes, "clashes": clashes}

    db = types.SimpleNamespace(SubTransaction=Trial, TransactionStatus=Status)
    real_import = builtins.__import__

    def fake_import(name, globals=None, locals=None, fromlist=(), level=0):
        if name == "Autodesk.Revit.DB":
            return db
        return real_import(name, globals, locals, fromlist, level)

    path = os.path.join(LIB_DIR, "adarestroom", "supply.py")
    tree = ast.parse(open(path, encoding="utf-8").read())
    node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_clear_row")
    scope = {"build_row": build_row, "S": S, "MAIN_Z_OFFSETS": (0.0, -3.0, -6.0),
             "__builtins__": dict(vars(builtins), __import__=fake_import)}
    exec(compile(ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[])), path, "exec"), scope)
    doc = ["existing"]
    result = scope["build_clear_row"](doc, None, {}, {})
    check(attempted == [0.0, -3.0] and doc == ["existing", -3.0] and result["notes"],
          "water routing rolls back a conflicting trial and keeps the first clear elevation")
    attempted[:] = []
    blocked.update((-3.0, -6.0))
    doc = ["existing"]
    try:
        scope["build_clear_row"](doc, None, {}, {})
    except ValueError as ex:
        check("no tested main elevation" in str(ex) and "element IDs in these trials are temporary" in str(ex)
              and doc == ["existing"] and len(attempted) == 3,
              "water routing leaves no trial changes when all elevations conflict")
    else:
        check(False, "water routing rejects a conflict at every tested elevation")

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
    import types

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
    exec(compile(ast.fix_missing_locations(ast.Module(body=nodes, type_ignores=[])), path, "exec"), scope)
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
    exec(compile(ast.fix_missing_locations(ast.Module(body=[same], type_ignores=[])), "createtab.py", "exec"), scope)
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
            self._computing = False
            self.saved = False

        def _read_space(self, room, wall):
            self.space = self.fresh
            return True

        def _plan_now(self):
            self.planned = True

        def _done(self, message, sev=None):
            return message

        def _save_last(self):
            self.saved = True

        def chk(self, name):
            return name == "chkPipes"

    doc, host, uidoc, severity = Box(), Box(), Box(), Box()
    doc.GetElement = lambda eid: eid
    host.doc, host.uidoc = doc, uidoc
    severity.FAIL = "fail"
    scope.update({"HOST_APP": host, "SV": severity, "pick_space": lambda unused: ("room", "wall")})
    exec(compile(ast.fix_missing_locations(ast.Module(body=[place], type_ignores=[])), "createtab.py", "exec"), scope)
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
    scene = Box()
    scene.nearby_piping = lambda unused_doc, unused_room: [17]
    scope["RS"] = scene
    window = Window(fresh, fresh)
    result = scope["_place_in_room"](window)
    check(not window.saved and "existing pipe or fitting" in result,
          "nearby existing piping blocks network creation before model changes")
    scene.nearby_piping = lambda unused_doc, unused_room: []
    window = Window(fresh, fresh)
    result = scope["_place_in_room"](window)
    check(not window.saved and "until new routes can be checked" in result,
          "unverified automatic piping is blocked even without existing nearby pipes")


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

        def start_in_room(self, room):
            self.calls.append("room")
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

    host, room_reader, edit, builder = Box(), Box(), Box(), Box()
    host.doc, host.uidoc = object(), Box()
    host.uidoc.Selection = Box()
    room_reader.selected_room = lambda doc, uidoc: "room"
    edit.belongs = lambda doc, ids: None
    builder.eid_val = lambda value: value
    scope = {"HOST_APP": host, "RS": room_reader, "E": edit, "B": builder}
    module = ast.fix_missing_locations(ast.Module(body=[route], type_ignores=[]))
    exec(compile(module, path, "exec"), scope)

    for first in (True, False):
        host.uidoc.Selection.GetElementIds = lambda: []
        window = Window()
        scope["route"](window, first=first)
        check(window.create.calls == ["new", "smallest"] and window.tabs.SelectedItem is window.tabCreate,
              "empty selection starts smallest new layout (first={0})".format(first))
    host.uidoc.Selection.GetElementIds = lambda: [1]
    for placed in (False, True):
        edit.belongs = lambda doc, ids: 1 if placed else None
        window = Window()
        scope["route"](window, first=True)
        check(window.loaded == "room" and window.tabs.SelectedItem is window.tabCheck,
              "selected {0} room shows as-built check".format("placed" if placed else "existing"))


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
              "rbPlaceRoom", "pnlPlaceRoom", "btnPickRoom", "btnPlane", "pnlChecks", "pnlCkChecks", "txtPickRoom", "btnSelectWhole", "btnReconnect", "lbChanged", "expChanged", "cvCheck", "cbCkSwap", "cbSelFam"):
        check(n in names, "xaml has " + n)
    check(len(xaml_names) == len([1 for el in ET.parse(xaml).iter()
                                  if el.attrib.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name")]),
          "control names are unique")
    both = sorted(xaml_names & set(SET.names()))
    check(not both, "no control is both in app.xaml and in the settings list {0}".format(both))
    for btn in ("ADA Restroom.pushbutton", "Restroom Check.pushbutton"):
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
    check("TaskDialog" not in src and src.count("forms.alert(") == 4,
          "results in the window; dialogs confirm placement and repair actions")
    old_reconnect = next(el for el in ET.fromstring(xaml).iter()
                         if el.attrib.get("{http://schemas.microsoft.com/winfx/2006/xaml}Name") == "btnReconnect")
    check(old_reconnect.attrib.get("IsEnabled") == "False",
          "unverified pipe-moving rebuild is unavailable")
    check("expPlaced" in xaml and "_show_placed(" in src, "the result of Place / Update shows under Placed last")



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
    obstacle = ((-4, -1, 114), (-4, 4, 114))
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
    clearance.runs[1] = ("hw", (5, -5, 0), (5, 5, 0), 0.5, "sup_main")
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
    check(len(st6["stalls"]) == 2 and any(c.ref == "IPC 2902.1" for c in M.realize(st6).failures),
          "a stall taken out: fewer fixtures than the count asks fails")
    check(E.remove(st, "stall1") == st and not E.can_remove(st, "stall1_wc"), "the accessible stall stays")
    st7, done = E.make_room(st2, "lav1")
    check(M.realize(st7).passed and len(done) == 1, "make room: one move clears it {0}".format(done))
    # add: only where nothing new fails, else no room (and nothing changes)
    full = M.start_state(M.Counts(2, 1, 2), sex="men")
    r, k, why = E.place_new(full, "urinal")
    check(k is None and why and r == full, "add: no room for a second urinal in the tight room (%r)" % (why,))
    r, k, why = E.place_new(E.resize(full, full["W"] + 30.0, full["D"]), "urinal")
    check(k is not None and not [c for c in M.realize(r).failures if c.ref != "IPC 2902.1"],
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

if __name__ == "__main__":
    test_formatting()
    test_geometry()
    test_plumbing()
    test_power_circuits()
    test_wye_measurements()
    test_water_tap_priority()
    test_project_pipe_dimensions()
    test_pipe_selection_dialog()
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
    test_existing_room()
    test_fixture_connectors()
    test_standards()
    test_selection_routing()
    test_button_files()
    test_window()
    test_settings()
    test_supply()
    test_fixture_count()
    test_multistall()
    test_urinal_riser_over_main()
    test_multiedit()
    test_pipegraph()
    print("")
    print("{0} failure(s)".format(len(FAILS)))
    sys.exit(1 if FAILS else 0)
